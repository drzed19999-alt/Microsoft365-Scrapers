"""Outlook on the web (OWA) DOM scraper.

Walks the left-rail folder tree, opens each folder, iterates the message list,
and reads each message's reading pane. Attachments are downloaded through the
UI download trigger so no Graph API is involved.

Everything here is DOM: Microsoft moves selectors around so each selector is
listed in `outlook_selectors.py` and tried in order; the scraper reports the
failure clearly rather than silently emitting empty rows.
"""
from __future__ import annotations

import base64
import contextlib
import hashlib
import logging
import re
import sqlite3
import uuid
from pathlib import Path

from m365_lake import log_ui as ui
from m365_lake.browser import CookiesExpired, goto_or_fail
from m365_lake.config import paths, surface_url
from m365_lake.dates import to_iso

from .base import ScrapeContext, ScrapeReport
from .outlook_selectors import (
    FOLDER_NODE,
    FOLDER_SKIP_NAMES,
    MESSAGE_BODY,
    MESSAGE_RECIPIENT_CC,
    MESSAGE_RECIPIENT_TO,
    MESSAGE_ROW,
    MESSAGE_SENDER_ADDRESS,
    MESSAGE_TIMESTAMP,
)

log = logging.getLogger("m365_lake.scrapers.outlook")

SOURCE = "outlook"

# "Inbox - 1 item (0 unread)" / "Boîte de réception - 1 élément (0 non lu)" /
# "Inbox - 3 unread" / "Archive, 25 items" → folder name before the count suffix.
# In OWA across locales, only real mail folders carry a " - <digits> <unit>" suffix.
_FOLDER_TITLE_RE = re.compile(
    r"^(?P<name>.+?)(?:\s+-\s+\d+\s+\S+|\s*,\s*\d+\s+(?:items?|unread|éléments?|non\s+lus?))\b",
    re.I,
)
# The date token inside a row aria-label. Older mail shows "Fri 11/12" or
# "11/12/2025"; today's shows only "3:04 PM", this week's "Mon 3:04 PM" or just
# "Mon", yesterday's "Yesterday". The FIRST such token after the subject is the
# date - without the time-only form, today's rows skipped theirs and took a
# number out of the preview text instead (and the subject ran on into it).
_DATE_RE = re.compile(
    r"\b(?:Mon|Tue|Wed|Thu|Fri|Sat|Sun)?\s*\d{1,2}[/\-]\d{1,2}(?:[/\-]\d{2,4})?"
    r"(?:\s+\d{1,2}:\d{2}\s*(?:AM|PM))?\b"
    r"|\b(?:(?:Mon|Tue|Wed|Thu|Fri|Sat|Sun)\s+)?\d{1,2}:\d{2}\s*(?:AM|PM)\b"
    r"|\bYesterday\b"
    r"|\b(?:Mon|Tue|Wed|Thu|Fri|Sat|Sun)\b(?=\s|$)",
    re.I,
)


async def scrape(ctx: ScrapeContext) -> ScrapeReport:
    report = ScrapeReport(source=SOURCE)
    seen = await ctx.ingest.seen_ids(ctx.account_id, SOURCE) if not ctx.full else set()
    # Messages an older reader saved are opened again, to fill in what it missed.
    stale = _saved_by_older_reader(ctx.account_id) & seen
    seen -= stale

    url = surface_url(ctx.account_id, "outlook")
    if not url:
        report.errors.append("outlook not available for this account type")
        return report

    ui.step(SOURCE, f"navigating to {url}")
    page = await ctx.browser.new_page()
    try:
        await goto_or_fail(page, url)
    except CookiesExpired as e:
        ui.err(SOURCE, "cookies expired — re-run `m365-lake login`")
        report.errors.append(f"cookies_expired: {e}")
        await page.close()
        return report

    if stale:
        ui.info(SOURCE, f"{len(stale):,} saved message(s) were read by an older version - "
                        "opening them again for their sender, recipients, date and attachments")
    ui.info(SOURCE, "waiting for folder tree…")
    await page.wait_for_timeout(4000)

    folders = await _list_folders(page)
    ui.ok(SOURCE, f"discovered {len(folders)} folders")
    for f in folders:
        await ctx.ingest.post_folder({
            "account_id": ctx.account_id,
            "display_name": ctx.display_name,
            "source": SOURCE,
            "folder_id": f["id"],
            "name": f["name"],
            "full_path": f["path"],
        })

    budget = ctx.max_items
    for f in folders:
        if budget is not None and budget <= 0:
            break
        ui.step(SOURCE, f"opening folder: {f['name']}")
        try:
            await _open_folder(page, f)
        except Exception as e:
            ui.info(SOURCE, f"  ↳ skipped (not clickable): {f['name']}")
            log.debug("skip folder %r: %s", f["path"], e)
            continue

        count = 0
        async for msg in _collect_messages(
            page, seen=seen, limit=budget, account_id=ctx.account_id, report=report
        ):
            atts = msg.get("attachments") or []
            await ctx.ingest.post_item({
                "account_id": ctx.account_id,
                "display_name": ctx.display_name,
                "source": SOURCE,
                "item_id": msg["item_id"],
                "folder_id": f["id"],
                "item_type": "message",
                "subject": msg.get("subject"),
                "sender_name": msg.get("sender_name"),
                "sender_address": msg.get("sender_address"),
                "recipients": msg.get("recipients") or [],
                "received_at": msg.get("received_at"),
                "body_text": msg.get("body_text") or "",
                "raw_meta": {
                    "folder_path": f["path"],
                    "aria_label": msg.get("aria"),
                    "cc": msg.get("cc") or [],
                    "opened": msg.get("opened", False),
                    "files_expected": msg.get("files_expected", False),
                    "reader": _READER,
                },
                "attachments": atts,
            })
            if msg["item_id"] in stale:
                report.items_updated += 1
            else:
                report.items_new += 1
            report.attachments += len(atts)
            report.bytes_downloaded += sum(a.get("byte_size") or 0 for a in atts)
            seen.add(msg["item_id"])
            count += 1
            if budget is not None:
                budget -= 1
                if budget <= 0:
                    break
        ui.info(SOURCE, f"  ↳ {count} new message(s)")

    await page.close()
    return report


def _saved_by_older_reader(account_id: str) -> set[str]:
    """Ids of saved messages read before the current reader (read-only, from the lake)."""
    import json
    db = paths().db
    if not db.is_file():
        return set()
    try:
        con = sqlite3.connect(f"file:{db}?mode=ro", uri=True)
        try:
            rows = con.execute("SELECT item_id, raw_meta_json FROM items WHERE account_id=? AND source=?",
                               (account_id, SOURCE)).fetchall()
        finally:
            con.close()
    except Exception:
        return set()
    out = set()
    for item_id, meta_json in rows:
        try:
            reader = int((json.loads(meta_json or "{}") or {}).get("reader") or 1)
        except Exception:
            reader = 1
        if reader < _READER:
            out.add(item_id)
    return out


async def _list_folders(page) -> list[dict]:
    """Left-rail folders. On outlook.live.com each folder treeitem exposes a
    `title` like "Inbox - 1 item (0 unread)"; section headers ("Favourites"),
    the account root ("name@outlook.com") and "Go to Groups" are skipped.
    """
    items: list[dict] = []
    seen_keys: set[str] = set()
    for sel in FOLDER_NODE:
        try:
            nodes = await page.locator(sel).all()
        except Exception:
            continue
        if not nodes:
            continue
        for n in nodes:
            try:
                if not await n.is_visible():
                    continue
                title = (await n.get_attribute("title") or "").strip()
                aria = (await n.get_attribute("aria-label") or "").strip()
                dfn = (await n.get_attribute("data-folder-name") or "").strip()
                name = _folder_name(title) or _folder_name(aria)
            except Exception:
                continue
            if not name:
                continue
            if name.lower() in FOLDER_SKIP_NAMES or "@" in name:
                continue
            key = name.lower()
            if key in seen_keys:
                continue
            seen_keys.add(key)
            items.append({
                "id": name,
                "name": name,
                "path": name,
                "_data_folder_name": dfn,
                "_title_prefix": f"{name} - ",
            })
        if items:
            break

    # Fallback for work OWA builds where folder treeitems omit "- N items" in title
    # and instead expose data-folder-name or plain visible text inside Folder pane.
    if not items:
        fallback_sels = (
            "div[aria-label*='Folder' i] div[role='treeitem']",
            "nav[aria-label*='Folder' i] div[role='treeitem']",
            "div[role='tree'] div[role='treeitem'][data-folder-name]",
        )
        for sel in fallback_sels:
            try:
                nodes = await page.locator(sel).all()
            except Exception:
                continue
            for n in nodes:
                try:
                    if not await n.is_visible():
                        continue
                    dfn = (await n.get_attribute("data-folder-name") or "").strip()
                    vis = (((await n.inner_text(timeout=500)) or "").splitlines() or [""])[0].strip()
                    raw = vis or dfn
                except Exception:
                    continue
                # Strip trailing unread count if glued onto the first line
                # ("Inbox 280"), plus any "- N" / ", N" leftovers ("Inbox - 2").
                name = _strip_trailing_counts(re.sub(r"\s+\d+$", "", raw).strip())
                if not name or name.isdigit():
                    continue
                if name.lower() in FOLDER_SKIP_NAMES or (dfn and dfn.lower() in FOLDER_SKIP_NAMES) or "@" in name:
                    continue
                key = name.lower()
                if key in seen_keys:
                    continue
                seen_keys.add(key)
                items.append({
                    "id": name,
                    "name": name,
                    "path": name,
                    "_data_folder_name": dfn,
                    "_title_prefix": f"{name} - ",
                })
            if items:
                break

    return items


def _strip_trailing_counts(name: str) -> str:
    """Drop counts left glued to a folder label: "Inbox - 2" / "Inbox, 2" → "Inbox".

    Some OWA builds title a folder "Inbox - 2 - 280 items" (unread, then total).
    _FOLDER_TITLE_RE stops at the LAST count, so "- 2" survives into the name —
    and since the name becomes the folder id, the id would change every time the
    unread count does, filing the same folder again under a new id each run.
    """
    # A dash must be space-separated to count as a separator, so a folder really
    # named "Archive-2" or "Project-1" keeps its suffix.
    prev = None
    while prev != name:
        prev = name
        name = re.sub(r"(?:\s+-|\s*,)\s*\d+\s*$", "", name).strip()
    return name


def _folder_name(raw: str) -> str:
    """"Inbox - 1 item (0 unread)" → "Inbox"; plain labels pass through."""
    if not raw:
        return ""
    m = _FOLDER_TITLE_RE.match(raw)
    if m:
        return _strip_trailing_counts(m.group("name").strip())
    # No "- N items" suffix: it's a header/account/shortcut, not a mail folder.
    return ""


async def _open_folder(page, f: dict) -> None:
    """Re-locate and click a folder dynamically so tree re-renders can't shift nth() handles."""
    cands: list[str] = []
    dfn = (f.get("_data_folder_name") or "").replace('"', '\\"')
    tpref = (f.get("_title_prefix") or "").replace('"', '\\"')
    fname = (f.get("name") or "").replace('"', '\\"')
    if dfn:
        # Prefer the main Folders section over Favorites duplicates when both share data-folder-name.
        cands.append(f"div[role='treeitem'][data-folder-name=\"{dfn}\"]")
    if tpref:
        cands.append(f"div[role='treeitem'][title^=\"{tpref}\"]")
        cands.append(f"div[role='treeitem'][aria-label^=\"{tpref}\"]")
    if fname:
        cands.append(f"div[role='treeitem']:has-text(\"{fname}\")")

    loc = None
    for sel in cands:
        m = page.locator(sel)
        cnt = await m.count()
        if cnt:
            # If the folder appears in both Favorites and Folders, .last hits the real Folders tree entry.
            loc = m.last if cnt > 1 else m.first
            break
    if loc is None:
        raise RuntimeError(f"folder element not found for {f.get('name')!r}")

    try:
        await loc.scroll_into_view_if_needed(timeout=2000)
    except Exception:
        pass
    try:
        await loc.click(timeout=3000)
    except Exception:
        await loc.click(timeout=3000, force=True)
    await page.wait_for_timeout(2500)


_ROW_CSS = (
    "div[role='option'][data-convid], "
    "div[role='option'][data-itemid], "
    "div[role='region'][aria-label*='Message list' i] div[role='option'][aria-label], "
    "div[aria-label*='Message list' i] div[role='option'][aria-label]"
)

# Harvest every currently-rendered message row's id/aria/text in one DOM pass.
_HARVEST_JS = f"""() => Array.from(
    document.querySelectorAll({ _ROW_CSS!r })
).map(e => ({{
    id: e.getAttribute('data-convid') || e.getAttribute('data-itemid') || e.id || '',
    aria: e.getAttribute('aria-label') || '',
    text: e.innerText || ''
}}))"""

# Scroll the message list's real scroller (an inner overflow:auto ancestor of a
# row — class-name-independent) down by ~85% of a viewport. Returns true if it
# actually moved, false at the bottom / if no scroller is found.
_SCROLL_JS = f"""() => {{
    const row = document.querySelector({ _ROW_CSS!r });
    let el = row;
    while (el) {{
        const s = getComputedStyle(el);
        if (el.scrollHeight > el.clientHeight + 4 &&
            ['auto','scroll','overlay'].includes(s.overflowY)) {{
            const before = el.scrollTop;
            el.scrollTop = Math.min(el.scrollTop + el.clientHeight * 0.85,
                                    el.scrollHeight);
            return el.scrollTop > before + 1;
        }}
        el = el.parentElement;
    }}
    return false;
}}"""


def _row_item_id(real_id: str, parsed: dict, aria: str) -> str:
    """Stable id: the server id when present, else a hash of the unchanging parsed
    fields (not the whole aria-label, which mutates on read/flag)."""
    if real_id:
        return real_id
    basis = "|".join(filter(None, (parsed["sender"], parsed["subject"], parsed["date"])))
    return "aria-" + hashlib.sha1((basis or aria).encode("utf-8", errors="replace")).hexdigest()[:20]


async def _collect_messages(page, *, seen, limit, account_id, report):
    """Scroll the virtualized message list; for each newly-rendered row, open it,
    read its reading-pane body + attachments, and yield a full item payload.

    OWA virtualizes the list (~6-9 rows in the DOM at once), so messages are
    opened while they are still rendered rather than after a full scroll. Any
    message that can't be opened or read falls back to the list-row data
    (subject/sender/date, aria as body) — so this never regresses to worse than
    the old list-only behavior, and a DOM dump is saved once for pinning.
    """
    has_rows = False
    for sel in MESSAGE_ROW:
        try:
            if await page.locator(sel).count():
                has_rows = True
                break
        except Exception:
            continue
    if not has_rows:
        return

    processed: set[str] = set()
    yielded = 0
    stable = 0
    for _ in range(120):
        try:
            batch = await page.evaluate(_HARVEST_JS)
        except Exception:
            batch = []
        new = 0
        for d in batch:
            aria = (d.get("aria") or "").strip()
            real_id = (d.get("id") or "").strip()
            parsed = _parse_row_aria(aria, _sender_from_inner(d.get("text") or ""), d.get("text") or "")
            item_id = _row_item_id(real_id, parsed, aria)
            if item_id in processed:
                continue
            processed.add(item_id)
            new += 1
            # Heartbeat on rows SCANNED, not rows captured: a re-run skips
            # everything already stored, and counting only new items would print
            # nothing for minutes and look hung.
            if len(processed) % 25 == 0:
                ui.info(SOURCE, f"  ↳ scanned {len(processed)} messages…")
            if item_id in seen:
                report.items_skipped += 1
                continue
            msg = await _open_and_read(
                page, item_id=item_id, real_id=real_id,
                parsed=parsed, aria=aria, account_id=account_id,
            )
            yield msg
            yielded += 1
            if limit is not None and yielded >= limit:
                return

        try:
            moved = await page.evaluate(_SCROLL_JS)
        except Exception:
            moved = False
        await page.wait_for_timeout(450)

        stable = stable + 1 if new == 0 else 0
        if not moved and stable >= 2:
            break
        if stable >= 4:
            break


async def _open_and_read(page, *, item_id, real_id, parsed, aria, account_id) -> dict:
    """Open one message and read its body + attachments. Falls back to list-row
    data on any failure (nothing worse than the old behavior)."""
    base = {
        "item_id": item_id,
        "subject": parsed["subject"],
        "sender_name": parsed["sender"],
        "sender_address": None,
        "recipients": [],
        "cc": [],
        "received_at": parsed["date"],
        "body_text": aria,
        "aria": aria,
        "attachments": [],
        "opened": False,
        "files_expected": "has attachments" in (aria or "").lower(),
    }
    # Only a row with a stable server id can be reliably re-located to click.
    if not real_id:
        return base

    sel = (
        f'div[role=\'option\'][data-convid="{real_id}"], '
        f'div[role=\'option\'][data-itemid="{real_id}"]'
    )
    try:
        loc = page.locator(sel).first
        if await loc.count() == 0:
            return base
        await loc.scroll_into_view_if_needed(timeout=2000)
        await loc.click(timeout=3000)
        await page.wait_for_timeout(1200)
    except Exception as e:
        log.debug("open message %s failed: %s", real_id, e)
        return base

    base["opened"] = True
    body = await _read_body(page, account_id)
    if body:
        base["body_text"] = body
    pane = await _read_pane(page, base["files_expected"])

    # Sender address, date and recipients: what the pane shows, else the old selectors.
    addr = pane.get("sender_address") or await _first_text(page, MESSAGE_SENDER_ADDRESS)
    if addr:
        base["sender_address"] = _clean_address(addr)
    if not base["sender_name"] and pane.get("sender_name"):
        base["sender_name"] = pane["sender_name"]
    for ts in [*(pane.get("dates") or []), await _first_text(page, MESSAGE_TIMESTAMP)]:
        if ts and ts != base["subject"] and to_iso(ts):
            base["received_at"] = ts       # normalized to ISO by the ingest server
            break
    to, cc = pane.get("to") or [], pane.get("cc") or []
    if to or cc:
        base["recipients"], base["cc"] = to + [c for c in cc if c not in to], cc
    else:
        recips = await _read_recipients(page)
        if recips:
            base["recipients"] = recips

    base["attachments"] = await _pane_attachments(page, account_id, pane.get("files") or [])
    if base["files_expected"] and not base["attachments"]:
        # The list says this message has files and none were found: keep the
        # page once, so the attachment tiles can be pinned from it.
        await _dump_once(page, account_id, "attachments")
    return base


async def _first_text(page, selectors) -> str:
    for sel in selectors:
        try:
            loc = page.locator(sel).first
            if await loc.count() == 0:
                continue
            t = (await loc.inner_text(timeout=1000)).strip()
            if t:
                return t
        except Exception:
            continue
    return ""


def _clean_address(s: str) -> str | None:
    m = re.search(r"[\w.+-]+@[\w.-]+\.\w+", s or "")
    return m.group(0) if m else ((s or "").strip() or None)


def _collapse(t: str) -> str:
    return re.sub(r"\n{3,}", "\n\n", t).strip()[:200_000]


_BODY_FALLBACK_JS = """() => {
    const main = document.querySelector("div[role='main']") || document.body;
    let best = "", bestLen = 0;
    main.querySelectorAll("div,section,article").forEach(el => {
        const txt = el.innerText || "";
        if (txt.length > bestLen && txt.length < 500000) { best = txt; bestLen = txt.length; }
    });
    return best;
}"""


async def _read_body(page, account_id) -> str:
    """Reading-pane body text: pinned selectors first, then an iframe body (OWA
    sometimes renders HTML mail in an iframe), then the largest text block."""
    for sel in MESSAGE_BODY:
        try:
            loc = page.locator(sel).first
            if await loc.count() == 0:
                continue
            t = (await loc.inner_text(timeout=1500)).strip()
            if t:
                return _collapse(t)
        except Exception:
            continue
    for fr in page.frames:
        if fr is page.main_frame:
            continue
        try:
            t = (await fr.locator("body").inner_text(timeout=1000)).strip()
            if len(t) >= 20:
                return _collapse(t)
        except Exception:
            continue
    try:
        t = await page.evaluate(_BODY_FALLBACK_JS)
        if t and len(t.strip()) >= 20:
            return _collapse(t.strip())
    except Exception:
        pass
    await _dump_once(page, account_id, "message-body")
    return ""


async def _read_recipients(page) -> list[str]:
    out: list[str] = []
    for group in (MESSAGE_RECIPIENT_TO, MESSAGE_RECIPIENT_CC):
        for sel in group:
            try:
                els = await page.locator(sel).all()
            except Exception:
                els = []
            if not els:
                continue
            for el in els[:50]:
                try:
                    t = (await el.inner_text(timeout=500)).strip()
                except Exception:
                    t = ""
                if t:
                    out.append(t)
            break
    seen: set[str] = set()
    uniq: list[str] = []
    for r in out:
        if r not in seen:
            seen.add(r)
            uniq.append(r)
    return uniq[:100]


def _attachment_filename(label: str) -> str:
    s = (label or "").strip()
    if not s:
        return ""
    s = re.sub(r"^(attachment|pièce\s+jointe)\s*[:\-]?\s*", "", s, flags=re.I)
    s = re.split(r",\s*\d", s)[0]  # drop a trailing size like ", 12 KB"
    return s.strip()[:255]


# Bumped when the reader learns to capture more: messages saved by an older
# reader are opened again on the next run to fill in what it missed.
#   1 - body text only (sender address, recipients, date and files missed)
#   2 - sender address, To/Cc, date and attachments, found by what they look like
_READER = 2

_FILE_EXT = ("pdf|docx?|docm|xlsx?|xlsm|xlsb|pptx?|csv|txt|png|jpe?g|gif|bmp|webp|zip|7z|rar|msg|eml|"
             "ics|html?|rtf|tiff?|heic|mp4|mov|wav|mp3|m4a|vsdx?|xml|json|one|odt|ods|odp")
_FILE_RE = re.compile(r'[^\\/:*?"<>|\n]{1,150}\.(?:' + _FILE_EXT + r")\b", re.I)
_MAX_ATTACHMENT = 150 * 1024 * 1024     # bigger files are recorded by name only

# The open message, read by what things look like rather than by class names,
# which Outlook changes: an address outside the body is the sender, a "To:" /
# "Cc:" label heads the recipients, a full date is the timestamp, and a button
# or list entry whose label is a file name is an attachment tile. Tiles (and
# each tile's own menu button) are marked so Python can click exactly them.
_PANE_JS = r"""(expectFiles) => {
  const SKIP = "[role='tree'], [role='banner'], [aria-label*='Message list' i], " +
               "div[role='option'][data-convid], div[role='option'][data-itemid]";
  const BODY = "[aria-label='Message body' i], div[id^='UniqueMessageBody']";
  const EMAIL = /[\w.+'-]+@[\w-]+(?:\.[\w-]+)+/;
  const FILE = new RegExp('[^\\\\/:*?"<>|\\n]{1,150}\\.(?:__EXT__)\\b', 'i');
  const DATE_FULL = /\b\d{1,2}\/\d{1,2}\/\d{2,4}\b|\b(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\.?\s+\d{1,2},?\s+\d{4}\b/i;
  const DATE_ANY = /\b(?:Mon|Tue|Wed|Thu|Fri|Sat|Sun)[a-z]*\b.*\d|\b\d{1,2}:\d{2}\s*(?:AM|PM)\b|^(?:Today|Yesterday)\b/i;
  const LABEL = /^(To|Cc|Bcc)\s*:?$/i;
  const cut = (s, n) => (s || '').replace(/\s+/g, ' ').trim().slice(0, n);
  const own = e => cut(Array.from(e.childNodes).filter(n => n.nodeType === 3).map(n => n.textContent).join(' '), 300);
  const skip = e => !!e.closest(SKIP);
  const inBody = e => !!e.closest(BODY);
  const visible = e => e.getClientRects().length > 0;
  document.querySelectorAll('[data-ol-tile], [data-ol-menu]').forEach(e => {
    e.removeAttribute('data-ol-tile'); e.removeAttribute('data-ol-menu'); });

  // The message's own box: the nearest ancestor of its body that also holds an
  // address or a To label - the header, recipients and files sit in there.
  const body = Array.from(document.querySelectorAll(BODY)).find(b => !skip(b) && visible(b)) || null;
  const headerish = e => !inBody(e) &&
    (EMAIL.test(own(e) + ' ' + (e.getAttribute('title') || '')) || LABEL.test(own(e)));
  let box = null;
  if (body) {
    let p = body.parentElement;
    for (let i = 0; p && p !== document.body && i < 15; i++, p = p.parentElement) {
      if (Array.from(p.querySelectorAll('*')).some(headerish)) { box = p; break; }
    }
  }
  const root = box || document.querySelector("[role='main']") || document.body;
  const els = Array.from(root.querySelectorAll('*')).filter(e => !skip(e) && !inBody(e) && visible(e));

  // To / Cc: a label, and the people in the row it heads.
  const out = {to: [], cc: []};
  const rows = [];
  for (const e of els) {
    const t = own(e), a = e.getAttribute('aria-label') || '';
    let kind = null, row = null;
    if (LABEL.test(t)) {
      kind = t.replace(/[:\s]/g, '').toLowerCase();
      row = e.parentElement;
      for (let i = 0; row && i < 3 && !cut(row.innerText, 400).replace(/^(To|Cc|Bcc)\s*:?\s*/i, ''); i++)
        row = row.parentElement;
    } else if (/^(To|Cc|Bcc)\b/i.test(a) && cut(e.innerText, 400)) {
      kind = a.match(/^(To|Cc|Bcc)/i)[1].toLowerCase(); row = e;
    }
    if (!kind || !row || rows.includes(row)) continue;
    rows.push(row);
    const names = [];
    const parts = Array.from(row.querySelectorAll("button, [role='button'], a, span[title]"))
      .filter(x => !LABEL.test(cut(x.innerText, 20)));
    const leaves = parts.filter(x => !parts.some(y => y !== x && x.contains(y) && cut(y.innerText, 120)));
    for (const x of leaves) {
      const name = cut(x.innerText, 120).replace(/[;,]\s*$/, '');
      const m = ((x.getAttribute('title') || '') + ' ' + (x.getAttribute('aria-label') || '') + ' ' + name).match(EMAIL);
      const who = name && m && !name.includes(m[0]) ? `${name} <${m[0]}>` : (name || (m ? m[0] : ''));
      if (who && !LABEL.test(who) && !names.includes(who)) names.push(who);
    }
    if (!names.length)
      for (const piece of (row.innerText || '').replace(/^\s*(To|Cc|Bcc)\s*:?\s*/i, '').split(/[;\n]/)) {
        const who = cut(piece, 120);
        if (who && !LABEL.test(who) && !names.includes(who)) names.push(who);
      }
    out[kind === 'to' ? 'to' : 'cc'].push(...names);
  }

  // Sender: the first address in the header that is not a recipient's.
  let sender_address = '', sender_name = '';
  for (const e of els) {
    if (rows.some(r => r.contains(e))) continue;
    const m = (own(e) + ' ' + (e.getAttribute('title') || '') + ' ' + (e.getAttribute('aria-label') || '')).match(EMAIL);
    if (!m) continue;
    sender_address = m[0];
    const holder = e.closest("button, [role='button']") || e.parentElement;
    sender_name = cut((holder ? holder.innerText : '').replace(m[0], '').replace(/[<>]/g, ''), 120);
    break;
  }

  // Dates, best first: a full date in a title, then in text, then a short one.
  const dates = [];
  const add = t => { t = cut(t, 80); if (t && !dates.includes(t)) dates.push(t); };
  for (const e of els) { const t = e.getAttribute('title') || ''; if (t.length < 80 && DATE_FULL.test(t)) add(t); }
  for (const e of els) { const t = own(e); if (t.length < 80 && DATE_FULL.test(t)) add(t); }
  for (const e of els) { const t = own(e); if (t.length < 60 && DATE_ANY.test(t)) add(t); }

  // Attachment tiles: a button / list entry whose label is a file name.
  const tiles = [], files = [];
  const isMenu = (b, tile) => b !== tile &&
    (b.getAttribute('aria-haspopup') || /more|action|option/i.test(b.getAttribute('aria-label') || ''));
  const scan = scope => {
    for (const e of Array.from(scope.querySelectorAll('*'))) {
      if (files.length >= 30) break;
      if (skip(e) || inBody(e) || !visible(e)) continue;
      const hay = e.getAttribute('aria-label') || e.getAttribute('title') || own(e);
      if (!hay || !FILE.test(hay)) continue;
      const tile = e.closest("[role='option'], [role='listitem'], [role='button'], button");
      if (!tile || skip(tile) || tiles.some(t => t === tile || t.contains(tile) || tile.contains(t))) continue;
      const idx = tiles.length;
      tiles.push(tile);
      tile.setAttribute('data-ol-tile', String(idx));
      let menu = Array.from(tile.querySelectorAll("button, [role='button']")).find(b => isMenu(b, tile));
      if (!menu) {          // a chevron right beside the tile, not another file's
        const sib = tile.nextElementSibling;
        const b = sib && (sib.matches("button, [role='button']") ? sib : sib.querySelector("button, [role='button']"));
        if (b && isMenu(b, tile) && !FILE.test(sib.innerText || '')) menu = b;
      }
      if (menu) menu.setAttribute('data-ol-menu', String(idx));
      const lines = (tile.innerText || '').split('\n').map(x => cut(x, 200)).filter(Boolean);
      files.push({idx, label: cut(hay, 300), lines});
    }
  };
  scan(root);
  if (!files.length && expectFiles && root !== document.body) scan(document.body);

  return {found_body: !!body, found_box: !!box, sender_address, sender_name,
          to: out.to, cc: out.cc, dates, files};
}""".replace("__EXT__", _FILE_EXT)

# The open menu's "Download" item, marked for a click; true when there is one.
_MENU_DOWNLOAD_JS = r"""() => {
  document.querySelectorAll('[data-ol-dl]').forEach(e => e.removeAttribute('data-ol-dl'));
  const items = Array.from(document.querySelectorAll(
      "[role='menuitem'], [role='menuitemradio'], [role='menuitemcheckbox']"))
    .filter(e => e.getClientRects().length);
  const dl = items.find(e => /^download$/i.test((e.innerText || e.getAttribute('aria-label') || '').trim()));
  if (dl) dl.setAttribute('data-ol-dl', '1');
  return !!dl;
}"""


def _tile_file_name(f: dict) -> str:
    """The file's name from its tile: a line that is just a name, else its label."""
    for line in f.get("lines") or []:
        if _FILE_RE.fullmatch(line.strip()):
            return line.strip()[:255]
    label = _attachment_filename(f.get("label") or "")
    m = _FILE_RE.search(label)
    return (m.group(0).strip() if m else label)[:255]


async def _download_tile(page, idx: int):
    """Download one attachment through its own menu (or a right-click on it).

    Only that tile's menu is used, so the file that comes down is the one the
    tile names - never whichever Download button happens to be first on the page.
    """
    tile = page.locator(f'[data-ol-tile="{idx}"]').first
    menu = page.locator(f'[data-ol-menu="{idx}"]').first
    openers = []
    if await menu.count():
        openers.append(lambda: menu.click(timeout=3000))
    openers.append(lambda: tile.click(button="right", timeout=3000))
    for open_menu in openers:
        with contextlib.suppress(Exception):
            await tile.hover(timeout=1500)
        try:
            await open_menu()
        except Exception:
            continue
        await page.wait_for_timeout(700)
        try:
            has = await page.evaluate(_MENU_DOWNLOAD_JS)
        except Exception:
            has = False
        if has:
            try:
                async with page.expect_download(timeout=30_000) as di:
                    await page.locator('[data-ol-dl="1"]').first.click(timeout=3000)
                return await di.value
            except Exception as e:
                log.debug("attachment %d: Download gave no file: %s", idx, e)
        with contextlib.suppress(Exception):
            await page.keyboard.press("Escape")
            await page.wait_for_timeout(300)
    # Last: a Download button inside this very tile.
    try:
        btn = tile.locator("button[aria-label^='Download' i], [role='button'][aria-label^='Download' i]").first
        if await btn.count():
            async with page.expect_download(timeout=30_000) as di:
                await btn.click(timeout=3000)
            return await di.value
    except Exception:
        pass
    return None


async def _pane_attachments(page, account_id: str, files: list[dict]) -> list[dict]:
    out: list[dict] = []
    for f in files[:20]:
        name = _tile_file_name(f)
        if not name:
            continue
        payload: dict = {"filename": name}
        dl = await _download_tile(page, f["idx"])
        if dl is not None:
            got = dl.suggested_filename or name
            target = paths().downloads(account_id) / f"{uuid.uuid4().hex[:8]}-{got}"
            try:
                await dl.save_as(str(target))
                size = target.stat().st_size
                if 0 < size <= _MAX_ATTACHMENT:
                    raw = target.read_bytes()
                    payload = {"filename": got, "byte_size": len(raw),
                               "data_b64": base64.b64encode(raw).decode("ascii")}
                elif size:
                    payload["byte_size"] = size          # too big to keep: name and size only
            except Exception as e:
                log.debug("attachment save failed: %s", e)
            finally:
                with contextlib.suppress(Exception):
                    target.unlink()                       # the bytes live in the blob store now
        out.append(payload)
    return out


async def _read_pane(page, expect_files: bool) -> dict:
    try:
        return await page.evaluate(_PANE_JS, expect_files)
    except Exception as e:
        log.debug("reading pane read failed: %s", e)
        return {}


_dumped_tags: set[str] = set()


async def _dump_once(page, account_id, tag) -> None:
    if tag in _dumped_tags:
        return
    _dumped_tags.add(tag)
    try:
        html = await page.content()
    except Exception:
        return
    out = paths().logs / f"{account_id}-outlook-{tag}.html"
    try:
        out.parent.mkdir(parents=True, exist_ok=True)
        out.write_text(html, encoding="utf-8", errors="replace")
        ui.info(SOURCE, f"saved a DOM dump to pin the {tag} selectors: {out}")
    except Exception:
        pass


# Trailing UI phrases Outlook appends to row aria-labels; stripped from content.
_ARIA_TRAILERS = (
    "No conversations selected",
    "Has attachments",
)
_INITIALS_RE = re.compile(r"^[A-Z0-9]{1,3}$")


def _sender_from_inner(inner: str) -> str:
    """The row's visible text is like "ZR\\nziko red1\\n…"; return the first line
    that isn't an avatar-initials token."""
    for line in (inner or "").splitlines():
        line = line.strip()
        if line and not _INITIALS_RE.match(line):
            return line[:80]
    return ""


def _parse_row_aria(aria: str, sender_hint: str = "", row_text: str = "") -> dict:
    """Split a row aria-label into sender / subject / date.

    The aria-label reads "<sender> <subject…> <date> <preview…>". The sender is
    taken from the row's visible text (reliable); we then strip that prefix off
    the aria-label and cut the remainder at the date to get the subject. The full
    aria-label is still stored as body_text, so search always works.
    """
    text = aria
    for t in _ARIA_TRAILERS:
        text = text.replace(t, " ")
    text = re.sub(r"\s+", " ", text).strip()

    sender = sender_hint.strip()
    rest = text
    if sender and text.lower().startswith(sender.lower()):
        rest = text[len(sender):].strip()

    m = _DATE_RE.search(rest)
    date = m.group(0).strip() if m else ""
    subject = (rest[: m.start()].strip() if m else rest).strip()
    # A subject holding a time or date of its own ("Moved to 3:00 PM") was cut
    # short above. The row's visible text has the subject on a line of its own:
    # a longer line that the aria-label also starts with is the whole subject.
    for line in (row_text or "").split("\n"):
        line = line.strip()
        if len(line) > len(subject) and line.lower() != sender.lower() and rest.startswith(line) \
                and line.startswith(subject):
            subject = line
            m = _DATE_RE.search(rest, len(line))
            date = m.group(0).strip() if m else ""
    if not subject:
        subject = rest[:120].strip() or (aria[:120] if aria else "(no subject)")
    subject = subject[:200]

    return {"sender": sender or None, "subject": subject, "date": date or None}
