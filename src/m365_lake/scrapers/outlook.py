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
import hashlib
import logging
import re
from pathlib import Path

from m365_lake import log_ui as ui
from m365_lake.browser import CookiesExpired, goto_or_fail
from m365_lake.config import paths, surface_url

from .base import ScrapeContext, ScrapeReport
from .outlook_selectors import (
    ATTACHMENT_DOWNLOAD,
    ATTACHMENT_ROW,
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
# A date-ish token inside a row aria-label: "Fri 11/12", "11/12/2025", "3:04 PM".
_DATE_RE = re.compile(
    r"\b(?:Mon|Tue|Wed|Thu|Fri|Sat|Sun)?\s*\d{1,2}[/\-]\d{1,2}(?:[/\-]\d{2,4})?"
    r"(?:\s+\d{1,2}:\d{2}\s*(?:AM|PM))?\b"
)


async def scrape(ctx: ScrapeContext) -> ScrapeReport:
    report = ScrapeReport(source=SOURCE)
    seen = await ctx.ingest.seen_ids(ctx.account_id, SOURCE) if not ctx.full else set()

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
                },
                "attachments": atts,
            })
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
            parsed = _parse_row_aria(aria, _sender_from_inner(d.get("text") or ""))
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
        "received_at": parsed["date"],
        "body_text": aria,
        "aria": aria,
        "attachments": [],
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

    body = await _read_body(page, account_id)
    if body:
        base["body_text"] = body
    addr = await _first_text(page, MESSAGE_SENDER_ADDRESS)
    if addr:
        base["sender_address"] = _clean_address(addr)
    ts = await _first_text(page, MESSAGE_TIMESTAMP)
    if ts:
        base["received_at"] = ts  # normalized to ISO by the ingest server
    recips = await _read_recipients(page)
    if recips:
        base["recipients"] = recips
    base["attachments"] = await _list_attachments(page, account_id)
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


async def _try_attachment_download(page, att):
    """Download an attachment's bytes only via an explicit Download control that is
    already present — never by clicking the tile (which opens a preview/new tab)."""
    for sel in ATTACHMENT_DOWNLOAD:
        try:
            btn = page.locator(sel).first
            if await btn.count() == 0:
                continue
            async with page.expect_download(timeout=12_000) as di:
                await btn.dispatch_event("click")
            return await di.value
        except Exception:
            continue
    return None


async def _list_attachments(page, account_id, *, cap: int = 20) -> list[dict]:
    """Capture attachment filenames (metadata); download bytes when a plain
    Download control is exposed. Metadata-only entries still record the file."""
    rows = []
    for sel in ATTACHMENT_ROW:
        try:
            found = await page.locator(sel).all()
        except Exception:
            found = []
        if found:
            rows = found
            break
    out: list[dict] = []
    for att in rows[:cap]:
        try:
            label = (await att.get_attribute("aria-label") or "").strip()
        except Exception:
            label = ""
        fn = _attachment_filename(label)
        if not fn:
            continue
        payload: dict = {"filename": fn}
        dl = await _try_attachment_download(page, att)
        if dl is not None:
            try:
                target = paths().downloads(account_id) / (dl.suggested_filename or fn)
                await dl.save_as(str(target))
                raw = Path(target).read_bytes()
                if raw:
                    payload = {
                        "filename": dl.suggested_filename or fn,
                        "byte_size": len(raw),
                        "data_b64": base64.b64encode(raw).decode("ascii"),
                    }
            except Exception as e:
                log.debug("attachment save failed: %s", e)
        out.append(payload)
    return out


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


def _parse_row_aria(aria: str, sender_hint: str = "") -> dict:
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
    if not subject:
        subject = rest[:120].strip() or (aria[:120] if aria else "(no subject)")
    subject = subject[:200]

    return {"sender": sender or None, "subject": subject, "date": date or None}
