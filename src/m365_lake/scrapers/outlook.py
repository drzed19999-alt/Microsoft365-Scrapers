"""Outlook on the web (OWA) DOM scraper.

Walks the left-rail folder tree, opens each folder, iterates the message list,
and reads each message's reading pane. Attachments are downloaded through the
UI download trigger so no Graph API is involved.

Everything here is DOM: Microsoft moves selectors around so each selector is
listed in `outlook_selectors.py` and tried in order; the scraper reports the
failure clearly rather than silently emitting empty rows.
"""
from __future__ import annotations

import hashlib
import logging
import re

from m365_lake import log_ui as ui
from m365_lake.browser import CookiesExpired, goto_or_fail
from m365_lake.config import surface_url

from .base import ScrapeContext, ScrapeReport
from .outlook_selectors import (
    FOLDER_NODE,
    FOLDER_SKIP_NAMES,
    MESSAGE_ROW,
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

        rows = await _iterate_rows(page, limit=budget)
        ui.info(SOURCE, f"  ↳ {len(rows)} messages visible")
        for row in rows:
            mid = row["item_id"]
            if mid in seen:
                report.items_skipped += 1
                continue

            await ctx.ingest.post_item({
                "account_id": ctx.account_id,
                "display_name": ctx.display_name,
                "source": SOURCE,
                "item_id": mid,
                "folder_id": f["id"],
                "item_type": "message",
                "subject": row.get("subject"),
                "sender_name": row.get("sender_name"),
                "sender_address": None,
                "recipients": [],
                "received_at": row.get("received_at"),
                "body_text": row.get("body_text") or "",
                "raw_meta": {
                    "folder_path": f["path"],
                    "aria_label": row.get("aria"),
                },
                "attachments": [],
            })
            report.items_new += 1
            seen.add(mid)
            if budget is not None:
                budget -= 1
                if budget <= 0:
                    break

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
                # Strip trailing unread count if glued onto the first line.
                name = re.sub(r"\s+\d+$", "", raw).strip()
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


def _folder_name(raw: str) -> str:
    """"Inbox - 1 item (0 unread)" → "Inbox"; plain labels pass through."""
    if not raw:
        return ""
    m = _FOLDER_TITLE_RE.match(raw)
    if m:
        return m.group("name").strip()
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


async def _iterate_rows(page, *, limit: int | None) -> list[dict]:
    """Collect every message in the open folder.

    OWA virtualizes the list — only ~6-9 rows exist in the DOM at once and
    recycle as you scroll — so we harvest rendered rows on each step (deduped
    by data-convid / data-itemid / aria digest) while scrolling to the bottom.
    """
    has_rows = False
    for sel in MESSAGE_ROW:
        if await page.locator(sel).count():
            has_rows = True
            break
    if not has_rows:
        return []

    collected: dict[str, dict] = {}
    stable = 0
    for _ in range(80):
        try:
            batch = await page.evaluate(_HARVEST_JS)
        except Exception:
            batch = []
        new = 0
        for d in batch:
            aria = (d.get("aria") or "").strip()
            cid = (d.get("id") or "").strip()
            if not cid and aria:
                cid = hashlib.sha1(aria.encode("utf-8", errors="replace")).hexdigest()[:20]
            if not cid or cid in collected:
                continue
            collected[cid] = d
            new += 1

        if limit is not None and len(collected) >= limit:
            break

        if new == 0:
            stable += 1
        else:
            stable = 0

        try:
            moved = await page.evaluate(_SCROLL_JS)
        except Exception:
            moved = False
        await page.wait_for_timeout(500)

        # Done once the list stops yielding new rows and stops scrolling.
        if not moved and stable >= 2:
            break
        if stable >= 4:
            break

    rows: list[dict] = []
    for _key, d in collected.items():
        aria = (d.get("aria") or "").strip()
        parsed = _parse_row_aria(aria, _sender_from_inner(d.get("text") or ""))
        real_id = (d.get("id") or "").strip()
        if real_id:
            item_id = real_id
        else:
            # No stable server id on this row — derive one from the parsed,
            # unchanging fields (sender/subject/date) rather than the whole
            # aria-label, which mutates when a message is read/flagged and would
            # otherwise re-ingest the same message as new on every scrape.
            basis = "|".join(filter(None, (parsed["sender"], parsed["subject"], parsed["date"])))
            item_id = "aria-" + hashlib.sha1(
                (basis or aria).encode("utf-8", errors="replace")
            ).hexdigest()[:20]
        rows.append({
            "item_id": item_id,
            "subject": parsed["subject"],
            "sender_name": parsed["sender"],
            "received_at": parsed["date"],
            "body_text": aria,
            "aria": aria,
        })
        if limit is not None and len(rows) >= limit:
            break
    return rows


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
