"""Contacts DOM scraper via Outlook People.

On outlook.live.com/people the contact list is a Fluent **grid**: role=grid with
role=row rows. The first row is a header (role=columnheader cells); each contact
is a data row (role=gridcell cells) whose text holds the avatar initials, display
name, email and phone. We read the rows directly — no per-row click needed.
"""
from __future__ import annotations

import hashlib
import logging
import re

from m365_lake import log_ui as ui
from m365_lake.browser import CookiesExpired, goto_or_fail
from m365_lake.config import surface_url

from .base import ScrapeContext, ScrapeReport

log = logging.getLogger("m365_lake.scrapers.contacts")

SOURCE = "contacts"

GRID = "[role='grid']"
DATA_ROW = "div[role='row']:has([role='gridcell'])"

_EMAIL_RE = re.compile(r"[^\s|]+@[^\s|]+\.[^\s|]+")
_PHONE_RE = re.compile(r"\+?\d[\d\s().\-]{5,}\d")

# Harvest data rows from the contacts grid. Strips Fluent glyph chars
# (private-use area) and splits each row's gridcells.
_ROWS_JS = r"""
() => {
  const strip = s => (s||'').replace(/[-]/g,'').replace(/\s+/g,' ').trim();
  const rows = [...document.querySelectorAll("div[role='row']")]
    .filter(r => r.querySelector("[role='gridcell']"));   // exclude the header row
  return rows.map(r => {
    const cells = [...r.querySelectorAll("[role='gridcell']")].map(c => strip(c.innerText)).filter(Boolean);
    const whole = strip(r.innerText);
    return { cells, whole, rid: r.getAttribute('data-automationid') || r.id || null };
  });
}
"""


def _parse_row(cells: list[str], whole: str) -> dict | None:
    m = _EMAIL_RE.search(whole)
    email = m.group(0) if m else None
    mp = _PHONE_RE.search(whole)
    phone = mp.group(0).strip() if mp else None

    name = None
    for c in cells:
        if not c or c == email or c == phone:
            continue
        if re.fullmatch(r"[A-Z]{1,3}", c):        # avatar initials
            continue
        if "@" in c:
            continue
        if re.fullmatch(r"\+?[\d\s().\-]+", c):    # phone-like cell
            continue
        name = c
        break
    if name:
        name = _strip_avatar_initials(name)
    if not name and email:
        name = email.split("@", 1)[0]
    if not name:
        return None
    return {"name": name, "email": email, "phone": phone}


def _strip_avatar_initials(name: str) -> str:
    """The name cell is prefixed with the avatar's initials (e.g. "AS asds sds").
    Strip a leading 1–3 letter all-caps token when its first letter matches the
    following word's first letter (the avatar is always derived from the name)."""
    parts = name.split()
    if len(parts) >= 2 and re.fullmatch(r"[A-Z]{1,3}", parts[0]):
        if parts[1] and parts[0][0].lower() == parts[1][0].lower():
            return " ".join(parts[1:])
    return name


async def scrape(ctx: ScrapeContext) -> ScrapeReport:
    report = ScrapeReport(source=SOURCE)
    seen = await ctx.ingest.seen_ids(ctx.account_id, SOURCE) if not ctx.full else set()
    budget = ctx.max_items

    url = surface_url(ctx.account_id, "people")
    if not url:
        ui.err(SOURCE, "no people url for this account type")
        report.errors.append("contacts not available for this account type")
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

    ui.info(SOURCE, "waiting for the contacts grid to render…")
    try:
        await page.wait_for_selector(DATA_ROW, timeout=20_000)
    except Exception:
        pass
    await page.wait_for_timeout(1500)

    await ctx.ingest.post_folder({
        "account_id": ctx.account_id,
        "display_name": ctx.display_name,
        "source": SOURCE,
        "folder_id": "default",
        "name": "Contacts",
        "full_path": "Contacts",
    })

    if not await page.locator(DATA_ROW).count():
        # Could be an empty address book or a changed layout — say which.
        try:
            body = (await page.inner_text("body", timeout=3000)).lower()
        except Exception:
            body = ""
        if any(
            k in body
            for k in ("your contacts", "new contact", "vos contacts", "nouveau contact", "aucun contact")
        ):
            ui.ok(SOURCE, "no contacts in this account")
        else:
            ui.warn(SOURCE, "no contact rows found; DOM selectors may need updating")
            report.errors.append("no contact rows found; DOM selectors may need updating")
        await page.close()
        return report

    # Harvest, scrolling the grid to pull any virtualized rows.
    by_id: dict[str, dict] = {}
    stable = 0
    for _ in range(20):
        before = len(by_id)
        for row in await page.evaluate(_ROWS_JS):
            parsed = _parse_row(row.get("cells") or [], row.get("whole") or "")
            if not parsed:
                continue
            key = (row.get("rid") or parsed["email"] or parsed["name"])
            by_id.setdefault(key, parsed)
        try:
            await page.evaluate(
                "() => { const g = document.querySelector(\"[role='grid']\");"
                " if (g) g.scrollTop = g.scrollHeight; }")
        except Exception:
            pass
        await page.wait_for_timeout(500)
        stable = stable + 1 if (by_id and len(by_id) == before) else 0
        if stable >= 2:
            break

    ui.ok(SOURCE, f"found {len(by_id)} contacts")

    for c in by_id.values():
        if budget is not None and budget <= 0:
            break
        key = (c["email"] or c["name"])
        cid = hashlib.sha1(key.encode("utf-8", errors="replace")).hexdigest()[:20]
        if cid in seen:
            report.items_skipped += 1
            continue
        await ctx.ingest.post_item({
            "account_id": ctx.account_id,
            "display_name": ctx.display_name,
            "source": SOURCE,
            "item_id": cid,
            "folder_id": "default",
            "item_type": "contact",
            "subject": c["name"],
            "sender_name": c["name"],
            "sender_address": c["email"],
            "recipients": [{"name": c["name"], "address": c["email"], "kind": "email"}] if c["email"] else [],
            "received_at": None,
            "body_text": "\n".join(filter(None, [c["name"], c["email"], c["phone"]])),
            "raw_meta": {"email": c["email"], "phone": c["phone"]},
            "attachments": [],
        })
        report.items_new += 1
        seen.add(cid)
        if budget is not None:
            budget -= 1

    await page.close()
    return report
