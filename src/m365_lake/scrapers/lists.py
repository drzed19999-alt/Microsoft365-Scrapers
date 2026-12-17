"""Microsoft Lists DOM scraper (consumer lists.live.com / work SharePoint).

Lists Home shows one tile per list (data-automationid="sp-ListsHome-list-tile");
an empty list's tile title reads "Get started" with aria-label "Get started in
<ListName>", a populated list's title is the list name. We enumerate the tiles
(a list = a folder), then open each and read its rows.

A list's item grid is the same odsp "DetailsList" component as OneDrive — a
role=grid with role=row[data-automationid^='row-'] rows, each item's title in a
role=rowheader cell and the other columns as role=gridcell — so item reading
reuses that verified structure (field names aside). The account this was pinned
against had only an empty list, so item capture is defensive but component-exact.
"""
from __future__ import annotations

import hashlib
import logging
import re

from m365_lake import log_ui as ui
from m365_lake.browser import CookiesExpired, goto_or_fail, scroll_until_stable
from m365_lake.config import surface_url

from .base import ScrapeContext, ScrapeReport

log = logging.getLogger("m365_lake.scrapers.lists")

SOURCE = "lists"

TILE = "[data-automationid='sp-ListsHome-list-tile']"
TILE_TITLE = "[data-automationid='sp-ListsHome-list-title']"
ROW = "div[role='row'][data-automationid^='row-']"
ROW_HEADER = "[role='rowheader']"
GRIDCELL = "[role='gridcell']"

_GETSTARTED_RE = re.compile(r"(?:get started in|commencer dans|prise en main de)\s+(.+)$", re.I)

# The Lists home opens an onboarding/"Take tour" dialog whose backdrop
# (fui-DialogSurface__backdrop) intercepts clicks on the list tiles; dismiss it.
_DISMISS = [
    "button[aria-label='Close dialog']",
    "button[aria-label='Close banner']",
    "button[aria-label='Close']",
    "button[aria-label*='Close' i]",
    "button[aria-label*='Fermer' i]",
    "div[role='dialog'] button[aria-label*='Close' i]",
    "div[role='dialog'] button[aria-label*='Fermer' i]",
    "div[role='alertdialog'] button[aria-label*='Close' i]",
]


async def _dismiss_overlays(page) -> None:
    """Close any onboarding dialog/banner so tile clicks aren't intercepted."""
    for _ in range(3):
        backdrop = page.locator("div[class*='DialogSurface__backdrop']")
        buttons = [page.locator(s).first for s in _DISMISS]
        if await backdrop.count() == 0 and not any(
            [await b.count() for b in buttons]
        ):
            return
        try:
            await page.keyboard.press("Escape")
            await page.wait_for_timeout(400)
        except Exception:
            pass
        for sel in _DISMISS:
            try:
                b = page.locator(sel).first
                if await b.count() and await b.is_visible():
                    await b.click(timeout=1500)
                    await page.wait_for_timeout(400)
            except Exception:
                continue


def _list_name(title: str, aria: str) -> str:
    title = (title or "").strip()
    if title and title.lower() != "get started":
        return title
    m = _GETSTARTED_RE.search((aria or "").strip())
    if m:
        return m.group(1).strip()
    return title or (aria or "").strip() or "list"


async def scrape(ctx: ScrapeContext) -> ScrapeReport:
    report = ScrapeReport(source=SOURCE)
    seen = await ctx.ingest.seen_ids(ctx.account_id, SOURCE) if not ctx.full else set()
    budget = ctx.max_items

    url = surface_url(ctx.account_id, "lists")
    if not url:
        ui.err(SOURCE, "no lists url for this account type")
        report.errors.append("lists not available for this account type")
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

    ui.info(SOURCE, "waiting for Lists home to render…")
    await page.wait_for_timeout(8000)
    await _dismiss_overlays(page)

    tiles = page.locator(TILE)
    n = await tiles.count()
    inventory: list[dict] = []
    for i in range(n):
        tile = tiles.nth(i)
        try:
            title = ""
            tt = tile.locator(TILE_TITLE).first
            if await tt.count():
                title = (await tt.inner_text(timeout=800)).strip()
            aria = (await tile.get_attribute("aria-label")) or ""
        except Exception:
            continue
        name = _list_name(title, aria)
        inventory.append({"index": i, "name": name})

    ui.ok(SOURCE, f"discovered {len(inventory)} lists: {', '.join(x['name'] for x in inventory) or '(none)'}")

    for entry in inventory:
        lid = hashlib.sha1(entry["name"].encode("utf-8", errors="replace")).hexdigest()[:20]
        await ctx.ingest.post_folder({
            "account_id": ctx.account_id,
            "display_name": ctx.display_name,
            "source": SOURCE,
            "folder_id": lid,
            "name": entry["name"],
            "full_path": entry["name"],
        })

    for entry in inventory:
        if budget is not None and budget <= 0:
            break
        lid = hashlib.sha1(entry["name"].encode("utf-8", errors="replace")).hexdigest()[:20]
        ui.step(SOURCE, f"opening list: {entry['name']}")
        # Re-locate the tile each time (we navigate back to home between lists).
        try:
            await page.goto(url, wait_until="domcontentloaded", timeout=45_000)
            await page.wait_for_timeout(5000)
            await _dismiss_overlays(page)
            tile = page.locator(TILE).nth(entry["index"])
            await tile.click(timeout=5000)
            await page.wait_for_timeout(7000)
        except Exception as e:
            ui.warn(SOURCE, f"  ↳ couldn't open: {e}")
            report.errors.append(f"open list {entry['name']}: {e}")
            continue

        rows = page.locator(ROW)
        if await rows.count():
            await scroll_until_stable(page, ROW, max_loops=25, idle_ms=700)
        rc = await rows.count()
        ui.info(SOURCE, f"  ↳ {rc} items")

        for i in range(rc):
            if budget is not None and budget <= 0:
                break
            row = rows.nth(i)
            try:
                row_key = await row.get_attribute("data-automationid") or f"row-{i}"
                title = ""
                rh = row.locator(ROW_HEADER).first
                if await rh.count():
                    title = (await rh.inner_text(timeout=800)).strip()
                cells = row.locator(GRIDCELL)
                cc = await cells.count()
                field_texts = []
                for j in range(cc):
                    try:
                        t = (await cells.nth(j).inner_text(timeout=400)).strip()
                        if t:
                            field_texts.append(t)
                    except Exception:
                        continue
            except Exception:
                continue

            body = "\n".join(filter(None, [title, *field_texts]))
            if not body:
                continue
            iid = hashlib.sha1((lid + "::" + row_key + "::" + body[:120]).encode("utf-8", errors="replace")).hexdigest()[:20]
            if iid in seen:
                report.items_skipped += 1
                continue
            await ctx.ingest.post_item({
                "account_id": ctx.account_id,
                "display_name": ctx.display_name,
                "source": SOURCE,
                "item_id": iid,
                "folder_id": lid,
                "item_type": "list_item",
                "subject": title or (field_texts[0] if field_texts else "(item)"),
                "sender_name": None,
                "sender_address": None,
                "recipients": [],
                "received_at": None,
                "body_text": body,
                "raw_meta": {"list": entry["name"], "fields": field_texts},
                "attachments": [],
            })
            report.items_new += 1
            seen.add(iid)
            if budget is not None:
                budget -= 1

    await page.close()
    return report
