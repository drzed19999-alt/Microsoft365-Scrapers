"""SharePoint DOM scraper: discover sites, walk document libraries, download files."""
from __future__ import annotations

import base64
import logging
import re
from pathlib import Path

from m365_lake import log_ui as ui
from m365_lake.browser import CookiesExpired, goto_or_fail, scroll_until_stable
from m365_lake.config import paths, surface_url

from .base import ScrapeContext, ScrapeReport

log = logging.getLogger("m365_lake.scrapers.sharepoint")

SOURCE = "sharepoint"

ROW = [
    "div[role='row'][data-automationid='FieldRender-name']",
    "div[role='row'][data-list-index]",
    "div[role='row']",
]
NAME_CELL = "a[data-automationid='FieldRender-name'], span[data-automationid='name']"
COMMAND_DOWNLOAD = [
    "button[name='Download']",
    "button[aria-label='Download']",
    "button[data-automationid='downloadCommand']",
]


async def scrape(ctx: ScrapeContext) -> ScrapeReport:
    report = ScrapeReport(source=SOURCE)
    seen = await ctx.ingest.seen_ids(ctx.account_id, SOURCE) if not ctx.full else set()
    budget = ctx.max_items

    url = surface_url(ctx.account_id, "sharepoint")
    if not url:
        ui.warn(SOURCE, "sharepoint is not available for personal Microsoft accounts")
        report.errors.append("sharepoint is not available for personal Microsoft accounts")
        return report

    ui.step(SOURCE, f"navigating to {url}")
    page = await ctx.browser.new_page()
    try:
        await goto_or_fail(page, url)
    except CookiesExpired as e:
        ui.err(SOURCE, "cookies expired — re-run `m365-lake login`")
        report.errors.append(f"cookies_expired: {e}")
        return report

    ui.info(SOURCE, "waiting for landing page…")
    await page.wait_for_timeout(5000)

    sites = await _discover_sites(page)
    ui.ok(SOURCE, f"discovered {len(sites)} sites")
    for s in sites:
        await ctx.ingest.post_folder({
            "account_id": ctx.account_id,
            "display_name": ctx.display_name,
            "source": SOURCE,
            "folder_id": s["url"],
            "name": s["name"],
            "full_path": s["name"],
        })

    for s in sites:
        if budget is not None and budget <= 0:
            break
        try:
            lib_url = _default_library_url(s["url"])
            await goto_or_fail(page, lib_url)
            await page.wait_for_timeout(4000)
        except CookiesExpired as e:
            report.errors.append(f"cookies_expired: {e}")
            break
        except Exception as e:
            report.errors.append(f"open site {s['name']}: {e}")
            continue

        for entry in await _list_items(page):
            if budget is not None and budget <= 0:
                break
            iid = f"{s['url']}::{entry['name']}"
            if iid in seen:
                report.items_skipped += 1
                continue

            atts_payload: list[dict] = []
            if not entry["is_folder"]:
                try:
                    await entry["_locator"].click(timeout=3000)
                    await page.wait_for_timeout(500)
                    payload = await _download_current(page, ctx.account_id)
                    if payload:
                        atts_payload.append(payload)
                        report.attachments += 1
                        report.bytes_downloaded += payload["byte_size"]
                except Exception as e:
                    report.errors.append(f"download {iid}: {e}")

            await ctx.ingest.post_item({
                "account_id": ctx.account_id,
                "display_name": ctx.display_name,
                "source": SOURCE,
                "item_id": iid,
                "folder_id": s["url"],
                "item_type": "folder" if entry["is_folder"] else "file",
                "subject": entry["name"],
                "sender_name": None,
                "sender_address": None,
                "recipients": [],
                "received_at": None,
                "body_text": f"{s['name']} / {entry['name']}",
                "raw_meta": {"site_url": s["url"], "web_url": page.url},
                "attachments": atts_payload,
            })
            report.items_new += 1
            seen.add(iid)
            if budget is not None:
                budget -= 1

    await page.close()
    return report


async def _discover_sites(page) -> list[dict]:
    anchors = await page.eval_on_selector_all(
        "a[href*='.sharepoint.com']",
        "els => els.map(e => ({href: e.href, text: (e.innerText||'').trim()}))",
    )
    out: dict[str, dict] = {}
    for a in anchors:
        m = re.match(r"(https?://[^/]+\.sharepoint\.com/sites/[^/?#]+)", a["href"] or "")
        if not m:
            continue
        key = m.group(1)
        out.setdefault(key, {"url": key, "name": a["text"] or key})
    return list(out.values())[:50]


def _default_library_url(site_url: str) -> str:
    return f"{site_url}/Shared%20Documents/Forms/AllItems.aspx"


async def _list_items(page) -> list[dict]:
    for sel in ROW:
        if await page.locator(sel).count():
            await scroll_until_stable(page, sel, max_loops=15, idle_ms=700)
            rows = page.locator(sel)
            break
    else:
        return []

    out: list[dict] = []
    n = await rows.count()
    for i in range(n):
        row = rows.nth(i)
        try:
            name_el = row.locator(NAME_CELL).first
            name = (await name_el.inner_text(timeout=1000)).strip()
            aria = (await row.get_attribute("aria-label")) or ""
        except Exception:
            continue
        if not name:
            continue
        is_folder = "folder" in aria.lower()
        out.append({"name": name, "is_folder": is_folder, "_locator": row})
    return out


async def _download_current(page, account_id: str) -> dict | None:
    for sel in COMMAND_DOWNLOAD:
        btn = page.locator(sel).first
        if await btn.count() == 0:
            continue
        try:
            async with page.expect_download(timeout=30_000) as dl_info:
                await btn.click(timeout=3000)
            dl = await dl_info.value
            target = paths().downloads(account_id) / dl.suggested_filename
            await dl.save_as(str(target))
            raw = Path(target).read_bytes()
            return {
                "filename": dl.suggested_filename,
                "byte_size": len(raw),
                "data_b64": base64.b64encode(raw).decode("ascii"),
            }
        except Exception:
            continue
    return None
