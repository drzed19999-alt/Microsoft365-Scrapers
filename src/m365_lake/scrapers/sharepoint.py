"""SharePoint DOM scraper: discover sites, walk document libraries, download files."""
from __future__ import annotations

import base64
import logging
import re
from pathlib import Path

from m365_lake import log_ui as ui
from m365_lake.browser import CookiesExpired, goto_or_fail, scroll_until_stable
from m365_lake.config import paths, surface_urls

from .base import ScrapeContext, ScrapeReport

log = logging.getLogger("m365_lake.scrapers.sharepoint")

SOURCE = "sharepoint"

ROW = [
    "div[role='row'][data-automationid^='row-']",
    "div[role='row'][data-selection-index]",
    "div[role='row'][data-automationid='FieldRender-name']",
    "div[role='row'][data-list-index]",
    "div[role='row']",
]
NAME_CELL_DATA = (
    "[role='rowheader'][data-automationid='field-LinkFilename'], "
    "[role='gridcell'] [data-automationid='FieldRenderer-name'], "
    "[role='rowheader'] [data-automationid='FieldRenderer-name'], "
    "a[data-automationid='FieldRender-name'], "
    "span[data-automationid='name']"
)
ICON_IMG = "[data-automationid='field-DocIcon'] img"
MORE_ACTIONS = "button[data-automationid='moreActionsHeroField']"
SELECTION_CHECKBOX = "input[data-automationid='selection-checkbox']"
COMMAND_DOWNLOAD = [
    "button[data-automationid='downloadCommand']",
    "[role='menuitem'][data-automationid='downloadCommand']",
    "button[data-automationid='download']",
    "[role='menuitem'][data-automationid='download']",
    "[data-command-key='download']",
    "[role='menuitem']:has(i[data-icon-name='Download'])",
    "button:has(i[data-icon-name='Download'])",
    "button[name='Download']",
    "button[name='Télécharger']",
    "button[aria-label='Download']",
    "button[aria-label='Télécharger']",
    "button[aria-label^='Download']",
    "button[aria-label^='Télécharger']",
    "[role='menuitem']:has-text('Download')",
    "[role='menuitem']:has-text('Télécharger')",
    "[role='menuitem']:has-text('Descargar')",
    "[role='menuitem']:has-text('Herunterladen')",
]
FOLDER_ICON_MARKERS = ("folder", "dossier", "carpeta", "ordner", "cartella")
_EXT_RE = re.compile(r"\.[A-Za-z0-9]{1,5}$")


async def scrape(ctx: ScrapeContext) -> ScrapeReport:
    report = ScrapeReport(source=SOURCE)
    seen = await ctx.ingest.seen_ids(ctx.account_id, SOURCE) if not ctx.full else set()
    budget = ctx.max_items

    urls = surface_urls(ctx.account_id, "sharepoint")
    if not urls:
        ui.warn(SOURCE, "sharepoint is not available for personal Microsoft accounts")
        report.errors.append("sharepoint is not available for personal Microsoft accounts")
        return report

    page = await ctx.browser.new_page()
    sites: list[dict] = []
    for i, url in enumerate(urls, 1):
        suffix = f"  (candidate {i}/{len(urls)})" if len(urls) > 1 else ""
        ui.step(SOURCE, f"navigating to {url}{suffix}")
        try:
            await goto_or_fail(page, url)
        except CookiesExpired as e:
            ui.err(SOURCE, "cookies expired — re-send the session bridge, or `m365-lake login`")
            report.errors.append(f"cookies_expired: {e}")
            await page.close()
            return report
        except Exception as e:
            ui.warn(SOURCE, f"  ↳ nav failed: {e}")
            continue

        ui.info(SOURCE, "waiting for landing page…")
        await page.wait_for_timeout(5000)

        sites = await _discover_sites(page)
        if sites:
            break
        ui.warn(SOURCE, f"  ↳ no sites discovered on {page.url}")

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
                    payload = await _download_row(page, entry["_locator"], ctx.account_id)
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
        href = a.get("href") or ""
        # Skip personal OneDrive for Business host (<tenant>-my.sharepoint.com).
        if "-my.sharepoint.com" in href.lower():
            continue
        m = re.match(r"(https?://[^/]+\.sharepoint\.com/(?:sites|teams)/[^/?#]+)", href, re.I)
        if not m:
            continue
        key = m.group(1)
        label = (a.get("text") or "").splitlines()[0].strip() if a.get("text") else ""
        out.setdefault(key, {"url": key, "name": label or key.rsplit("/", 1)[-1]})
    return list(out.values())[:50]


def _default_library_url(site_url: str) -> str:
    return f"{site_url}/Shared%20Documents/Forms/AllItems.aspx"


async def _row_name(row) -> str:
    for sel in (
        "span[data-id='heroField']",
        "[data-automationid='FieldRenderer-name']",
        "a[data-automationid='FieldRender-name']",
        "span[data-automationid='name']",
        "[data-automationid='field-LinkFilename'] span[title]",
        "[data-automationid='field-LinkFilename'] span",
    ):
        try:
            el = row.locator(sel).first
            if await el.count():
                t = (await el.get_attribute("title")) or (await el.inner_text(timeout=500))
                t = (t or "").strip()
                if t:
                    return t
        except Exception:
            continue
    return ""


async def _row_is_folder(row, name: str, aria: str) -> bool:
    if "folder" in aria.lower():
        return True
    try:
        img = row.locator(ICON_IMG).first
        if await img.count():
            label = (await img.get_attribute("aria-label") or "").lower()
            if any(m in label for m in FOLDER_ICON_MARKERS):
                return True
            if label.startswith("."):
                return False
    except Exception:
        pass
    return _EXT_RE.search(name) is None


async def _list_items(page) -> list[dict]:
    best: list[dict] = []
    for sel in ROW:
        if not await page.locator(sel).count():
            continue
        await scroll_until_stable(page, sel, max_loops=15, idle_ms=700)
        rows = page.locator(sel)
        out: list[dict] = []
        n = await rows.count()
        for i in range(n):
            row = rows.nth(i)
            try:
                if await row.locator(NAME_CELL_DATA).count() == 0:
                    continue
                name = await _row_name(row)
                aria = (await row.get_attribute("aria-label")) or ""
            except Exception:
                continue
            if not name:
                continue
            is_folder = await _row_is_folder(row, name, aria)
            out.append({"name": name, "is_folder": is_folder, "_locator": row})
        if len(out) > len(best):
            best = out
        if best:
            break
    return best


async def _download_row(page, row, account_id: str) -> dict | None:
    try:
        await page.keyboard.press("Escape")
        await page.wait_for_timeout(200)
    except Exception:
        pass

    dl = None
    # Path 1: per-row More Actions (⋯) → Download.
    try:
        await row.hover(timeout=3000)
        await page.wait_for_timeout(250)
        more = row.locator(MORE_ACTIONS).first
        if await more.count():
            await more.click(timeout=3000)
            await page.wait_for_timeout(400)
            dl = await _click_download(page)
            if dl is None:
                await page.keyboard.press("Escape")
    except Exception:
        pass

    # Path 2: select row checkbox / row click → toolbar Download.
    if dl is None:
        try:
            cb = row.locator(SELECTION_CHECKBOX).first
            if await cb.count():
                await cb.click(timeout=3000, force=True)
            else:
                await row.click(timeout=3000)
            await page.wait_for_timeout(600)
            dl = await _click_download(page)
        except Exception:
            pass

    if dl is None:
        return None
    if dl.suggested_filename.lower().endswith(".zip"):
        return None
    target = paths().downloads(account_id) / dl.suggested_filename
    await dl.save_as(str(target))
    raw = Path(target).read_bytes()
    return {
        "filename": dl.suggested_filename,
        "byte_size": len(raw),
        "data_b64": base64.b64encode(raw).decode("ascii"),
    }


async def _click_download(page):
    for sel in COMMAND_DOWNLOAD:
        btn = page.locator(sel).first
        try:
            if await btn.count() == 0 or not await btn.is_visible():
                continue
            async with page.expect_download(timeout=30_000) as dl_info:
                await btn.click(timeout=3000)
            return await dl_info.value
        except Exception:
            continue
    return None
