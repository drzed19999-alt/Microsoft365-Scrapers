"""OneNote DOM scraper (consumer OneNote web).

www.onenote.com/notebooks redirects to onenote.cloud.microsoft/notebooks and
rides the signed-in live.com session (no extra login). It lists the account's
notebooks; opening one shows sections → pages → page content.

STATUS: the surface, sign-in and empty-state are VERIFIED, but the owner's
account had ZERO notebooks when this was written, so the notebook-list
selectors below are BEST-EFFORT (not pinned against real data) and page/section
content extraction is deliberately NOT attempted yet. When real notebooks
exist, re-probe the rendered DOM and pin notebook → section → page → content
per the project's DOM-pinning rule before trusting deep extraction. Until then
this captures the notebook INVENTORY only (title + link), like the lists
scraper did for empty lists, and reports an empty account cleanly (errors=0).
"""
from __future__ import annotations

import hashlib
import logging

from m365_lake import log_ui as ui
from m365_lake.browser import CookiesExpired, goto_or_fail
from m365_lake.config import surface_url

from .base import ScrapeContext, ScrapeReport

log = logging.getLogger("m365_lake.scrapers.onenote")

SOURCE = "onenote"

# App-chrome strings that are never a notebook name (EN + FR + common locales).
_CHROME = {
    "onenote", "buy microsoft 365", "onenote notebooks", "recent",
    "your notebooks", "m365 files", "new", "no recent notebooks found.",
    "no recent notebooks found", "sign in", "settings", "help",
    "acheter microsoft 365", "blocs-notes onenote", "récents", "récent",
    "vos blocs-notes", "fichiers m365", "nouveau", "aucun bloc-notes récent trouvé.",
    "aucun bloc-notes récent trouvé", "aucun bloc-notes récent", "se connecter",
    "paramètres", "aide", "mes blocs-notes",
}

# Best-effort notebook-entry selectors, tried in order. The account was empty
# at build time, so these are UNVERIFIED — treat a non-empty, non-chrome hit as
# a notebook and re-pin against real data before relying on this.
_NOTEBOOKS_JS = r"""
() => {
  const strip = s => (s||'').replace(/[-]/g,'').replace(/\s+/g,' ').trim();
  const CHROME = new Set(%CHROME%);
  const sels = [
    "a[href*='onenote' i][href*='notebook' i]",
    "a[href*='/notebooks/' i]",
    "[role='treeitem']",
    "[role='listitem'] a",
    "[data-automationid*='notebook' i]",
    "[class*='notebook' i] a, a[class*='notebook' i]",
  ];
  for (const sel of sels) {
    const rows = [];
    for (const el of document.querySelectorAll(sel)) {
      const name = strip(el.getAttribute('aria-label') || el.innerText || el.textContent);
      if (!name || CHROME.has(name.toLowerCase())) continue;
      const href = el.getAttribute('href') || el.closest('a')?.getAttribute('href') || null;
      rows.push({ name, href, rid: el.id || el.getAttribute('data-automationid') || null });
    }
    if (rows.length) return { sel, rows };
  }
  return { sel: null, rows: [] };
}
""".replace("%CHROME%", "[" + ",".join(f'"{c}"' for c in sorted(_CHROME)) + "]")


async def _dismiss_overlays(page) -> None:
    """The notebooks home shows a first-run teaching popover that steals clicks."""
    for sel in (
        "[role='dialog'] button[aria-label*='close' i]",
        "[role='dialog'] button[aria-label*='Got it' i]",
        "button[aria-label*='Dismiss' i]",
        ".fui-TeachingPopoverSurface button",
    ):
        try:
            loc = page.locator(sel).first
            if await loc.count():
                await loc.click(timeout=1500)
                await page.wait_for_timeout(300)
        except Exception:
            pass
    try:
        await page.keyboard.press("Escape")
    except Exception:
        pass


async def scrape(ctx: ScrapeContext) -> ScrapeReport:
    report = ScrapeReport(source=SOURCE)
    seen = await ctx.ingest.seen_ids(ctx.account_id, SOURCE) if not ctx.full else set()
    budget = ctx.max_items

    url = surface_url(ctx.account_id, "onenote")
    if not url:
        ui.err(SOURCE, "no onenote url for this account type")
        report.errors.append("onenote not available for this account type")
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

    ui.info(SOURCE, "waiting for the notebooks home to render…")
    await page.wait_for_timeout(9000)
    await _dismiss_overlays(page)
    await page.wait_for_timeout(1000)

    await ctx.ingest.post_folder({
        "account_id": ctx.account_id,
        "display_name": ctx.display_name,
        "source": SOURCE,
        "folder_id": "default",
        "name": "OneNote",
        "full_path": "OneNote",
    })

    found = await page.evaluate(_NOTEBOOKS_JS)
    rows = found.get("rows") or []

    if not rows:
        try:
            body = (await page.inner_text("body", timeout=3000)).lower()
        except Exception:
            body = ""
        if any(
            marker in body
            for marker in (
                "no recent notebooks", "notebooks",
                "aucun bloc-notes", "bloc-notes", "blocs-notes", "carnets",
                "blocs de notas", "notizbücher",
            )
        ):
            ui.ok(SOURCE, "no notebooks in this account")
        else:
            ui.warn(SOURCE, "no notebooks found; DOM selectors may need updating")
            report.errors.append("no notebooks found; DOM selectors may need updating")
        await page.close()
        return report

    ui.ok(SOURCE, f"found {len(rows)} notebook(s) via {found.get('sel')}")

    # Inventory only — store each notebook as an item. Page/section content is a
    # documented TODO (see module docstring): pin it against a real notebook.
    by_id: dict[str, dict] = {}
    for r in rows:
        key = r.get("href") or r.get("rid") or r.get("name")
        by_id.setdefault(key, r)

    for r in by_id.values():
        if budget is not None and budget <= 0:
            break
        key = r.get("href") or r.get("name")
        nid = hashlib.sha1(key.encode("utf-8", errors="replace")).hexdigest()[:20]
        if nid in seen:
            report.items_skipped += 1
            continue
        await ctx.ingest.post_item({
            "account_id": ctx.account_id,
            "display_name": ctx.display_name,
            "source": SOURCE,
            "item_id": nid,
            "folder_id": "default",
            "item_type": "notebook",
            "subject": r["name"],
            "sender_name": None,
            "sender_address": None,
            "recipients": [],
            "received_at": None,
            "body_text": r["name"],
            "raw_meta": {"href": r.get("href")},
            "attachments": [],
        })
        report.items_new += 1
        seen.add(nid)
        if budget is not None:
            budget -= 1

    await page.close()
    return report
