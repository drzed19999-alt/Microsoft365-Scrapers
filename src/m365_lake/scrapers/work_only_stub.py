"""Stub scrapers for work-only surfaces not yet pinned (Forms, Bookings, Planner).

These require a work/school (Entra) account — on a personal MSA they're filtered
out by WORK_ONLY_SOURCES before ever running. For a work account they'd run, but
their DOM hasn't been pinned against a real tenant yet, so the stub navigates,
saves a DOM dump for pinning, and reports clearly rather than guessing selectors.
"""
from __future__ import annotations

import logging

from m365_lake import log_ui as ui
from m365_lake.browser import CookiesExpired, goto_or_fail
from m365_lake.config import paths, surface_url

from .base import ScrapeContext, ScrapeReport

log = logging.getLogger("m365_lake.scrapers.work_only_stub")


def make_scraper(source: str, surface: str):
    """Build an async scrape(ctx) for a not-yet-pinned work-only surface."""

    async def scrape(ctx: ScrapeContext) -> ScrapeReport:
        report = ScrapeReport(source=source)
        url = surface_url(ctx.account_id, surface)
        if not url:
            ui.warn(source, "not available for this account type")
            report.errors.append(f"{source} not available for this account type")
            return report

        ui.step(source, f"navigating to {url}")
        page = await ctx.browser.new_page()
        try:
            await goto_or_fail(page, url)
        except CookiesExpired as e:
            ui.err(source, "cookies expired — re-run `m365-lake login`")
            report.errors.append(f"cookies_expired: {e}")
            await page.close()
            return report

        await page.wait_for_timeout(6000)
        dump = paths().logs / f"{ctx.account_id}-{source}-debug.html"
        try:
            dump.write_text(await page.content(), encoding="utf-8", errors="replace")
        except Exception:
            pass
        msg = (f"{source} is wired but not yet pinned — DOM saved to {dump.name}. "
               f"Pin selectors against a work tenant to enable it.")
        ui.warn(source, msg)
        report.errors.append(f"{source}_not_pinned: {msg}")
        await page.close()
        return report

    return scrape
