"""Salesforce scraper — FIRST PASS: reach the org, diagnose the session, dump DOM.

Salesforce is not a Microsoft 365 surface; it's a separate product reached
through SSO from the M365 app launcher. Its session rides in the same
storage_state the Edge bridge imports (see config.salesforce_* and the
extension's DOMAINS), so no separate login is needed — but the user must have
opened Salesforce once in the bridged browser so the sid cookie exists.

This pass does NOT pin record selectors. Salesforce Lightning is a deeply
virtualized SPA and guessing selectors is exactly how you get a scraper that
reports success and stores nothing (see memory: feedback-dom-scraping). So it
navigates to the Lightning home and a few standard-object list views, saves
each rendered DOM to logs/, and reports clearly. Pin from those dumps next.
"""
from __future__ import annotations

import contextlib
import logging

from m365_lake import log_ui as ui
from m365_lake.config import paths, salesforce_cookie_domains, salesforce_landings

from .base import ScrapeContext, ScrapeReport

log = logging.getLogger("m365_lake.scrapers.salesforce")

SOURCE = "salesforce"

# Standard objects worth dumping a list view for. Lightning addresses each at
# /lightning/o/<Object>/list; __Recent is the one list view every org has.
_LIST_OBJECTS = ("Account", "Contact", "Lead", "Opportunity", "Case", "Task")

# Substrings that mean we landed on a sign-in / identity challenge, not the org.
_LOGIN_MARKERS = (
    "login.salesforce.com",
    "login.microsoftonline.com",
    "login.microsoft.com",
    "/login",
    "/secur/login",
    "identity/login",
)


def _looks_like_login(url: str) -> bool:
    low = url.lower()
    return any(m in low for m in _LOGIN_MARKERS)


async def _dump(page, account_id: str, label: str) -> str:
    """Save the current rendered DOM to logs/<account>-salesforce-<label>.html."""
    out = paths().logs / f"{account_id}-{SOURCE}-{label}.html"
    try:
        out.parent.mkdir(parents=True, exist_ok=True)
        out.write_text(await page.content(), encoding="utf-8", errors="replace")
        ui.info(SOURCE, f"  · DOM saved: {out.name}")
    except Exception as e:  # dumping is best-effort; never fail the run over it
        log.debug("could not dump %s: %s", label, e)
    return out.name


async def scrape(ctx: ScrapeContext) -> ScrapeReport:
    report = ScrapeReport(source=SOURCE)

    landings = salesforce_landings(ctx.account_id)
    if not landings:
        found = salesforce_cookie_domains(ctx.account_id)
        if found:
            msg = (
                "found Salesforce cookies but none name the org "
                f"({', '.join(found)}). Open Salesforce from the M365 app "
                "launcher once, then re-send the session bridge."
            )
        else:
            msg = (
                "no Salesforce session in this account. In the same Edge window "
                "you bridged, open Salesforce from the M365 app launcher (the "
                "'Salesforce SSO' tile), let it finish loading, then click the "
                "extension and Send again so its cookies carry over."
            )
        ui.warn(SOURCE, msg)
        report.errors.append(f"salesforce_no_session: {msg}")
        return report

    ui.info(SOURCE, f"Salesforce session found; org: {landings[0].split('/')[2]}")
    page = await ctx.browser.new_page()
    try:
        # Plain goto with our own detection — goto_or_fail only knows Microsoft
        # sign-in hosts, and we want to capture whatever we land on (a login
        # page included) so it can be diagnosed from the dump. Walk the landing
        # candidates until one lands in the org rather than on a sign-in page.
        reached = False
        for landing in landings:
            ui.step(SOURCE, f"opening {landing}")
            try:
                await page.goto(landing, wait_until="domcontentloaded", timeout=60_000)
            except Exception as e:
                ui.warn(SOURCE, f"  ↳ navigation error: {e}")
                continue
            await page.wait_for_timeout(6000)  # let the Lightning SPA paint
            if not _looks_like_login(page.url):
                reached = True
                break
            ui.warn(SOURCE, f"  ↳ bounced to sign-in from {landing.split('//')[1].split('/')[0]}")

        if not reached:
            await _dump(page, ctx.account_id, "login")
            msg = (
                f"every landing bounced to sign-in (last: {page.url.split('?')[0]}). "
                "The Salesforce session didn't carry. Open Salesforce via the SSO "
                "tile in the bridged browser, then re-send the bridge."
            )
            ui.warn(SOURCE, msg)
            report.errors.append(f"salesforce_login_redirect: {msg}")
            return report

        ui.ok(SOURCE, f"in the org at {page.url.split('?')[0]}")
        dumped = [await _dump(page, ctx.account_id, "home")]

        # Build list-view URLs from where we ACTUALLY landed (my.salesforce.com
        # often redirects to the lightning host), not the candidate we requested.
        origin = "/".join(page.url.split("/")[:3])
        for obj in _LIST_OBJECTS:
            url = f"{origin}/lightning/o/{obj}/list?filterName=__Recent"
            ui.step(SOURCE, f"opening {obj} list view")
            try:
                await page.goto(url, wait_until="domcontentloaded", timeout=45_000)
                await page.wait_for_timeout(5000)
            except Exception as e:
                ui.warn(SOURCE, f"  ↳ {obj}: {e}")
                continue
            if _looks_like_login(page.url):
                ui.warn(SOURCE, f"  ↳ {obj}: bounced to sign-in; stopping")
                break
            dumped.append(await _dump(page, ctx.account_id, f"list-{obj.lower()}"))

        msg = (
            "Salesforce is wired and the session reaches the org, but record "
            f"selectors are not pinned yet. Dumped {len(dumped)} view(s) to "
            f"{paths().logs}. Pin against these before enabling extraction."
        )
        ui.warn(SOURCE, msg)
        report.errors.append(f"salesforce_not_pinned: {msg}")
        return report
    finally:
        with contextlib.suppress(Exception):
            await page.close()
