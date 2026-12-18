"""Teams channel messages via DOM.

Enumerates teams in the left rail, walks each team's channels, and pulls each
channel's visible messages. Microsoft heavily virtualizes this surface, so the
scraper scrolls to coax more history into the DOM.
"""
from __future__ import annotations

import contextlib
import hashlib
import logging

from m365_lake import log_ui as ui
from m365_lake.browser import BrowserSession, CookiesExpired, goto_or_fail
from m365_lake.config import account_type, surface_url

from .base import ScrapeContext, ScrapeReport
from .html_text import html_to_text

log = logging.getLogger("m365_lake.scrapers.teams_channels")

SOURCE = "teams_channels"


TEAMS_TAB = "Teams"

TEAM_ROW = [
    "div[data-tid='team-item']",
    "[id^='team-list-item_']",
    "[data-tid*='team-list-item']",
    "div[role='treeitem'][data-tid*='team']",
]
CHANNEL_ROW = [
    "[id^='title-channel-list-item_']",
    "[id^='channel-list-item_']",
    "div[data-tid='channel-item']",
    "[data-tid*='channel-list-item']",
    "a[data-tid*='channel']",
]
MESSAGE_BUBBLE = [
    "div[data-tid='channel-pane-message']",
    "div[data-tid='messageBodyContent']",
    "div[data-tid='chat-pane-message']",
    "div[data-tid='chat-pane-item']",
    "div[role='group'][aria-label]",
]
MESSAGE_SENDER = [
    "[data-tid='message-author-name']",
    "span[role='button'][data-tid*='author']",
]
MESSAGE_TIMESTAMP = ["time", "[data-tid='message-timestamp']"]

READY_SELECTORS = [
    "button[data-tid='app-bar-teams']",
    "button[data-tid='app-bar-chat']",
    "[data-tid='app-layout-area--main']",
    "div[data-tid='team-and-channels-list']",
    "div[data-tid='chat-list']",
    "div[role='tablist']",
]


async def _wait_until_ready(page, *, timeout_ms: int) -> bool:
    """Poll until the Teams v2 PWA boots past its loading splash."""
    import time as _t
    deadline = _t.monotonic() + timeout_ms / 1000
    last = 0.0
    while _t.monotonic() < deadline:
        for sel in READY_SELECTORS:
            try:
                if await page.locator(sel).count() > 0:
                    await page.wait_for_timeout(2000)
                    return True
            except Exception:
                pass
        now = _t.monotonic()
        if now - last > 6:
            ui.info(SOURCE, f"  · still booting… ({int(deadline - now)}s left)")
            last = now
        await page.wait_for_timeout(1500)
    return False


async def scrape(ctx: ScrapeContext) -> ScrapeReport:
    report = ScrapeReport(source=SOURCE)
    seen = await ctx.ingest.seen_ids(ctx.account_id, SOURCE) if not ctx.full else set()
    budget = ctx.max_items

    if account_type(ctx.account_id) == "personal":
        ui.warn(SOURCE, "teams channels are not available for personal Microsoft accounts")
        report.errors.append("teams channels are not available for personal Microsoft accounts")
        return report
    url = surface_url(ctx.account_id, "teams")
    if not url:
        report.errors.append("teams not available for this account type")
        return report

    # Like teams_chat, the Teams v2 PWA stalls headless; launch a visible window
    # automatically when the shared session is headless.
    own_session: BrowserSession | None = None
    browser = ctx.browser
    if getattr(ctx.browser, "headless", False):
        ui.info(SOURCE, "Teams needs a visible window — opening one (auto --show)…")
        try:
            own_session = BrowserSession(
                ctx.account_id,
                headless=False,
                proxy_override=getattr(ctx.browser, "proxy_override", None),
            )
            await own_session.__aenter__()
            browser = own_session
        except Exception as e:
            ui.warn(SOURCE, f"couldn't open a visible window ({e}); using shared session")
            own_session = None

    try:
        return await _gather(ctx, browser, report, seen, budget, url)
    finally:
        if own_session is not None:
            with contextlib.suppress(Exception):
                await own_session.__aexit__(None, None, None)


async def _gather(ctx, browser, report, seen, budget, url) -> ScrapeReport:
    ui.step(SOURCE, f"navigating to {url}")
    page = await browser.new_page()
    try:
        await goto_or_fail(page, url)
    except CookiesExpired as e:
        ui.err(SOURCE, "cookies expired — re-run `m365-lake login`")
        report.errors.append(f"cookies_expired: {e}")
        await page.close()
        return report

    ui.info(SOURCE, "waiting for Teams PWA to finish booting (can take 30s+)…")
    if not await _wait_until_ready(page, timeout_ms=60_000):
        ui.warn(SOURCE, "Teams never left its loading splash; retry with --show")
        report.errors.append("teams_not_ready: app stayed on loading splash; try --show")
        await page.close()
        return report

    # Switch to the Teams rail so teams & channels render.
    for sel in (
        "button[data-tid='app-bar-teams']",
        "button[aria-label*='Teams' i]",
        "[role='tab'][aria-label*='Teams' i]",
    ):
        try:
            tab = page.locator(sel).first
            if await tab.count() and await tab.is_visible():
                await tab.click(timeout=3000)
                await page.wait_for_timeout(2500)
                break
        except Exception:
            continue
    else:
        with contextlib.suppress(Exception):
            tab = page.get_by_role("tab", name=TEAMS_TAB).first
            if await tab.count():
                await tab.click(timeout=3000)
                await page.wait_for_timeout(2500)

    teams = await _collect_teams(page)
    for t in teams:
        await ctx.ingest.post_folder({
            "account_id": ctx.account_id,
            "display_name": ctx.display_name,
            "source": SOURCE,
            "folder_id": t["id"],
            "name": t["name"],
            "full_path": t["name"],
        })

    for t in teams:
        if budget is not None and budget <= 0:
            break
        try:
            await t["_locator"].click(timeout=3000)
            await page.wait_for_timeout(1500)
        except Exception as e:
            report.errors.append(f"open team {t['name']}: {e}")
            continue

        channels = await _collect_channels(page, parent_team=t["name"])
        for ch in channels:
            if budget is not None and budget <= 0:
                break
            try:
                await ch["_locator"].click(timeout=3000)
                await page.wait_for_timeout(2500)
            except Exception as e:
                report.errors.append(f"open channel {ch['name']}: {e}")
                continue

            for _ in range(4):
                try:
                    await page.mouse.wheel(0, -1500)
                    await page.wait_for_timeout(500)
                except Exception:
                    break

            bubbles = None
            for sel in MESSAGE_BUBBLE:
                if await page.locator(sel).count():
                    bubbles = page.locator(sel)
                    break
            if bubbles is None:
                continue

            n = await bubbles.count()
            for i in range(n):
                if budget is not None and budget <= 0:
                    break
                b = bubbles.nth(i)
                try:
                    sender = await _first_text(b, MESSAGE_SENDER)
                    ts = await _first_text(b, MESSAGE_TIMESTAMP)
                    body_html = await b.inner_html(timeout=1000)
                    body_text = html_to_text(body_html)
                    if not body_text:
                        continue
                except Exception:
                    continue
                mid = _digest(t["name"] + "::" + ch["name"] + "::" + (ts or "") + "::" + body_text[:120])
                if mid in seen:
                    report.items_skipped += 1
                    continue
                await ctx.ingest.post_item({
                    "account_id": ctx.account_id,
                    "display_name": ctx.display_name,
                    "source": SOURCE,
                    "item_id": mid,
                    "folder_id": t["id"],
                    "item_type": "channel_message",
                    "subject": f"{t['name']} / {ch['name']}",
                    "sender_name": sender or None,
                    "sender_address": None,
                    "recipients": [],
                    "received_at": ts or None,
                    "body_text": body_text,
                    "raw_meta": {"team": t["name"], "channel": ch["name"]},
                    "attachments": [],
                })
                report.items_new += 1
                seen.add(mid)
                if budget is not None:
                    budget -= 1

    await page.close()
    return report


async def _collect_teams(page) -> list[dict]:
    out: list[dict] = []
    for sel in TEAM_ROW:
        if await page.locator(sel).count():
            nodes = page.locator(sel)
            n = await nodes.count()
            for i in range(n):
                row = nodes.nth(i)
                try:
                    label = (await row.get_attribute("aria-label")) or (await row.inner_text(timeout=500))
                except Exception:
                    continue
                name = (label or "").strip().split("\n", 1)[0]
                if not name:
                    continue
                out.append({"id": _digest(name), "name": name, "_locator": row})
            if out:
                break
    return out


async def _collect_channels(page, *, parent_team: str) -> list[dict]:
    out: list[dict] = []
    for sel in CHANNEL_ROW:
        if await page.locator(sel).count():
            nodes = page.locator(sel)
            n = await nodes.count()
            for i in range(n):
                row = nodes.nth(i)
                try:
                    label = (await row.get_attribute("aria-label")) or (await row.inner_text(timeout=500))
                except Exception:
                    continue
                name = (label or "").strip().split("\n", 1)[0]
                if not name:
                    continue
                out.append({"name": name, "_locator": row})
            if out:
                break
    return out


async def _first_text(scope, selectors) -> str:
    for sel in selectors:
        try:
            loc = scope.locator(sel)
            if await loc.count():
                t = (await loc.first.inner_text(timeout=500)).strip()
                if t:
                    return t
        except Exception:
            continue
    return ""


def _digest(s: str) -> str:
    return hashlib.sha1(s.encode("utf-8", errors="replace")).hexdigest()[:20]
