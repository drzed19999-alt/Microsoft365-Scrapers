"""Teams 1:1 and group chats via DOM (personal teams.live.com/v2).

Waits for the (heavy) PWA to boot, reads the chat list from its tree, opens each
chat and pulls messages from the virtualized message pane. Selectors are pinned
to the live DOM: the chat list is a role=tree whose leaf treeitems carry stable
child ids (title-/time-/message-preview-chat-list-item_<threadId>); each open
chat's messages are div[data-tid='chat-pane-item'].
"""
from __future__ import annotations

import contextlib
import hashlib
import logging

from m365_lake import log_ui as ui
from m365_lake.browser import BrowserSession, CookiesExpired, goto_or_fail
from m365_lake.config import surface_url

from .base import ScrapeContext, ScrapeReport

log = logging.getLogger("m365_lake.scrapers.teams_chat")

SOURCE = "teams_chat"

# Harvest every chat row (leaf treeitem) with its stable thread id. Folder
# headers (Favorites, RECENT_CHATS) are treeitems too but have no title-* child.
_CHATS_JS = """() => Array.from(document.querySelectorAll("div[role='treeitem']"))
  .map(e => {
    const title = e.querySelector("[id^='title-chat-list-item_']");
    if (!title) return null;
    const time = e.querySelector("[id^='time-chat-list-item_']");
    const prev = e.querySelector("[id^='message-preview-chat-list-item_']");
    return {
      threadId: title.id.replace('title-chat-list-item_', ''),
      name: (title.innerText || '').trim(),
      time: time ? (time.innerText || '').trim() : '',
      preview: prev ? (prev.innerText || '').trim() : '',
    };
  })
  .filter(Boolean)"""

# Harvest every rendered message bubble in the open chat pane.
_MSGS_JS = """() => Array.from(
    document.querySelectorAll("div[data-tid='chat-pane-item']")
  ).map(e => {
    const author = e.querySelector("[data-tid='message-author-name']");
    const body = e.querySelector("[data-tid='chat-pane-message']");
    let ts = '';
    for (const el of e.querySelectorAll('[title]')) {
      const t = el.getAttribute('title') || '';
      if (/\\d{4}|\\d{1,2}:\\d{2}/.test(t)) { ts = t; break; }
    }
    return {
      author: author ? (author.innerText || '').trim() : '',
      body: body ? (body.innerText || '').trim() : '',
      ts,
    };
  })"""

# Signals the app finished booting past its pre-core loading splash.
READY_SELECTORS = [
    "div[data-tid='chat-list']",
    "[data-tid='app-layout-area--main']",
    "div[role='tablist']",
    "button[data-tid='app-bar-chat']",
]


async def _wait_until_ready(page, *, timeout_ms: int) -> bool:
    """Poll until Teams renders real UI (not the pre-core-title-bar splash)."""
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

    url = surface_url(ctx.account_id, "teams")
    if not url:
        ui.err(SOURCE, "no teams url for this account type")
        report.errors.append("teams chat not available for this account type")
        return report

    # The Teams PWA is unreliable headless (it often never leaves the loading
    # splash). When the shared session is headless, give Teams its OWN visible
    # window — so a plain `scrape` (no --show) still captures Teams without
    # forcing every other source to pop a window.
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
        # teams.live.com is a heavy PWA that often never reaches
        # 'domcontentloaded' in time; commit as soon as navigation starts and
        # let _wait_until_ready poll for the app UI instead.
        await goto_or_fail(page, url, wait_until="commit", timeout=90_000)
    except CookiesExpired as e:
        ui.err(SOURCE, "cookies expired — re-run `m365-lake login`")
        report.errors.append(f"cookies_expired: {e}")
        with contextlib.suppress(Exception):
            await page.close()
        return report
    except Exception as e:
        # A navigation timeout/failure must not crash the whole scrape with a
        # traceback — Teams is best-effort (needs a connected, unlocked desktop).
        ui.warn(SOURCE, "Teams didn't load in time — it's a heavy PWA and needs a "
                        "connected, unlocked desktop. Skipping (retry while connected, "
                        "or it may simply be empty).")
        report.errors.append(f"teams_nav_failed: {str(e).splitlines()[0]}")
        with contextlib.suppress(Exception):
            await page.close()
        return report

    ui.info(SOURCE, "waiting for Teams PWA to finish booting (can take 30s+)…")
    if not await _wait_until_ready(page, timeout_ms=60_000):
        ui.warn(SOURCE, "Teams never left its loading splash (headless). "
                        "Personal Teams is a heavy PWA — retry with --show, or it "
                        "may be empty.")
        report.errors.append("teams_not_ready: app stayed on loading splash; try --show")
        await page.close()
        return report

    # Open the Chat rail so the chat list renders.
    for sel in ("button[data-tid='app-bar-chat']", "button[aria-label*='Chat']",
                "[role='tab'][aria-label*='Chat']"):
        try:
            tab = page.locator(sel).first
            if await tab.count() and await tab.is_visible():
                await tab.click(timeout=3000)
                await page.wait_for_timeout(2500)
                break
        except Exception:
            continue

    # Gather chats from the tree (stable thread ids via the title-* child id).
    try:
        raw_chats = await page.evaluate(_CHATS_JS)
    except Exception as e:
        raw_chats = []
        report.errors.append(f"read chat list: {e}")

    # A favorited chat shows up under both "Favorites" and "Chats" — same thread
    # id — so dedupe, keeping the first (named) occurrence.
    chat_items: list[dict] = []
    seen_threads: set[str] = set()
    for c in raw_chats:
        tid = c.get("threadId")
        if not tid or tid in seen_threads:
            continue
        seen_threads.add(tid)
        chat_items.append(c)

    ui.ok(SOURCE, f"discovered {len(chat_items)} chats")

    for c in chat_items:
        await ctx.ingest.post_folder({
            "account_id": ctx.account_id,
            "display_name": ctx.display_name,
            "source": SOURCE,
            "folder_id": c["threadId"],
            "name": c["name"] or c["threadId"],
            "full_path": c["name"] or c["threadId"],
        })

    for c in chat_items:
        if budget is not None and budget <= 0:
            break
        name = c["name"] or c["threadId"]
        ui.step(SOURCE, f"opening chat: {name}")
        # Open by clicking the title element (its id handles the ':' in threadId).
        opened = False
        for sel in (f"[id='title-chat-list-item_{c['threadId']}']",
                    f"[id='chat-list-item_{c['threadId']}']"):
            try:
                loc = page.locator(sel).first
                if await loc.count():
                    await loc.click(timeout=3000)
                    opened = True
                    break
            except Exception:
                continue
        if not opened:
            ui.warn(SOURCE, "  ↳ couldn't open chat")
            continue
        await page.wait_for_timeout(2500)

        # Virtualized pane: scroll up and harvest repeatedly to load history.
        collected: dict[str, dict] = {}
        stable = 0
        for _ in range(40):
            try:
                batch = await page.evaluate(_MSGS_JS)
            except Exception:
                batch = []
            new = 0
            for m in batch:
                if not (m.get("body") or m.get("author")):
                    continue
                key = _digest(f"{m.get('ts','')}::{m.get('author','')}::{m.get('body','')[:160]}")
                if key not in collected:
                    collected[key] = m
                    new += 1
            stable = stable + 1 if new == 0 else 0
            if stable >= 3:
                break
            try:
                await page.mouse.wheel(0, -1800)
            except Exception:
                pass
            await page.wait_for_timeout(500)

        ui.info(SOURCE, f"  ↳ {len(collected)} messages")
        for key, m in collected.items():
            if budget is not None and budget <= 0:
                break
            body_text = m.get("body") or ""
            sender = m.get("author") or None
            ts = m.get("ts") or None
            mid = _digest(c["threadId"] + "::" + key)
            if mid in seen:
                report.items_skipped += 1
                continue
            await ctx.ingest.post_item({
                "account_id": ctx.account_id,
                "display_name": ctx.display_name,
                "source": SOURCE,
                "item_id": mid,
                "folder_id": c["threadId"],
                "item_type": "chat_message",
                "subject": name,
                "sender_name": sender,
                "sender_address": None,
                "recipients": [],
                "received_at": ts,
                "body_text": body_text,
                "raw_meta": {"chat_name": name, "thread_id": c["threadId"]},
                "attachments": [],
            })
            report.items_new += 1
            seen.add(mid)
            if budget is not None:
                budget -= 1

    await page.close()
    return report


def _digest(s: str) -> str:
    return hashlib.sha1(s.encode("utf-8", errors="replace")).hexdigest()[:20]
