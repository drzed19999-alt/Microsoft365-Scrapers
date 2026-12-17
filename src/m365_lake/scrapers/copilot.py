"""Microsoft Copilot conversation-history scraper (consumer copilot.microsoft.com
for personal, m365.cloud.microsoft/chat for work).

The saved session pinned here landed on Copilot's "Sign in" page, so this
scraper detects the signed-out state and reports a clear re-login message rather
than emitting nothing. When signed in, it reads the conversation list and the
messages of each thread with best-effort selectors and saves a DOM dump so the
exact structure can be pinned.

Copilot is in the login tour, so `m365-lake login` opens it; sign in there,
then scrape again (and pin from the dump if needed).
"""
from __future__ import annotations

import hashlib
import logging
import re

from m365_lake import log_ui as ui
from m365_lake.browser import CookiesExpired, complete_sso_tile, goto_or_fail
from m365_lake.config import paths, surface_url

from .base import ScrapeContext, ScrapeReport

log = logging.getLogger("m365_lake.scrapers.copilot")

SOURCE = "copilot"

# Pinned against a signed-in copilot.com / m365.cloud.microsoft/chat dump:
# the left-rail "Recent" / "Chats" list uses /chat/conversation/<uuid> or
# query-param conversation links on BizChat.
CONVO_LINK = (
    "a[href*='/chat/conversation/'], "
    "a[href*='/conversations/'], "
    "a[href*='conversationId=' i], "
    "a[href*='chatId=' i]"
)
_CONVO_ID_RE = re.compile(
    r"(?:/chat/conversation/|/conversations/|[?&](?:conversationId|chatId)=)([0-9a-zA-Z_-]+)",
    re.I,
)

# Pinned against a signed-in thread dump. Each turn is one
# [data-testid='m365-chat-llm-web-ui-chat-message'] with a data-message-index;
# inside it the user text is .fai-UserMessage__message and Copilot's reply is
# [data-testid='copilot-message-reply-div']. The scrollable ancestor is
# #llm-web-ui-messageList-scrollable-container (scroll up to load older turns).
MSG_SCROLLER = "#llm-web-ui-messageList-scrollable-container"
# One turn element wraps BOTH the user message and Copilot's reply, so emit each
# part separately (sub=0 user, sub=1 reply) keyed by the turn's message-index.
_MSGS_JS = r"""
() => {
  const clean = s => (s || '')
    .replace(/^\s*You said:\s*/i, '')
    .replace(/^\s*Copilot said:\s*/i, '').trim();
  const out = [];
  const turns = [...document.querySelectorAll(
    "div[data-testid='m365-chat-llm-web-ui-chat-message']")];
  for (const t of turns) {
    const raw = t.getAttribute('data-message-index');
    const idx = raw == null ? null : Number(raw);
    const u = t.querySelector("[class*='fai-UserMessage__message']");
    const ut = clean(u ? u.innerText : '');
    if (ut) out.push({idx, sub: 0, role: 'user', text: ut});
    // Prefer the reply body; fall back to the whole Copilot message div when the
    // reply div only holds the "Copilot said:" heading (short/clarifying turns).
    const reply = t.querySelector("[data-testid='copilot-message-reply-div']");
    const whole = t.querySelector("[data-testid='copilot-message-div']");
    let bt = clean(reply ? reply.innerText : '');
    if (!bt) bt = clean(whole ? whole.innerText : '');
    if (bt) out.push({idx, sub: 1, role: 'copilot', text: bt});
    if (!ut && !bt) {
      const tx = clean(t.innerText);
      if (tx) out.push({idx, sub: 0, role: 'unknown', text: tx});
    }
  }
  return out;
}
"""
_SCROLL_UP_JS = """
(sel) => { const el = document.querySelector(sel); if (el) el.scrollTop = 0; }
"""


async def _harvest_messages(page) -> list[dict]:
    """Return the thread's turns in order: [{idx, role, text}]. Scrolls the
    message pane to the top a few times so older (virtualized) turns load."""
    by_key: dict = {}

    def absorb(rows):
        for m in rows:
            idx = m["idx"] if isinstance(m["idx"], int) else len(by_key)
            key = f"{idx}-{m['sub']}"
            by_key.setdefault(key, {**m, "idx": idx})

    stable = 0
    for _ in range(16):
        before = len(by_key)
        absorb(await page.evaluate(_MSGS_JS))
        try:
            await page.evaluate(_SCROLL_UP_JS, MSG_SCROLLER)
        except Exception:
            pass
        await page.wait_for_timeout(700)
        absorb(await page.evaluate(_MSGS_JS))
        # Only call it stable once we actually have content; keep polling while
        # the thread is still rendering (empty is never "done").
        stable = stable + 1 if (by_key and len(by_key) == before) else 0
        if stable >= 2:
            break

    return sorted(by_key.values(), key=lambda m: (m["idx"], m["sub"]))


def _is_signed_out(url: str, title: str, body: str) -> bool:
    t = (title or "").lower()
    u = (url or "").lower()
    b = (body or "").lower()
    if "login.live.com" in u or "login.microsoftonline.com" in u:
        return True
    if ("sign in" in t or "se connecter" in t) and "copilot" in t:
        return True
    if ("sign in" in b or "se connecter" in b) and not any(
        k in b for k in ("chat", "ask me anything", "posez-moi", "message copilot", "demander à copilot")
    ):
        return True
    return False


async def _try_auto_signin(page) -> bool:
    """Click Copilot's Sign in / Se connecter button once to reuse existing MSA/Entra SSO cookies."""
    for sel in (
        "button[data-testid*='sign-in' i]",
        "button:has-text('Sign in')",
        "button:has-text('Se connecter')",
        "a:has-text('Sign in')",
        "a:has-text('Se connecter')",
    ):
        try:
            btn = page.locator(sel).first
            if await btn.count() and await btn.is_visible():
                ui.info(SOURCE, "attempting automatic SSO sign-in on Copilot…")
                await btn.click(timeout=3000)
                await page.wait_for_timeout(3000)
                await complete_sso_tile(page, timeout_ms=12_000)
                await page.wait_for_timeout(4000)
                return True
        except Exception:
            continue
    return False


async def scrape(ctx: ScrapeContext) -> ScrapeReport:
    report = ScrapeReport(source=SOURCE)
    seen = await ctx.ingest.seen_ids(ctx.account_id, SOURCE) if not ctx.full else set()
    budget = ctx.max_items

    url = surface_url(ctx.account_id, "copilot")
    if not url:
        ui.err(SOURCE, "no Copilot url for this account type")
        report.errors.append("copilot not available for this account type")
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

    ui.info(SOURCE, "waiting for Copilot to render…")
    await page.wait_for_timeout(8000)

    title = await page.title()
    try:
        body = (await page.inner_text("body", timeout=4000))
    except Exception:
        body = ""

    if _is_signed_out(page.url, title, body):
        if await _try_auto_signin(page):
            title = await page.title()
            try:
                body = await page.inner_text("body", timeout=4000)
            except Exception:
                body = ""

    if _is_signed_out(page.url, title, body):
        dump = paths().logs / f"{ctx.account_id}-copilot-debug.html"
        try:
            dump.write_text(await page.content(), encoding="utf-8", errors="replace")
        except Exception:
            pass
        msg = ("Copilot isn't signed in on this session (landed on its sign-in "
               "page). Re-run `m365-lake login` — the tour now opens Copilot; "
               "sign in there, then scrape again.")
        ui.warn(SOURCE, msg)
        report.errors.append("copilot_not_authenticated: " + msg)
        await page.close()
        return report

    await ctx.ingest.post_folder({
        "account_id": ctx.account_id,
        "display_name": ctx.display_name,
        "source": SOURCE,
        "folder_id": "history",
        "name": "Copilot history",
        "full_path": "Copilot history",
    })

    dump = paths().logs / f"{ctx.account_id}-copilot-debug.html"
    try:
        dump.write_text(await page.content(), encoding="utf-8", errors="replace")
    except Exception:
        pass

    convos = page.locator(CONVO_LINK)
    n = await convos.count()
    if n == 0:
        ui.warn(SOURCE, "signed in but no conversations in the Recent list (history may be empty)")
        await page.close()
        return report

    # Collect id/title/url first (the list doesn't recycle, but opening threads
    # would re-render it, so snapshot before any navigation).
    convs: list[dict] = []
    for i in range(n):
        link = convos.nth(i)
        try:
            href = await link.get_attribute("href") or ""
            title = (await link.inner_text(timeout=600)).strip()
        except Exception:
            continue
        m = _CONVO_ID_RE.search(href)
        cid = m.group(1) if m else hashlib.sha1((title or href).encode("utf-8", "replace")).hexdigest()[:20]
        if not title:
            continue
        convs.append({"id": cid, "title": title.split("\n", 1)[0], "href": href})

    # Dedupe by conversation id (the same thread can appear in more than one rail).
    uniq: dict[str, dict] = {}
    for c in convs:
        uniq.setdefault(c["id"], c)
    ui.ok(SOURCE, f"found {len(uniq)} conversations")

    # Thread URLs are same-origin SPA routes on the host we landed on.
    origin = re.match(r"https?://[^/]+", page.url)
    base = origin.group(0) if origin else "https://copilot.com"

    for cid, c in uniq.items():
        if budget is not None and budget <= 0:
            break
        if cid in seen:
            report.items_skipped += 1
            continue
        url_full = c["href"]
        if url_full.startswith("/"):
            url_full = base + url_full

        # Open the thread and pull its full transcript.
        messages: list[dict] = []
        try:
            await page.goto(url_full, wait_until="domcontentloaded", timeout=45_000)
            try:
                # Wait for a real message bubble, not just the turn container
                # (the container renders before its text does).
                await page.wait_for_selector(
                    "[data-testid='copilot-message-reply-div'], "
                    "[data-testid='copilot-message-div'], "
                    "[class*='fai-UserMessage__message']",
                    timeout=15_000)
            except Exception:
                pass
            await page.wait_for_timeout(1200)
            messages = await _harvest_messages(page)
        except Exception as e:
            ui.warn(SOURCE, f"couldn't open thread {c['title'][:40]!r}: {e}")
            report.errors.append(f"thread_open_failed:{cid}: {e}")

        if messages:
            transcript = "\n\n".join(
                f"{'You' if m['role'] == 'user' else 'Copilot'}: {m['text']}"
                for m in messages)
            ui.info(SOURCE, f"· {c['title'][:40]!r}: {len(messages)} messages")
        else:
            transcript = c["title"]

        await ctx.ingest.post_item({
            "account_id": ctx.account_id,
            "display_name": ctx.display_name,
            "source": SOURCE,
            "item_id": cid,
            "folder_id": "history",
            "item_type": "copilot_conversation",
            "subject": c["title"],
            "sender_name": None,
            "sender_address": None,
            "recipients": [],
            "received_at": None,
            "body_text": transcript,
            "raw_meta": {
                "conversation_id": cid,
                "url": url_full,
                "message_count": len(messages),
                "messages": messages,
            },
            "attachments": [],
        })
        report.items_new += 1
        seen.add(cid)
        if budget is not None:
            budget -= 1

    await page.close()
    return report
