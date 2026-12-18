"""Shared Playwright plumbing used by every DOM scraper.

A Browser is launched once per scrape invocation and reused across sources;
every scraper opens its own page inside the same context so cookies carry
across (SharePoint, Outlook, Teams all share the same auth cookies).

Session state is persisted to profiles/<account>/storage_state.json. A failing
sign-in redirect raises CookiesExpired, which the CLI surfaces as a hint to
re-run `m365-lake login <company>`.
"""
from __future__ import annotations

import asyncio
import contextlib
import logging
from pathlib import Path
from types import TracebackType
from typing import Any

from m365_lake.config import (
    BROWSER_LOCALE,
    LOGIN_REDIRECT_HOSTS,
    URLS,
    account_type,
    mask_proxy,
    paths,
    resolve_proxy,
)

log = logging.getLogger("m365_lake.browser")


class PlaywrightMissing(RuntimeError):
    """playwright is not installed or Chromium was never downloaded."""


class CookiesExpired(RuntimeError):
    """Session cookies no longer satisfy Microsoft's auth gates."""


def _playwright():
    try:
        from playwright.async_api import async_playwright
    except ImportError as e:
        raise PlaywrightMissing(
            "Playwright not installed. Run: pip install playwright && playwright install chromium"
        ) from e
    return async_playwright


def is_login_redirect(url: str) -> bool:
    return any(host in url for host in LOGIN_REDIRECT_HOSTS) or "/login" in url


async def goto_or_fail(page, url: str, *, timeout: int = 60_000, wait_until: str = "domcontentloaded") -> None:
    """Navigate; retry transient HTTP/2 resets; complete silent/tile SSO; raise CookiesExpired if stuck on sign-in.

    wait_until defaults to 'domcontentloaded'; heavy PWAs (Teams) can pass
    'commit' so the call returns once navigation starts and readiness is polled
    separately instead of blocking on a load event that may never fire.
    """
    last_err: Exception | None = None
    for attempt in range(2):
        try:
            await page.goto(url, wait_until=wait_until, timeout=timeout)
            last_err = None
            break
        except Exception as e:
            last_err = e
            msg = str(e)
            if attempt == 0 and any(
                code in msg for code in ("ERR_HTTP2_PROTOCOL_ERROR", "ERR_CONNECTION_RESET", "ERR_NETWORK_CHANGED")
            ):
                await page.wait_for_timeout(1200)
                continue
            raise
    if last_err is not None:
        raise last_err

    await page.wait_for_timeout(1500)
    if is_login_redirect(page.url):
        if not await complete_sso_tile(page):
            raise CookiesExpired(
                f"redirected to sign-in while loading {url} (ended at {page.url})"
            )
    if is_login_redirect(page.url):
        raise CookiesExpired(
            f"redirected to sign-in while loading {url} (ended at {page.url})"
        )


class BrowserSession:
    """Context manager: Chromium + a context bound to storage_state.json."""

    def __init__(
        self,
        account_id: str,
        *,
        headless: bool = True,
        disable_http2: bool = False,
        proxy_override: str | None = None,
    ) -> None:
        self.account_id = account_id
        self.account_type = account_type(account_id)
        self.headless = headless
        self.disable_http2 = disable_http2
        self.proxy_override = proxy_override
        self.proxy = resolve_proxy(account_id, override=proxy_override)
        self._pw = None
        self._browser = None
        self._context = None

    async def __aenter__(self) -> "BrowserSession":
        self._pw = await _playwright()().start()
        launch_args = ["--disable-blink-features=AutomationControlled"]
        if self.disable_http2:
            launch_args.append("--disable-http2")
        launch_kwargs: dict[str, Any] = {
            "headless": self.headless,
            "args": launch_args,
        }
        if self.proxy:
            launch_kwargs["proxy"] = self.proxy
        self._browser = await self._pw.chromium.launch(**launch_kwargs)
        ver = getattr(self._browser, "version", "") or "131.0.0.0"
        ua = (
            f"Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
            f"(KHTML, like Gecko) Chrome/{ver} Safari/537.36"
        )
        state = paths().storage_state(self.account_id)
        state.parent.mkdir(parents=True, exist_ok=True)
        downloads = paths().downloads(self.account_id)
        downloads.mkdir(parents=True, exist_ok=True)
        self._context = await self._browser.new_context(
            storage_state=str(state) if state.is_file() else None,
            viewport={"width": 1366, "height": 900},
            user_agent=ua,
            locale=BROWSER_LOCALE,
            accept_downloads=True,
        )
        return self

    async def __aexit__(
        self,
        exc_type: type[BaseException] | None,
        exc: BaseException | None,
        tb: TracebackType | None,
    ) -> None:
        if self._context is not None:
            with contextlib.suppress(Exception):
                await self._context.storage_state(
                    path=str(paths().storage_state(self.account_id))
                )
            await self._context.close()
        if self._browser is not None:
            await self._browser.close()
        if self._pw is not None:
            await self._pw.stop()

    @property
    def context(self):
        assert self._context is not None, "BrowserSession not entered"
        return self._context

    async def new_page(self):
        return await self.context.new_page()


async def interactive_login(account_id: str, *, proxy_override: str | None = None) -> None:
    """Open a window; the user signs in; cookies are saved on window close."""
    state_path = paths().storage_state(account_id)
    state_path.parent.mkdir(parents=True, exist_ok=True)

    atype = account_type(account_id)
    login_url = URLS[atype]["login"]
    proxy = resolve_proxy(account_id, override=proxy_override)

    async_playwright = _playwright()
    async with async_playwright() as pw:
        launch_kwargs: dict[str, Any] = {
            "headless": False,
            # --disable-http2 avoids the ERR_HTTP2_PROTOCOL_ERROR some Microsoft
            # hosts throw against automated Chromium.
            "args": ["--disable-blink-features=AutomationControlled", "--disable-http2"],
        }
        if proxy:
            launch_kwargs["proxy"] = proxy
        browser = await pw.chromium.launch(**launch_kwargs)
        ctx = await browser.new_context(
            storage_state=str(state_path) if state_path.is_file() else None,
            viewport={"width": 1280, "height": 900},
            locale=BROWSER_LOCALE,
            accept_downloads=True,
        )
        if proxy:
            print(f"proxy active: {mask_proxy(proxy)}", flush=True)
        page = await ctx.new_page()
        # A navigation failure here (a flaky MS host, an HTTP/2 hiccup, or a
        # dead/blocking proxy) must NOT tear down the window — the whole point
        # is to leave it open so the user can sign in. Catch, explain, and keep
        # the window alive on a blank page with a usable address bar.
        try:
            await page.goto(login_url, wait_until="domcontentloaded", timeout=60_000)
        except Exception as e:
            first = str(e).splitlines()[0] if str(e) else e.__class__.__name__
            print(f"\n[!] Could not open {login_url}: {first}", flush=True)
            if proxy:
                print(
                    "    A proxy is active — if this keeps happening the proxy may be down or "
                    "blocking Microsoft. Test it with:  m365-lake proxy --check",
                    flush=True,
                )
            print(
                "    The window is still open. Sign in manually, or paste one of the URLs "
                "below into the address bar.",
                flush=True,
            )
            with contextlib.suppress(Exception):
                await page.goto("about:blank")
        if atype == "personal":
            tour = (
                "Sign in with your personal Microsoft account, then open EACH of\n"
                "these at least once (so we collect every host's cookies):\n"
                "  - https://outlook.live.com/mail/\n"
                "  - https://outlook.live.com/people/\n"
                "  - https://outlook.live.com/calendar/\n"
                "  - https://onedrive.live.com/\n"
                "  - https://lists.live.com/\n"
                "  - https://teams.live.com/        (Teams for personal)\n"
                "  - https://to-do.live.com/tasks/  (To Do for personal)\n"
                "  - https://copilot.microsoft.com/ (click Sign in / Se connecter once!)\n"
                "then close the window. To Do and Copilot need their own sign-in,\n"
                "so don't skip them if you want those scraped.\n"
            )
        else:
            tour = (
                "Sign in with your work/school account (tick 'Stay signed in'),\n"
                "then open EACH of these at least once (so we collect every\n"
                "tenant host's cookies), then close the window:\n"
                "  - https://outlook.office.com/mail/\n"
                "  - https://outlook.office.com/people/\n"
                "  - https://outlook.office.com/calendar/\n"
                "  - https://www.office.com/launch/onedrive?auth=2\n"
                "  - https://www.office.com/launch/sharepoint?auth=2\n"
                "  - https://www.office.com/launch/lists?auth=2\n"
                "  - https://teams.microsoft.com/\n"
                "  - https://to-do.office.com/tasks/\n"
                "  - https://m365.cloud.microsoft/chat/   (Copilot)\n"
            )
        print("\n" + tour, flush=True)
        try:
            await page.wait_for_event("close", timeout=0)
        except Exception:
            pass
        with contextlib.suppress(Exception):
            await ctx.storage_state(path=str(state_path))
        await browser.close()


async def complete_sso_tile(page, *, timeout_ms: int = 20_000) -> bool:
    """Finish a Microsoft "pick an account" / session-tile sign-in.

    Some services (to-do.office.com, office.com) bounce a logged-in MSA through
    login.microsoftonline.com's convergence page that shows the account already
    ("We found an account you can use here") but needs the tile clicked to mint
    that service's token. We click it and wait to land back off the login host.

    Returns True if, after this, we're no longer on a login host.
    """
    import time as _t

    def _on_login(url: str) -> bool:
        return any(h in url for h in LOGIN_REDIRECT_HOSTS)

    # Give a late JS redirect a moment to settle onto the login page.
    await page.wait_for_timeout(1500)
    if not _on_login(page.url) and await page.locator("#NewSessionTitle, .tile").count() == 0:
        return not _on_login(page.url)

    deadline = _t.monotonic() + timeout_ms / 1000
    while _t.monotonic() < deadline:
        if not _on_login(page.url):
            return True
        # If an interactive credential / MFA input is visible, don't loop — real auth is needed.
        try:
            pw_box = page.locator("input[type='password']:visible, #idTxtBx_SAOTCC_OTC:visible")
            if await pw_box.count() > 0:
                return False
        except Exception:
            pass
        clicked = False
        for sel in (
            "#tilesHolder .tile:not(#otherTile)",
            "div.row.tile:not(#otherTile)",
            ".tile:not(#otherTile) .table",
            "[data-test-id='tile']",
        ):
            try:
                loc = page.locator(sel).first
                if await loc.count() and await loc.is_visible():
                    await loc.click(timeout=3000)
                    clicked = True
                    break
            except Exception:
                continue
        if not clicked:
            # JS fallback: click the account tile by its email / "Signed in" text (skip "Use another account").
            try:
                res = await page.evaluate(
                    """() => {
                      const cands = document.querySelectorAll(
                        '.tile, .table.tile, #tilesHolder > div, [role="button"]');
                      for (const t of cands) {
                        if (t.id === 'otherTile') continue;
                        const txt = (t.innerText || '');
                        if (/use another account/i.test(txt)) continue;
                        if (/@/.test(txt) || /signed in/i.test(txt)) { t.click(); return true; }
                      }
                      return false;
                    }"""
                )
                clicked = bool(res)
            except Exception:
                pass
        # Wait for navigation off the login host.
        try:
            await page.wait_for_url(
                lambda u: not _on_login(u), timeout=6000
            )
            return True
        except Exception:
            pass
        if not clicked:
            # Nothing to click and still on login → needs real interactive auth.
            break
        await page.wait_for_timeout(800)
    return not _on_login(page.url)


async def safe_text(locator, timeout_ms: int = 2000) -> str:
    try:
        return (await locator.first.inner_text(timeout=timeout_ms)).strip()
    except Exception:
        return ""


async def scroll_until_stable(page, selector: str, *, max_loops: int = 25, idle_ms: int = 1200) -> int:
    """Scroll a scrollable list until its child count stops growing.

    Returns the final count. Many M365 surfaces are virtualized; this is how we
    coax them to lay out more rows.
    """
    last = -1
    for _ in range(max_loops):
        count = await page.locator(selector).count()
        if count == last:
            break
        last = count
        try:
            await page.locator(selector).last.scroll_into_view_if_needed(timeout=2000)
        except Exception:
            pass
        await page.wait_for_timeout(idle_ms)
    return max(last, 0)


async def download_to_blob(page, trigger, *, ingest_client, account_id: str) -> dict | None:
    """Hand a clicked-download event to the ingest server as a blob."""
    try:
        async with page.expect_download(timeout=30_000) as dl_info:
            await trigger()
        download = await dl_info.value
    except Exception as e:
        log.warning("download failed: %s", e)
        return None
    tmp = paths().downloads(account_id) / download.suggested_filename
    await download.save_as(str(tmp))
    return {"path": tmp, "filename": download.suggested_filename}


async def check_proxy_exit_ip(proxy: dict[str, str] | None, *, timeout_ms: int = 20_000) -> str:
    """Launch headless Chromium with `proxy` and return the detected public exit IP."""
    import json as _json

    async_playwright = _playwright()
    async with async_playwright() as pw:
        launch_kwargs: dict[str, Any] = {"headless": True}
        if proxy:
            launch_kwargs["proxy"] = proxy
        browser = await pw.chromium.launch(**launch_kwargs)
        try:
            ctx = await browser.new_context()
            page = await ctx.new_page()
            last_err: Exception | None = None
            for probe_url, is_json in (
                ("https://api.ipify.org?format=json", True),
                ("https://ifconfig.me/ip", False),
            ):
                try:
                    await page.goto(probe_url, wait_until="domcontentloaded", timeout=timeout_ms)
                    raw = (await page.inner_text("body", timeout=5000)).strip()
                    if is_json:
                        ip = (_json.loads(raw).get("ip") or "").strip()
                    else:
                        ip = raw.splitlines()[0].strip()
                    if ip:
                        return ip
                except Exception as e:
                    last_err = e
                    continue
            raise RuntimeError(f"could not determine exit IP via {mask_proxy(proxy)}: {last_err}")
        finally:
            await browser.close()
