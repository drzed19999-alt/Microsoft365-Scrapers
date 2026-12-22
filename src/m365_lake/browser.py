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
import json
import logging
import os
import subprocess
import time
from pathlib import Path
from types import TracebackType
from typing import Any

from m365_lake.config import (
    BROWSER_CHANNEL,
    BROWSER_LOCALE,
    LOGIN_REDIRECT_HOSTS,
    URLS,
    account_type,
    mask_proxy,
    paths,
    resolve_proxy,
)

log = logging.getLogger("m365_lake.browser")


def _key(cookie: dict) -> tuple:
    return (cookie.get("name"), cookie.get("domain"), cookie.get("path"))


def merge_storage_state(base: dict, ours: dict, theirs: dict) -> dict:
    """This run's cookie changes, laid over the saved file as it is now.

    base   - the cookies as this run loaded them
    ours   - the cookies this run holds at the end
    theirs - the file at the end; another run, or a fresh session sent from
             the Edge extension, may have rewritten it meanwhile

    Writing `ours` whole would put back cookies loaded hours ago over newer
    ones: a two-day Salesforce run would undo a Microsoft sign-in made while
    it ran. So only what this run set, changed or dropped is applied.
    """
    def merge(b: dict, o: dict, t: dict) -> list:
        out = dict(t)
        for k, v in o.items():
            if b.get(k) != v:                   # set or changed during this run
                out[k] = v
        for k, v in b.items():
            if k not in o and out.get(k) == v:  # dropped by this run, untouched since
                out.pop(k)
        return list(out.values())

    def by(items, key):
        return {key(x): x for x in items or []}

    origin = lambda x: x.get("origin")  # noqa: E731
    return {
        "cookies": merge(by(base.get("cookies"), _key), by(ours.get("cookies"), _key),
                         by(theirs.get("cookies"), _key)),
        "origins": merge(by(base.get("origins"), origin), by(ours.get("origins"), origin),
                         by(theirs.get("origins"), origin)),
    }


def save_storage_state(path: Path, base: dict, ours: dict) -> None:
    """Merge this run's cookies into the file and replace it in one step."""
    try:
        theirs = json.loads(path.read_text(encoding="utf-8")) if path.is_file() else {}
    except Exception:
        theirs = {}
    merged = merge_storage_state(base, ours, theirs)
    tmp = path.with_name(f"{path.name}.{os.getpid()}.tmp")
    tmp.write_text(json.dumps(merged), encoding="utf-8")
    for attempt in range(5):        # another process may be reading it right now
        try:
            os.replace(tmp, path)
            return
        except PermissionError:
            time.sleep(0.2 * (attempt + 1))
    path.write_text(json.dumps(merged), encoding="utf-8")
    with contextlib.suppress(Exception):
        tmp.unlink()


async def _launch_browser(pw, launch_kwargs: dict):
    """Launch the configured browser channel (Microsoft Edge by default — it's
    Chromium-based and preinstalled on Windows, so no separate Chromium download),
    falling back to Playwright's bundled Chromium if that channel isn't installed."""
    # No explicit proxy means DIRECT — say so to Chromium. Without this it silently
    # falls back to the Windows system proxy, which on a locked-down box demands
    # authentication an isolated browser can't provide, so every navigation dies
    # with ERR_INVALID_AUTH_CREDENTIALS (a 407) even though 'direct' was asked for.
    if not launch_kwargs.get("proxy"):
        args = list(launch_kwargs.get("args") or [])
        if "--no-proxy-server" not in args:
            args.append("--no-proxy-server")
        launch_kwargs = {**launch_kwargs, "args": args}
    if BROWSER_CHANNEL:
        try:
            return await pw.chromium.launch(channel=BROWSER_CHANNEL, **launch_kwargs)
        except Exception as e:
            log.info(
                "browser channel %r unavailable (%s); using bundled Chromium",
                BROWSER_CHANNEL, str(e).splitlines()[0] if str(e) else e.__class__.__name__,
            )
    return await pw.chromium.launch(**launch_kwargs)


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
        self._browser = await _launch_browser(self._pw, launch_kwargs)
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
        # What this run started from, in Playwright's own form, so that at the
        # end only the cookies this run changed are written back.
        self._base_state = {}
        with contextlib.suppress(Exception):
            self._base_state = await self._context.storage_state()
        return self

    async def __aexit__(
        self,
        exc_type: type[BaseException] | None,
        exc: BaseException | None,
        tb: TracebackType | None,
    ) -> None:
        if self._context is not None:
            with contextlib.suppress(Exception):
                save_storage_state(paths().storage_state(self.account_id),
                                   getattr(self, "_base_state", {}),
                                   await self._context.storage_state())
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


def _edge_user_data_dir() -> Path | None:
    """The real Microsoft Edge profile root (holds the user's sign-in cookies)."""
    base = os.environ.get("LOCALAPPDATA")
    if not base:
        return None
    p = Path(base) / "Microsoft" / "Edge" / "User Data"
    return p if p.is_dir() else None


def _edge_running() -> bool:
    if os.name != "nt":
        return False
    try:
        r = subprocess.run(
            ["tasklist", "/FI", "IMAGENAME eq msedge.exe", "/NH"],
            capture_output=True, text=True, timeout=10,
        )
        return "msedge.exe" in (r.stdout or "")
    except Exception:
        return False


def _terminate_edge(timeout_s: float = 12.0) -> bool:
    """Force-close EVERY Microsoft Edge process so the profile's single-instance
    lock is released. On Windows the lock is held by the running process (not a
    file), and Edge's startup-boost / background-apps can respawn it after a normal
    close, so we loop: kill the tree, wait, re-check, until none remain or we run
    out of time. Returns True when Edge is fully gone."""
    if os.name != "nt":
        return True
    import time as _t

    deadline = _t.monotonic() + timeout_s
    while _t.monotonic() < deadline:
        if not _edge_running():
            return True
        with contextlib.suppress(Exception):
            subprocess.run(
                ["taskkill", "/F", "/T", "/IM", "msedge.exe"],
                stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=10,
            )
        _t.sleep(1.0)
    return not _edge_running()


def _clear_profile_locks(user_data_dir: Path) -> None:
    """Remove stale single-instance lock artifacts left by a force-killed Edge."""
    for name in ("SingletonLock", "SingletonCookie", "SingletonSocket", "lockfile"):
        with contextlib.suppress(Exception):
            (user_data_dir / name).unlink()


def _looks_like_profile_lock(msg: str) -> bool:
    m = msg.lower()
    return any(
        s in m
        for s in ("processsingleton", "singletonlock", "being used", "already in use",
                  "cannot create", "failed to create", "lock", "profile")
    )


class AttachedSession:
    """Scrape through the user's REAL, already-signed-in Microsoft Edge profile by
    launching Edge on that profile under Playwright's control (a persistent
    context) — NOT a fresh, isolated browser.

    Reusing the profile's cookies means a work/school account behind Conditional
    Access isn't re-challenged (the profile already passed MFA / device checks).
    No remote-debugging port is used, so this works on Edge 136+, which disabled
    --remote-debugging-port on the default profile for security. Edge must be fully
    CLOSED first, because a profile is single-instance locked.

    Exposes the surface the scrapers rely on: new_page, context, account_id/
    account_type, headless=False, proxy_override.
    """

    def __init__(
        self,
        account_id: str,
        *,
        profile: str = "Default",
        user_data_dir: str | None = None,
        **_ignored: Any,
    ) -> None:
        self.account_id = account_id
        self.account_type = account_type(account_id)
        self.headless = False           # a real, visible Edge window
        self.proxy_override = None      # the real Edge profile uses its own network
        self.proxy = None
        self.profile = profile
        self._user_data_dir = user_data_dir
        self._pw = None
        self._context = None
        self._own_pages: list[Any] = []

    async def __aenter__(self) -> "AttachedSession":
        self._pw = await _playwright()().start()
        raw = self._user_data_dir or _edge_user_data_dir()
        if not raw:
            with contextlib.suppress(Exception):
                await self._pw.stop()
            raise CookiesExpired(
                "could not find your Microsoft Edge profile (User Data). Set "
                "LOCALAPPDATA, or pass --edge-user-data-dir."
            )
        udd = Path(raw)
        downloads = paths().downloads(self.account_id)
        downloads.mkdir(parents=True, exist_ok=True)
        args = [
            "--disable-blink-features=AutomationControlled",
            f"--profile-directory={self.profile}",
            "--no-first-run",
            "--no-default-browser-check",
            # We force-kill Edge, so it thinks it crashed; suppress the "restore
            # pages?" bubble and session restore so launch isn't blocked/cluttered.
            "--hide-crash-restore-bubble",
            "--disable-features=InfiniteSessionRestore",
        ]

        # The profile is single-instance locked, so Edge must be FULLY closed —
        # including any background / startup-boost process that respawns after a
        # normal close. Do it ourselves, reliably, then clear stale lock files.
        log.info("closing Microsoft Edge so its profile can be used ...")
        _terminate_edge()
        _clear_profile_locks(udd)

        # Launch with a hard timeout + one retry: if a respawned background Edge
        # steals the launch, the first attempt times out instead of hanging
        # forever, and the retry force-kills it again and relaunches clean.
        try:
            self._context = await self._open_profile(udd, downloads, args)
        except Exception as e:  # noqa: BLE001
            log.info("Edge launch failed (%s); force-closing Edge and retrying once", type(e).__name__)
            _terminate_edge(timeout_s=15.0)
            _clear_profile_locks(udd)
            await asyncio.sleep(1.5)
            try:
                self._context = await self._open_profile(udd, downloads, args)
            except Exception as e2:  # noqa: BLE001
                await self._fail(e2)
        log.info("Edge profile ready; starting scrape ...")
        return self

    async def _open_profile(self, udd: Path, downloads: Path, args: list[str]):
        # channel="msedge": the profile is Edge's; bundled Chromium can't open it.
        # timeout: don't hang forever if a background Edge steals the launch.
        return await self._pw.chromium.launch_persistent_context(
            str(udd),
            channel="msedge",
            headless=False,
            accept_downloads=True,
            downloads_path=str(downloads),
            locale=BROWSER_LOCALE,
            no_viewport=True,
            args=args,
            timeout=75_000,
        )

    async def _fail(self, e: Exception) -> None:
        with contextlib.suppress(Exception):
            await self._pw.stop()
        msg = str(e)
        low = msg.lower()
        if _looks_like_profile_lock(msg) or "timeout" in low or "timed out" in low:
            raise CookiesExpired(
                "Could not open your Edge profile — it stayed locked, or Edge kept "
                "re-launching itself in the background and stole the launch.\n"
                "Fix it once, in Edge:\n"
                "  Settings -> System and performance ->\n"
                "    'Startup boost' = Off\n"
                "    'Continue running background extensions and apps ...' = Off\n"
                "Then fully quit Edge (Task Manager should show no 'Microsoft Edge'),\n"
                "and run the scrape again."
            ) from e
        raise CookiesExpired(f"could not open your Edge profile: {msg}") from e

    @property
    def context(self):
        assert self._context is not None, "AttachedSession not entered"
        return self._context

    async def new_page(self):
        page = await self._context.new_page()
        self._own_pages.append(page)
        return page

    async def __aexit__(
        self,
        exc_type: type[BaseException] | None,
        exc: BaseException | None,
        tb: TracebackType | None,
    ) -> None:
        # We launched this Edge, so close it cleanly (this is the user's profile,
        # but a normal close — their cookies/sign-in persist on disk).
        if self._context is not None:
            with contextlib.suppress(Exception):
                await self._context.close()
        if self._pw is not None:
            with contextlib.suppress(Exception):
                await self._pw.stop()


# Hosts to collect cookies from after an interactive sign-in. Each Microsoft
# service mints its own per-host auth cookies, so every one must be visited once
# while signed in. _auto_harvest walks these for the user (pure navigation +
# silent SSO — no credentials are ever entered by the tool).
PERSONAL_HARVEST: list[tuple[str, str]] = [
    ("https://outlook.live.com/mail/", ""),
    ("https://outlook.live.com/people/", ""),
    ("https://outlook.live.com/calendar/", ""),
    ("https://onedrive.live.com/", ""),
    ("https://lists.live.com/", ""),
    ("https://teams.live.com/", "Teams"),
    ("https://to-do.live.com/tasks/", "To Do — own sign-in"),
    ("https://copilot.microsoft.com/", "Copilot — own sign-in"),
]
WORK_HARVEST: list[tuple[str, str]] = [
    ("https://outlook.office.com/mail/", ""),
    ("https://outlook.office.com/people/", ""),
    ("https://outlook.office.com/calendar/", ""),
    ("https://www.office.com/launch/onedrive?auth=2", ""),
    ("https://www.office.com/launch/sharepoint?auth=2", ""),
    ("https://www.office.com/launch/lists?auth=2", ""),
    ("https://teams.microsoft.com/", ""),
    ("https://to-do.office.com/tasks/", ""),
    ("https://m365.cloud.microsoft/chat/", "Copilot"),
]


async def _wait_signed_in(page, *, max_wait_s: int = 300) -> bool:
    """Block until the user has finished signing in — the page leaves the login
    hosts (login.live.com / login.microsoftonline.com / login.microsoft.com) and
    stays off them for a few seconds. Returns False on timeout or if the window
    is closed first."""
    import time as _t

    deadline = _t.monotonic() + max_wait_s
    stable = 0
    while _t.monotonic() < deadline:
        try:
            url = page.url
        except Exception:
            return False  # window closed
        if url and not is_login_redirect(url) and "about:blank" not in url:
            stable += 1
            if stable >= 3:  # ~3s continuously off the login hosts
                return True
        else:
            stable = 0
        try:
            await page.wait_for_timeout(1000)
        except Exception:
            return False  # window closed mid-wait
    return False


async def _auto_harvest(page, harvest: list[tuple[str, str]]) -> None:
    """Visit every host once while signed in so each service's cookies land in
    storage_state. Pure navigation and silent SSO; the tool never types a
    password. To Do / Copilot gate behind a Sign-in button, which is clicked to
    kick off their silent SSO (still no credentials entered here)."""
    for url, _note in harvest:
        try:
            await page.goto(url, wait_until="domcontentloaded", timeout=45_000)
            await page.wait_for_timeout(2500)
            if is_login_redirect(page.url):
                with contextlib.suppress(Exception):
                    await complete_sso_tile(page)
            # Services with their own signed-out landing page: click Sign in to
            # start SSO (we already hold the account session).
            if any(h in url for h in ("to-do", "copilot")):
                for sel in (
                    "button:has-text('Sign in')", "button:has-text('Se connecter')",
                    "a:has-text('Sign in')", "a:has-text('Se connecter')",
                    "[data-testid='signInButton']",
                ):
                    try:
                        b = page.locator(sel).first
                        if await b.count() and await b.is_visible():
                            await b.click(timeout=3000)
                            await page.wait_for_timeout(3000)
                            if is_login_redirect(page.url):
                                with contextlib.suppress(Exception):
                                    await complete_sso_tile(page)
                            break
                    except Exception:
                        continue
            tag = "ok" if not is_login_redirect(page.url) else "NOT signed in — do it in the window"
            print(f"    - {url}  [{tag}]", flush=True)
        except Exception as e:
            print(f"    - {url}  (skipped: {str(e).splitlines()[0]})", flush=True)


async def interactive_login(account_id: str, *, proxy_override: str | None = None) -> None:
    """Open a window; the user signs in; the tool then auto-collects every host's
    cookies and saves them (also re-saved on window close)."""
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
        browser = await _launch_browser(pw, launch_kwargs)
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
        harvest = PERSONAL_HARVEST if atype == "personal" else WORK_HARVEST
        if atype == "personal":
            print(
                "\nSign in with your personal Microsoft account in the window.\n"
                "I'll then open every host automatically to collect its cookies —\n"
                "you don't have to click through them. Hosts I'll collect:",
                flush=True,
            )
        else:
            print(
                "\nSign in with your work/school account in the window (tick\n"
                "'Stay signed in'). I'll then open every tenant host automatically\n"
                "to collect its cookies. Hosts I'll collect:",
                flush=True,
            )
        for url, note in harvest:
            print(f"  - {url}" + (f"   ({note})" if note else ""), flush=True)
        if atype == "personal":
            print(
                "\nNote: To Do and Copilot gate behind a 'Sign in' button — I click it\n"
                "for you, but if Microsoft then asks for your password or to pick an\n"
                "account, do that in the window.",
                flush=True,
            )

        # Wait for sign-in to complete, then walk every host automatically.
        signed_in = await _wait_signed_in(page)
        if signed_in:
            print("\nsigned in — collecting cookies from every host…", flush=True)
            with contextlib.suppress(Exception):
                await _auto_harvest(page, harvest)
            with contextlib.suppress(Exception):
                await ctx.storage_state(path=str(state_path))
            print(
                "\ncookies saved. You can close the window now (anything else you\n"
                "open before closing is saved too).",
                flush=True,
            )
        else:
            print(
                "\n(couldn't detect sign-in automatically — open the hosts above\n"
                "yourself, then close the window.)",
                flush=True,
            )

        # Final save on window close — captures any extra manual visits.
        with contextlib.suppress(Exception):
            await page.wait_for_event("close", timeout=0)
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
        browser = await _launch_browser(pw, launch_kwargs)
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
