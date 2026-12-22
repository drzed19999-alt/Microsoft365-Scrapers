"""`m365-lake` command-line entry point (Playwright-only).

Subcommands:
  login <company>     Open a Chromium window; the user signs in once per company.
  scrape <company>    Run one or more sources against the local ingest server.
  schedule <company>  Install an OS scheduled task.
  serve               Run the ingest server (foreground).
  viewer              Open the viewer in the default browser.
  accounts            List configured companies.
"""
from __future__ import annotations

import argparse
import asyncio
import json
import logging
import os
import re
import shutil
import socket
import subprocess
import sys
import time
import urllib.error
import urllib.request
import webbrowser
from typing import Iterable

# Our ingest server lives on 127.0.0.1. A corporate/residential proxy configured
# in the environment (HTTP_PROXY/HTTPS_PROXY) must NEVER be used to reach it, or
# the readiness ping and viewer calls get tunneled to the proxy and time out
# ("ingest server failed to start within 15s") even though the server is up.
# Force urllib to go direct, and keep localhost on NO_PROXY for any other client.
_no_proxy = os.environ.get("NO_PROXY") or os.environ.get("no_proxy") or ""
for _h in ("127.0.0.1", "localhost", "::1"):
    if _h not in _no_proxy:
        _no_proxy = (_no_proxy + "," + _h).lstrip(",")
os.environ["NO_PROXY"] = _no_proxy
os.environ["no_proxy"] = _no_proxy
urllib.request.install_opener(
    urllib.request.build_opener(urllib.request.ProxyHandler({}))
)

from m365_lake import log_ui as ui
from m365_lake.browser import (
    AttachedSession,
    BrowserSession,
    CookiesExpired,
    PlaywrightMissing,
    check_proxy_exit_ip,
    interactive_login,
)
from m365_lake.config import (
    ACCOUNT_TYPES,
    INGEST_HOST,
    INGEST_PORT,
    INGEST_URL,
    UNPINNED_WORK_SOURCES,
    WORK_ONLY_SOURCES,
    account_type,
    load_profile,
    mask_proxy,
    paths,
    resolve_proxy,
    save_machine_proxy,
    save_profile,
)
from m365_lake.scrapers import IngestClient, ScrapeContext, ScrapeReport
from m365_lake.scrapers import calendar as s_calendar
from m365_lake.scrapers import contacts as s_contacts
from m365_lake.scrapers import copilot as s_copilot
from m365_lake.scrapers import lists as s_lists
from m365_lake.scrapers import onedrive as s_onedrive
from m365_lake.scrapers import onenote as s_onenote
from m365_lake.scrapers import outlook as s_outlook
from m365_lake.scrapers import salesforce as s_salesforce
from m365_lake.scrapers import sharepoint as s_sharepoint
from m365_lake.scrapers import teams_channels as s_teams_channels
from m365_lake.scrapers import teams_chat as s_teams_chat
from m365_lake.scrapers import todo as s_todo
from m365_lake.scrapers.work_only_stub import make_scraper as _stub

log = logging.getLogger("m365_lake.cli")


SCRAPERS = {
    "outlook": s_outlook.scrape,
    "onedrive": s_onedrive.scrape,
    "teams-chat": s_teams_chat.scrape,
    "contacts": s_contacts.scrape,
    "calendar": s_calendar.scrape,
    "lists": s_lists.scrape,
    "todo": s_todo.scrape,
    "copilot": s_copilot.scrape,
    "onenote": s_onenote.scrape,
    "sharepoint": s_sharepoint.scrape,
    "teams-channels": s_teams_channels.scrape,
    # Salesforce — SSO'd from the M365 account; first pass dumps DOM for pinning.
    "salesforce": s_salesforce.scrape,
    # work-only, not yet pinned (auto-skipped for personal accounts)
    "forms": _stub("forms", "forms"),
    "bookings": _stub("bookings", "bookings"),
    "planner": _stub("planner", "planner"),
}

ALL_SOURCES = list(SCRAPERS)


def _slug(name: str) -> str:
    return re.sub(r"[^a-z0-9_.-]+", "-", name.strip().lower()).strip("-") or "default"


def _load_display_name(account_id: str) -> str:
    return load_profile(account_id).get("display_name") or account_id


def _server_alive(timeout: float = 1.0) -> bool:
    """A real HTTP ping — TCP-open alone is not enough (TIME_WAIT lies)."""
    try:
        with urllib.request.urlopen(INGEST_URL + "/accounts", timeout=timeout) as resp:
            return resp.status == 200
    except (urllib.error.URLError, ConnectionError, socket.timeout, TimeoutError, OSError):
        return False


def _ensure_server_running() -> subprocess.Popen | None:
    """Start the ingest server if it's not answering HTTP; leave it running.

    Returning None (not a Popen handle) means the caller does NOT own the
    process — scrape no longer terminates it so the viewer and later scrapes
    find it alive.
    """
    if _server_alive():
        ui.info("ingest", f"already running at {INGEST_URL}")
        return None
    ui.step("ingest", f"starting server at {INGEST_URL}")
    proc = subprocess.Popen(
        [sys.executable, "-m", "m365_lake", "serve"],
        stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
    )
    for _ in range(60):
        if _server_alive():
            ui.ok("ingest", "server up")
            return None  # detach; let it live past this process
        if proc.poll() is not None:
            raise SystemExit(f"ingest server exited with code {proc.returncode}")
        time.sleep(0.25)
    proc.terminate()
    raise SystemExit("ingest server failed to start within 15s")


def cmd_login(args: argparse.Namespace) -> int:
    account_id = _slug(args.company)
    display = args.display_name or args.company
    atype = "personal" if args.personal else ("work" if args.work else args.type)
    if getattr(args, "proxy", None):
        try:
            saved = save_machine_proxy(args.proxy)
            ui.ok("proxy", f"saved machine proxy: {mask_proxy(saved)}")
        except ValueError as e:
            print(f"error: invalid proxy: {e}", file=sys.stderr)
            return 2
    save_profile(account_id, display_name=display, account_type=atype)
    try:
        asyncio.run(interactive_login(account_id, proxy_override=getattr(args, "proxy", None)))
    except PlaywrightMissing as e:
        print(f"error: {e}", file=sys.stderr)
        return 2
    print(f"ok: storage state saved for {account_id} ({display}, {atype})")
    return 0


async def _run_sources(
    account_id: str,
    display: str,
    sources: Iterable[str],
    max_items: int | None,
    full: bool,
    headless: bool,
    deep: bool = False,
    deep_objects: tuple[str, ...] = (),
    deep_only: bool = False,
    deep_match: str = "",
    deep_follow: bool = True,
    proxy_override: str | None = None,
    attach: bool = False,
    edge_profile: str = "Default",
    edge_user_data_dir: str | None = None,
) -> list[ScrapeReport]:
    reports: list[ScrapeReport] = []
    session = (
        AttachedSession(account_id, profile=edge_profile, user_data_dir=edge_user_data_dir)
        if attach
        else BrowserSession(account_id, headless=headless, proxy_override=proxy_override)
    )
    try:
        async with session as browser, IngestClient(INGEST_URL) as ic:
            ctx = ScrapeContext(
                account_id=account_id,
                display_name=display,
                ingest=ic,
                browser=browser,
                full=full,
                max_items=max_items,
                deep=deep,
                deep_objects=deep_objects,
                deep_only=deep_only,
                deep_match=deep_match,
                deep_follow=deep_follow,
            )
            for src in sources:
                fn = SCRAPERS.get(src)
                if fn is None:
                    reports.append(ScrapeReport(source=src, errors=[f"unknown source: {src}"]))
                    continue
                try:
                    reports.append(await fn(ctx))
                except Exception as e:
                    log.exception("scrape %s failed", src)
                    reports.append(ScrapeReport(source=src, errors=[repr(e)]))
    except PlaywrightMissing as e:
        reports.append(ScrapeReport(source="browser", errors=[str(e)]))
    except CookiesExpired as e:
        # --attach couldn't connect to a logged-in Edge; surface the hint, no traceback.
        reports.append(ScrapeReport(source="browser", errors=[str(e)]))
    return reports


# --- Salesforce in its own window -------------------------------------------
# A Salesforce --deep run takes days; the Microsoft sources take hours and talk
# to other servers. The menu starts Salesforce in a console window of its own
# and stays free for the rest. A small run file says which process has
# Salesforce, so the menu can show how it is doing and no second Salesforce
# run starts beside it.

def _run_file(account_id: str, source: str = "salesforce"):
    return paths().logs / f"run-{account_id}-{source}.json"


def _read_run(account_id: str, source: str = "salesforce") -> dict | None:
    try:
        return json.loads(_run_file(account_id, source).read_text(encoding="utf-8"))
    except Exception:
        return None


def _write_run(account_id: str, data: dict, source: str = "salesforce") -> None:
    f = _run_file(account_id, source)
    f.parent.mkdir(parents=True, exist_ok=True)
    f.write_text(json.dumps(data), encoding="utf-8")


def _now() -> str:
    from datetime import datetime
    return datetime.now().isoformat(timespec="seconds")


def _hhmm(iso: str | None) -> str:
    """14:52 today, 12-21 14:52 another day."""
    if not iso:
        return "?"
    from datetime import datetime
    day, clock = iso[:10], iso[11:16]
    return clock if day == datetime.now().strftime("%Y-%m-%d") else f"{day[5:]} {clock}"


def _pid_alive(pid) -> bool:
    """Is that process still running (and a Python one)?

    Never os.kill(pid, 0) on Windows: there it does not test, it terminates.
    """
    try:
        pid = int(pid)
    except (TypeError, ValueError):
        return False
    if pid <= 0:
        return False
    if os.name == "nt":
        import ctypes
        k32 = ctypes.windll.kernel32
        h = k32.OpenProcess(0x1000, False, pid)       # PROCESS_QUERY_LIMITED_INFORMATION
        if not h:
            return False
        try:
            code = ctypes.c_ulong()
            if not k32.GetExitCodeProcess(h, ctypes.byref(code)) or code.value != 259:
                return False                          # 259 = STILL_ACTIVE
            buf = ctypes.create_unicode_buffer(1024)
            size = ctypes.c_ulong(1024)
            if k32.QueryFullProcessImageNameW(h, 0, buf, ctypes.byref(size)):
                return "python" in buf.value.lower()  # a reused pid is someone else
            return True
        finally:
            k32.CloseHandle(h)
    try:
        os.kill(pid, 0)
    except ProcessLookupError:
        return False
    except PermissionError:
        return True
    return True


def _live_run(account_id: str, source: str = "salesforce") -> dict | None:
    """The run that has this source right now, if it is another process."""
    run = _read_run(account_id, source)
    if not run or run.get("status") not in ("starting", "running"):
        return None
    # The menu records the pid it started. Inside a venv that is Python's
    # launcher, whose child is the real scraper - so a run started from the
    # menu must not mistake its own launcher for a second Salesforce run.
    if run.get("pid") in (os.getpid(), os.getppid()):
        return None
    return run if _pid_alive(run.get("pid")) else None


def _sf_counts(account_id: str) -> tuple[int, int]:
    """(records opened, records stored) for Salesforce, straight from the lake."""
    try:
        import sqlite3
        dbp = paths().db
        if not dbp.is_file():
            return (0, 0)
        con = sqlite3.connect(f"file:{dbp}?mode=ro", uri=True)
        try:
            total, opened = con.execute(
                "SELECT COUNT(*), COALESCE(SUM(CASE WHEN json_extract(raw_meta_json, '$.deep') "
                "THEN 1 ELSE 0 END), 0) FROM items WHERE account_id=? AND source='salesforce'",
                (account_id,)).fetchone()
        finally:
            con.close()
        return (int(opened or 0), int(total or 0))
    except Exception:
        return (0, 0)


def _sf_status(account_id: str) -> str | None:
    """One line for the menu: how the Salesforce window is doing."""
    run = _read_run(account_id)
    if not run:
        return None
    P, FG, D = ui.paint, ui.FG, ui.DIM
    opened, total = _sf_counts(account_id)
    prog = f" · {opened:,} of {total:,} records opened" if total else ""
    status = run.get("status")
    if status in ("starting", "running"):
        if _live_run(account_id):
            where = "in its own window" if run.get("window") else "in another window"
            return P(f"● Salesforce running {where}", FG["green"]) + P(
                f" · since {_hhmm(run.get('started'))}{prog}", D)
        return P("○ Salesforce stopped before finishing", FG["yellow"]) + P(
            f" (window closed?) · started {_hhmm(run.get('started'))}{prog} · s carries on", D)
    if status == "finished":
        res = run.get("result") or {}
        return P("✓ Salesforce finished", FG["green"]) + P(
            f" {_hhmm(run.get('ended'))} · new={res.get('new', 0)} files={res.get('files', 0)} "
            f"errors={res.get('errors', 0)}{prog}", D)
    if status == "stopped":
        return P("○ Salesforce stopped", FG["yellow"]) + P(
            f" {_hhmm(run.get('ended'))}{prog} · s carries on", D)
    return None


def _start_sf_window(account_id: str, argv: list[str]) -> None:
    """Start a scrape in a console window of its own and return at once."""
    _ensure_server_running()        # one server for both windows; started here so they do not race
    cmd = [sys.executable, "-m", "m365_lake", *argv]
    if os.name != "nt":
        ui.warn("menu", "a window of its own is for Windows; run this in another terminal:")
        print("    " + " ".join(cmd))
        return
    proc = subprocess.Popen(cmd, creationflags=subprocess.CREATE_NEW_CONSOLE)
    _write_run(account_id, {"status": "starting", "pid": proc.pid, "started": _now(),
                            "window": True})
    ui.ok("menu", f"Salesforce started in its own window (pid {proc.pid})")
    print("  This menu stays free: run Outlook or anything else now.")
    print("  How it is doing shows under the account at the top (Enter refreshes).")


def _window_title(title: str) -> None:
    if os.name == "nt":
        try:
            import ctypes
            ctypes.windll.kernel32.SetConsoleTitleW(title)
        except Exception:
            pass


def cmd_scrape(args: argparse.Namespace) -> int:
    """Run a scrape; in a window of its own, keep that window open at the end."""
    if not getattr(args, "window", False):
        return _scrape(args)
    _window_title(f"OUTLAWS - Salesforce - {_slug(args.company)}")
    ui.info("window", "Salesforce runs here on its own; the menu window stays free.")
    ui.info("window", "Clicking inside this window pauses it - press Esc to carry on.")
    rc = 1
    try:
        rc = _scrape(args)
    except KeyboardInterrupt:
        ui.warn("salesforce", "stopped with Ctrl+C - start it again from the menu to carry on")
        rc = 130
    except Exception:
        import traceback
        traceback.print_exc()
    try:
        input(ui.paint("\n  Salesforce run ended - press Enter to close this window... ", ui.DIM))
    except (EOFError, KeyboardInterrupt):
        pass
    return rc


def _scrape(args: argparse.Namespace) -> int:
    account_id = _slug(args.company)
    display = _load_display_name(account_id)

    # Optional one-shot account-type override — handy with --attach, where there
    # may be no saved profile yet. Persisted so URLs + source filtering line up.
    if getattr(args, "work", False) or getattr(args, "personal", False):
        save_profile(account_id, account_type=("personal" if args.personal else "work"))

    # --attach reuses a live, already-signed-in Edge, so no saved login is needed.
    if not args.attach and not paths().storage_state(account_id).is_file():
        print(
            f"error: no storage state for {account_id}; run `m365-lake login {args.company}` first",
            file=sys.stderr,
        )
        return 2

    sources = ALL_SOURCES if args.source == "all" else [args.source]
    atype = account_type(account_id)
    proxy_override = getattr(args, "proxy", None)
    try:
        active_proxy = resolve_proxy(account_id, override=proxy_override)
    except ValueError as e:
        print(f"error: invalid proxy: {e}", file=sys.stderr)
        return 2

    ui.banner(f"m365-lake  scrape {account_id} ({display}, {atype})  → {', '.join(sources)}")
    ui.info("proxy", mask_proxy(active_proxy))

    if atype == "personal":
        skipped = [s for s in sources if s.replace("-", "_") in WORK_ONLY_SOURCES]
        sources = [s for s in sources if s.replace("-", "_") not in WORK_ONLY_SOURCES]
        for s in skipped:
            ui.warn(s, "skipped: not available for personal Microsoft accounts")
    elif args.source == "all":
        skipped = [s for s in sources if s.replace("-", "_") in UNPINNED_WORK_SOURCES]
        sources = [s for s in sources if s.replace("-", "_") not in UNPINNED_WORK_SOURCES]
        for s in skipped:
            ui.info(s, f"skipped on --source all (not yet pinned; run `--source {s}` to dump DOM)")

    # Never two Salesforce runs at once: they would open the same records.
    if "salesforce" in sources:
        other = _live_run(account_id)
        if other:
            where = "its own window" if other.get("window") else "another window"
            since = _hhmm(other.get("started"))
            if args.source == "salesforce":
                ui.err("salesforce", f"already running in {where} (since {since}); "
                                     "not starting a second one")
                return 3
            sources = [s for s in sources if s != "salesforce"]
            ui.info("salesforce", f"skipped: already running in {where} (since {since})")

    _ensure_server_running()
    run_kwargs = {"headless": not args.show}
    if getattr(args, "deep_only", False):
        run_kwargs["deep_only"] = True
    if getattr(args, "deep_match", None):
        run_kwargs["deep_match"] = args.deep_match
    if getattr(args, "no_follow", False):
        run_kwargs["deep_follow"] = False
    if getattr(args, "deep", False):
        run_kwargs["deep"] = True
        if getattr(args, "deep_object", None):
            run_kwargs["deep_objects"] = tuple(
                o.strip() for o in args.deep_object.split(",") if o.strip())
    if proxy_override is not None:
        run_kwargs["proxy_override"] = proxy_override
    if args.attach:
        run_kwargs["attach"] = True
        run_kwargs["edge_profile"] = args.edge_profile
        if getattr(args, "edge_user_data_dir", None):
            run_kwargs["edge_user_data_dir"] = args.edge_user_data_dir
        ui.info("attach", "launching your signed-in Microsoft Edge profile (close Edge first)")
    run = None
    if "salesforce" in sources:
        run = {"status": "running", "pid": os.getpid(), "started": _now(),
               "window": bool(getattr(args, "window", False)),
               "deep": bool(getattr(args, "deep", False)), "max_items": args.max_items}
        _write_run(account_id, run)
    try:
        reports = asyncio.run(
            _run_sources(account_id, display, sources, args.max_items, args.full, **run_kwargs)
        )
    except BaseException:
        if run:
            _write_run(account_id, {**run, "status": "stopped", "ended": _now()})
        raise
    if run:
        sf = next((r for r in reports if r.source == "salesforce"), None)
        _write_run(account_id, {**run, "status": "finished", "ended": _now(), "result": {
            "new": sf.items_new if sf else 0, "updated": sf.items_updated if sf else 0,
            "files": sf.attachments if sf else 0, "errors": len(sf.errors) if sf else 0}})

    print()
    for r in reports:
        ui.report_line(
            r.source,
            new=r.items_new,
            skipped=r.items_skipped,
            attachments=r.attachments,
            bytes_=r.bytes_downloaded,
            errors=len(r.errors),
        )
        for e in r.errors:
            ui.err(r.source, e)
    print()

    return 0 if not any(r.errors for r in reports) else 1


def cmd_schedule(args: argparse.Namespace) -> int:
    from m365_lake.scheduler import install_schedule
    account_id = _slug(args.company)
    msg = install_schedule(account_id, args.cron, source=args.source)
    print(msg)
    return 0


def cmd_serve(args: argparse.Namespace) -> int:
    from m365_lake.ingest_server import serve_forever
    serve_forever()
    return 0


def cmd_viewer(args: argparse.Namespace) -> int:
    _ensure_server_running()
    webbrowser.open(INGEST_URL + "/")
    print(f"opened {INGEST_URL}")
    return 0


def cmd_reset(args: argparse.Namespace) -> int:
    """Wipe all ingested rows + blobs references for one company (keeps login)."""
    account_id = _slug(args.company)
    if not args.yes:
        ui.warn("ingest", f"this deletes everything scraped for '{account_id}' "
                          "(logins and session cookies are not touched).")
        print("Re-run with --yes to confirm.", flush=True)
        return 1
    _ensure_server_running()
    try:
        req = urllib.request.Request(
            INGEST_URL + "/reset",
            data=json.dumps({"account_id": account_id}).encode(),
            headers={"Content-Type": "application/json"},
            method="POST",
        )
        with urllib.request.urlopen(req, timeout=10) as resp:
            resp.read()
    except Exception as e:
        print(f"reset failed: {e}", file=sys.stderr)
        return 2
    ui.ok("ingest", f"deleted the scraped data for '{account_id}' - "
                    "logins and session cookies not touched, no sign-in needed")
    return 0


def cmd_logout(args: argparse.Namespace) -> int:
    """Delete saved Microsoft login cookies (and optionally wipe all scraped data)."""
    root = paths().root
    if args.all:
        if args.wipe:
            cmd_stop(args)
            if root.exists():
                shutil.rmtree(root, ignore_errors=True)
            ui.ok("logout", f"wiped entire data lake + all saved logins at {root}")
            return 0
        removed = 0
        if paths().profiles.is_dir():
            for st in paths().profiles.glob("*/storage_state.json"):
                st.unlink(missing_ok=True)
                removed += 1
        ui.ok("logout", f"removed saved login cookies for {removed} account(s)")
        return 0

    if not args.company:
        print("error: specify a company name (`m365-lake logout acme`) or `--all`", file=sys.stderr)
        return 2

    account_id = _slug(args.company)
    st = paths().storage_state(account_id)
    if st.is_file():
        st.unlink()
        ui.ok("logout", f"deleted saved login cookies for '{account_id}'")
    else:
        ui.info("logout", f"no saved login cookies found for '{account_id}'")

    if args.wipe:
        if _server_alive():
            try:
                req = urllib.request.Request(
                    INGEST_URL + "/reset",
                    data=json.dumps({"account_id": account_id}).encode(),
                    headers={"Content-Type": "application/json"},
                    method="POST",
                )
                with urllib.request.urlopen(req, timeout=10) as resp:
                    resp.read()
            except Exception:
                pass
        prof_dir = paths().profile(account_id)
        if prof_dir.is_dir():
            shutil.rmtree(prof_dir, ignore_errors=True)
        ui.ok("logout", f"wiped profile & ingested data for '{account_id}'")
    return 0


def cmd_stop(args: argparse.Namespace) -> int:
    """Stop the background ingest server on Windows/Unix."""
    if not _server_alive():
        print("ingest server is not running")
        return 0
    killed = False
    if sys.platform == "win32":
        try:
            out = subprocess.run(
                ["powershell", "-NoProfile", "-Command",
                 "Get-NetTCPConnection -LocalPort 8765 -State Listen | "
                 "ForEach-Object { Stop-Process -Id $_.OwningProcess -Force }"],
                check=False, capture_output=True, text=True, timeout=10,
            )
            killed = out.returncode == 0
        except Exception as e:
            print(f"could not stop: {e}", file=sys.stderr)
            return 2
    else:
        try:
            out = subprocess.run(["lsof", "-t", "-iTCP:8765", "-sTCP:LISTEN"],
                                 check=False, capture_output=True, text=True)
            for pid in out.stdout.split():
                subprocess.run(["kill", pid], check=False)
                killed = True
        except Exception as e:
            print(f"could not stop: {e}", file=sys.stderr)
            return 2
    print("stopped" if killed else "no listener found on 8765")
    return 0


def cmd_accounts(args: argparse.Namespace) -> int:
    _ensure_server_running()
    try:
        with urllib.request.urlopen(INGEST_URL + "/accounts", timeout=5) as resp:
            data = json.load(resp)
    except Exception as e:
        print(f"could not reach server: {e}", file=sys.stderr)
        return 2
    for a in data.get("accounts", []):
        atype = load_profile(a["account_id"]).get("account_type", "work")
        px = mask_proxy(resolve_proxy(a["account_id"]))
        print(
            f"- {a['account_id']}  [{atype}]  {a['display_name']}  "
            f"items={a['item_count']}  proxy={px}  last_scraped={a.get('last_scraped_at')}"
        )
    return 0


def cmd_proxy(args: argparse.Namespace) -> int:
    """View, set, test, or clear the machine-wide M365 browser proxy."""
    if args.clear:
        save_machine_proxy(None)
        ui.ok("proxy", "cleared machine proxy (now using direct connection)")
        if not args.check:
            return 0

    elif args.value is not None:
        try:
            saved = save_machine_proxy(args.value)
        except ValueError as e:
            print(f"error: invalid proxy: {e}", file=sys.stderr)
            return 2
        if saved and saved.get("server", "").startswith("socks") and saved.get("username"):
            ui.warn(
                "proxy",
                "Chromium does not support username/password auth on SOCKS proxies; "
                "use your provider's HTTP port (http://user:pass@host:port) if auth fails.",
            )
        ui.ok("proxy", f"saved machine proxy to {paths().config_json}: {mask_proxy(saved)}")

    try:
        current = resolve_proxy()
    except ValueError as e:
        print(f"error: invalid configured proxy: {e}", file=sys.stderr)
        return 2

    if args.value is None and not args.clear and not args.check:
        print(f"active proxy: {mask_proxy(current)}  (config: {paths().config_json})")
        return 0

    if args.check:
        ui.step("proxy", f"verifying exit IP via Chromium ({mask_proxy(current)})…")
        try:
            ip = asyncio.run(check_proxy_exit_ip(current))
        except Exception as e:
            ui.err("proxy", f"proxy check failed: {e}")
            return 1
        ui.ok("proxy", f"exit IP: {ip}  ({mask_proxy(current)})")

    return 0


def _local_profiles() -> list[tuple[str, str, bool]]:
    """Return [(account_id, account_type, has_storage_state)] from ~/.m365-lake/profiles."""
    out: list[tuple[str, str, bool]] = []
    pdir = paths().profiles
    if not pdir.is_dir():
        return out
    for sub in sorted(pdir.iterdir()):
        if not sub.is_dir():
            continue
        aid = sub.name
        prof = load_profile(aid)
        has_state = (sub / "storage_state.json").is_file()
        if not prof and not has_state:
            continue
        out.append((aid, prof.get("account_type", "work"), has_state))
    return out


def _ask_company(profiles: list[tuple[str, str, bool]], *, allow_new: bool) -> str | None:
    if len(profiles) == 1 and not allow_new:
        aid = profiles[0][0]
        raw = input(f"  Company label [{aid}]: ").strip()
        return _slug(raw) if raw else aid

    if profiles:
        print("  " + ui.paint("Configured accounts:", ui.DIM))
        for idx, (aid, atype, has_state) in enumerate(profiles, 1):
            status = (ui.paint("logged in", ui.FG["green"]) if has_state
                      else ui.paint("no login yet", ui.FG["red"]))
            num = ui.paint(str(idx), ui.GOLD, ui.BOLD)
            print(f"    {num}) {ui.paint(aid, ui.BOLD)} {ui.paint(atype, ui.FG['yellow'])} · {status}")

    default_name = profiles[0][0] if profiles else "company"
    prompt = f"  Company label (or number) [{default_name}]: "
    raw = input(prompt).strip()
    if not raw:
        return default_name
    if raw.isdigit() and 1 <= int(raw) <= len(profiles):
        return profiles[int(raw) - 1][0]
    return _slug(raw)


def _ago(iso: str | None) -> str:
    """Human 'time since' for a stored ISO timestamp."""
    if not iso:
        return "never scraped"
    try:
        from datetime import datetime, timezone
        dt = datetime.fromisoformat(str(iso).replace("Z", "+00:00"))
        if dt.tzinfo is None:
            dt = dt.replace(tzinfo=timezone.utc)
        secs = max(0, int((datetime.now(timezone.utc) - dt).total_seconds()))
        if secs < 60:
            return "just now"
        if secs < 3600:
            return f"{secs // 60}m ago"
        if secs < 86400:
            return f"{secs // 3600}h ago"
        return f"{secs // 86400}d ago"
    except Exception:
        return str(iso)[:10]


def _account_stats() -> dict[str, tuple[int, str | None]]:
    """Best-effort {account_id: (item_count, last_scraped_at)} from the local DB."""
    stats: dict[str, tuple[int, str | None]] = {}
    try:
        dbp = paths().db
        if not dbp.is_file():
            return stats
        from m365_lake.storage import db as _db
        conn = _db.connect(dbp)
        try:
            for a in _db.list_accounts(conn):
                stats[a["account_id"]] = (a.get("item_count", 0), a.get("last_scraped_at"))
        finally:
            conn.close()
    except Exception:
        pass
    return stats


def _render_menu(profiles: list[tuple[str, str, bool]], stats: dict) -> None:
    """Draw the branded OUTLAWS launcher screen."""
    G, B, D = ui.GOLD, ui.BOLD, ui.DIM
    FG = ui.FG
    P = ui.paint
    rule = P("─" * 60, G)

    try:
        px = mask_proxy(resolve_proxy())
    except Exception as e:
        px = f"invalid ({e})"
    px_col = P(px, FG["gray"]) if px.startswith("none") else P(px, FG["cyan"])

    print(rule)
    print(f"  {P('$', G, B)}  {P('OUTLAWS', FG['white'], B)}   {P('· M365 Lake', D)}")
    print(f"  {P('local-first Microsoft 365 warehouse', D)}")
    print(rule)
    print(f"  {P('Proxy', D)}     {px_col}")
    if profiles:
        print(f"  {P('Accounts', D)}")
        for aid, atype, logged in profiles:
            count, last = stats.get(aid, (0, None))
            state = P("● logged in", FG["green"]) if logged else P("○ not logged in", FG["red"])
            meta = P(f"{count} items · {_ago(last)}", D)
            print(f"    {P(aid, FG['white'], B)}  {P(atype, FG['yellow'])}  {state}  {meta}")
            sf_line = _sf_status(aid)
            if sf_line:
                print(f"      {sf_line}")
    else:
        print(f"  {P('Accounts', D)}  {P('(none yet — pick 1 or 2 to sign in)', D)}")
    print(rule)

    def grp(title: str) -> None:
        print(f"\n  {P(title, D, B)}")

    def opt(n: str, label: str, hint: str = "") -> None:
        tail = f"  {P('— ' + hint, D)}" if hint else ""
        print(f"   {P(n, G, B)}  {label}{tail}")

    grp("SIGN IN")
    opt("1", "Business / Work account")
    opt("2", "Personal account", "@outlook / @hotmail / @live")
    grp("SCRAPE")
    opt("3", "Full pull", "all sources")
    opt("4", "Quick update", "new items only")
    opt("5", "Single source…")
    opt("s", "Salesforce in its own window", "this menu stays free for the rest")
    grp("DATA & SETTINGS")
    opt("6", "Open viewer in browser")
    opt("7", "Proxy", "set / check exit IP / clear")
    opt("8", "Logout / wipe")
    opt("9", "Delete scraped data", "logins & session cookies not touched")
    print()
    opt("0", "Exit")


def _menu_action(choice: str, profiles: list[tuple[str, str, bool]]) -> None:
    """Dispatch one launcher choice. Returns to let the caller pause + redraw."""
    if choice in ("1", "2"):
        company = _ask_company(profiles, allow_new=True)
        if not company:
            return
        main(["login", company] + (["--personal"] if choice == "2" else ["--work"]))

    elif choice in ("3", "4"):
        if not profiles:
            ui.warn("menu", "no account yet — use option 1 or 2 to sign in first")
            return
        company = _ask_company(profiles, allow_new=False)
        if not company:
            return
        main(["scrape", company] + (["--full"] if choice == "3" else []))

    elif choice == "5":
        if not profiles:
            ui.warn("menu", "no account yet — use option 1 or 2 to sign in first")
            return
        company = _ask_company(profiles, allow_new=False)
        if not company:
            return
        print("  " + ui.paint("sources: ", ui.DIM) + ", ".join(ALL_SOURCES))
        src = input("  Source [outlook]: ").strip().lower() or "outlook"
        if src not in ALL_SOURCES:
            ui.err("menu", f"unknown source: {src}")
            return
        full_ans = input("  Full re-pull? [y/N]: ").strip().lower()
        argv = ["scrape", company, "--source", src]
        if full_ans in ("y", "yes"):
            argv.append("--full")
        main(argv)

    elif choice == "6":
        main(["viewer"])

    elif choice == "7":
        print("   " + ui.paint("a", ui.GOLD, ui.BOLD) + "  Set / replace proxy (and test exit IP)")
        print("   " + ui.paint("b", ui.GOLD, ui.BOLD) + "  Test current exit IP")
        print("   " + ui.paint("c", ui.GOLD, ui.BOLD) + "  Clear proxy (use direct connection)")
        sub = input("  Choose [a/b/c]: ").strip().lower()
        if sub == "a":
            val = input(
                "  Paste proxy (user:pass:host:port, host:port:user:pass, or http://...): "
            ).strip()
            if val:
                main(["proxy", val, "--check"])
        elif sub == "b":
            main(["proxy", "--check"])
        elif sub == "c":
            main(["proxy", "--clear"])

    elif choice == "8":
        print("   " + ui.paint("a", ui.GOLD, ui.BOLD) + "  Logout one account (keep scraped data)")
        print("   " + ui.paint("b", ui.GOLD, ui.BOLD) + "  Logout + wipe one account's scraped data")
        print("   " + ui.paint("c", ui.GOLD, ui.BOLD) + "  Wipe EVERYTHING (all logins + all data)")
        sub = input("  Choose [a/b/c]: ").strip().lower()
        busy = [aid for aid, _t, _l in profiles if _live_run(aid)]
        if sub in ("a", "b"):
            company = _ask_company(profiles, allow_new=False)
            if company and company in busy:
                ui.warn("menu", f"Salesforce is running in its own window for '{company}' - "
                                "let it finish or close that window first")
            elif company:
                main(["logout", company] + (["--wipe"] if sub == "b" else []))
        elif sub == "c" and busy:
            ui.warn("menu", "Salesforce is running in its own window - "
                            "let it finish or close that window first")
        elif sub == "c":
            confirm = input("  Type " + ui.paint("YES", ui.FG["red"], ui.BOLD)
                            + " to wipe all logins and scraped data: ").strip()
            if confirm == "YES":
                main(["logout", "--all", "--wipe"])

    elif choice == "s":
        if not profiles:
            ui.warn("menu", "no account yet — use option 1 or 2 to sign in first")
            return
        company = _ask_company(profiles, allow_new=False)
        if not company:
            return
        live = _live_run(company)
        if live:
            ui.info("menu", f"Salesforce is already running in its own window "
                            f"(since {_hhmm(live.get('started'))}) - nothing started")
            return
        print("   " + ui.paint("a", ui.GOLD, ui.BOLD)
              + "  Everything: every record, its files and linked records"
              + ui.paint("  — carries on where it stopped", ui.DIM))
        print("   " + ui.paint("b", ui.GOLD, ui.BOLD) + "  Quick test: 10 records")
        sub = input("  Choose [a/b] [a]: ").strip().lower() or "a"
        if sub not in ("a", "b"):
            ui.warn("menu", "nothing started")
            return
        argv = ["scrape", company, "--source", "salesforce", "--deep", "--window"]
        if sub == "b":
            argv += ["--max-items", "10"]
        _start_sf_window(company, argv)

    elif choice == "9":
        if not profiles:
            ui.warn("menu", "no account yet - nothing to delete")
            return
        company = _ask_company(profiles, allow_new=False)
        if not company:
            return
        if _live_run(company):
            ui.warn("menu", f"Salesforce is running in its own window for '{company}' - "
                            "let it finish or close that window first. Nothing deleted.")
            return
        count = _account_stats().get(company, (0, None))[0]
        print()
        print("  " + ui.paint(f"Deletes everything scraped for '{company}'", ui.BOLD)
              + ui.paint(f"  ({count} items)", ui.DIM))
        print("    records, folders, file entries and search index, every source;")
        print("    the next scrape starts from scratch.")
        print("  " + ui.paint("Not touched:", ui.FG["green"], ui.BOLD)
              + " logins and session cookies - you stay signed in.")
        print("  " + ui.paint("This cannot be undone.", ui.FG["red"]))
        confirm = input("  Type " + ui.paint("DELETE", ui.FG["red"], ui.BOLD)
                        + " to confirm: ").strip()
        if confirm == "DELETE":
            main(["reset", company, "--yes"])
        else:
            ui.info("menu", "nothing deleted")

    else:
        ui.warn("menu", "pick a number from 0 to 9, or s")


def cmd_menu(args: argparse.Namespace) -> int:
    """Interactive, branded console launcher for double-click RDP operation."""
    while True:
        ui.clear()
        profiles = _local_profiles()
        stats = _account_stats()
        _render_menu(profiles, stats)

        try:
            choice = input("\n  " + ui.paint("❯", ui.GOLD, ui.BOLD) + " Select [0-9, s]  (Enter refreshes): ").strip().lower()
        except (EOFError, KeyboardInterrupt):
            print()
            return 0

        if choice in ("0", "q", "quit", "exit"):
            ui.clear()
            return 0
        if not choice:          # Enter alone: redraw, e.g. to see the Salesforce window's progress
            continue

        print()
        try:
            _menu_action(choice, profiles)
        except SystemExit:
            pass
        except KeyboardInterrupt:
            print("\n  (interrupted — returning to menu)")
        except Exception as e:
            ui.err("menu", str(e))

        try:
            input(ui.paint("\n  press Enter to return to the menu… ", ui.DIM))
        except (EOFError, KeyboardInterrupt):
            return 0


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(prog="m365-lake")
    sub = p.add_subparsers(dest="cmd", required=False)

    sp = sub.add_parser("menu", help="interactive console launcher menu (default when no subcommand is given)")
    sp.set_defaults(func=cmd_menu)

    sp = sub.add_parser("login", help="interactive Playwright sign-in for a company")
    sp.add_argument("company")
    sp.add_argument("--display-name", default=None)
    group = sp.add_mutually_exclusive_group()
    group.add_argument("--personal", action="store_true",
                       help="personal Microsoft account (@outlook.com, @hotmail.com, @live.com)")
    group.add_argument("--work", action="store_true",
                       help="work/school account (default)")
    sp.add_argument("--type", choices=ACCOUNT_TYPES, default="work",
                    help=argparse.SUPPRESS)
    sp.add_argument("--proxy", default=None,
                    help="set & use proxy (http://user:pass@host:port or host:port:user:pass)")
    sp.set_defaults(func=cmd_login)

    sp = sub.add_parser("scrape", help="run scrapers for one company")
    sp.add_argument("company")
    sp.add_argument("--source", choices=ALL_SOURCES + ["all"], default="all")
    sp.add_argument("--max-items", type=int, default=None)
    sp.add_argument("--full", action="store_true", help="ignore seen-ids; re-fetch everything")
    sp.add_argument("--deep", action="store_true",
                    help="Salesforce: open every record's own page for all its fields, "
                         "related lists and attachments (slow; resumable)")
    sp.add_argument("--deep-object", default=None,
                    help="limit --deep to these objects, comma separated "
                         "(e.g. Account,Contact). Default: every object.")
    sp.add_argument("--deep-only", action="store_true",
                    help="skip the list views and resume the record pass straight away")
    sp.add_argument("--deep-match", default=None,
                    help="deepen only records whose name contains this (spot-check one record)")
    sp.add_argument("--no-follow", action="store_true",
                    help="Salesforce --deep: do not open the records the related lists "
                         "link to (Users, Orders, ...) - only the listed ones")
    sp.add_argument("--show", action="store_true", help="run with a visible browser window (debug)")
    sp.add_argument("--proxy", default=None,
                    help="override proxy for this run (or 'direct' to bypass)")
    sp.add_argument("--attach", action="store_true",
                    help="reuse your signed-in Microsoft Edge profile instead of a saved login "
                         "(close Edge first; the tool launches your profile and scrapes)")
    sp.add_argument("--edge-profile", default="Default",
                    help="Edge profile directory to use with --attach (default 'Default')")
    sp.add_argument("--edge-user-data-dir", default=None,
                    help="override the Edge 'User Data' folder for --attach")
    grp = sp.add_mutually_exclusive_group()
    grp.add_argument("--work", action="store_true",
                     help="treat this company as a work/school account for this run")
    grp.add_argument("--personal", action="store_true",
                     help="treat this company as a personal account for this run")
    sp.add_argument("--window", action="store_true", help=argparse.SUPPRESS)
    sp.set_defaults(func=cmd_scrape)

    sp = sub.add_parser("proxy", help="view, set, test, or clear the machine-wide browser proxy")
    sp.add_argument("value", nargs="?", default=None,
                    help="proxy (http://user:pass@host:port, host:port:user:pass, socks5://host:port)")
    sp.add_argument("--check", action="store_true",
                    help="launch headless Chromium and print the detected public exit IP")
    sp.add_argument("--clear", action="store_true",
                    help="remove the saved proxy and revert to direct connection")
    sp.set_defaults(func=cmd_proxy)

    sp = sub.add_parser("schedule", help="install an OS scheduled task")
    sp.add_argument("company")
    sp.add_argument("--cron", required=True)
    sp.add_argument("--source", default="all")
    sp.set_defaults(func=cmd_schedule)

    sp = sub.add_parser("serve", help="run the ingest server")
    sp.set_defaults(func=cmd_serve)

    sp = sub.add_parser("viewer", help="open the viewer in the default browser")
    sp.set_defaults(func=cmd_viewer)

    sp = sub.add_parser("accounts", help="list configured companies")
    sp.set_defaults(func=cmd_accounts)

    sp = sub.add_parser("stop", help="stop the background ingest server")
    sp.set_defaults(func=cmd_stop)

    sp = sub.add_parser("reset", help="delete a company's ingested data (keeps login)")
    sp.add_argument("company")
    sp.add_argument("--yes", action="store_true", help="confirm the deletion")
    sp.set_defaults(func=cmd_reset)

    sp = sub.add_parser("logout", help="clear saved Microsoft login cookies (and optionally wipe data)")
    sp.add_argument("company", nargs="?", default=None, help="company label (omit with --all)")
    sp.add_argument("--all", action="store_true", help="log out every configured account on this machine")
    sp.add_argument("--wipe", action="store_true",
                    help="also delete scraped data/profile (with --all --wipe, deletes ~/.m365-lake completely)")
    sp.set_defaults(func=cmd_logout)

    return p


def main(argv: list[str] | None = None) -> int:
    logging.basicConfig(
        level=logging.INFO, format="%(asctime)s %(levelname)s %(name)s %(message)s"
    )
    args = build_parser().parse_args(argv)
    func = getattr(args, "func", None) or cmd_menu
    return int(func(args) or 0)


if __name__ == "__main__":
    raise SystemExit(main())
