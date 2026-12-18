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

from m365_lake import log_ui as ui
from m365_lake.browser import (
    BrowserSession,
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
    proxy_override: str | None = None,
) -> list[ScrapeReport]:
    reports: list[ScrapeReport] = []
    try:
        async with BrowserSession(
            account_id,
            headless=headless,
            proxy_override=proxy_override,
        ) as browser, IngestClient(INGEST_URL) as ic:
            ctx = ScrapeContext(
                account_id=account_id,
                display_name=display,
                ingest=ic,
                browser=browser,
                full=full,
                max_items=max_items,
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
    return reports


def cmd_scrape(args: argparse.Namespace) -> int:
    account_id = _slug(args.company)
    display = _load_display_name(account_id)

    if not paths().storage_state(account_id).is_file():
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

    _ensure_server_running()
    run_kwargs = {"headless": not args.show}
    if proxy_override is not None:
        run_kwargs["proxy_override"] = proxy_override
    reports = asyncio.run(
        _run_sources(account_id, display, sources, args.max_items, args.full, **run_kwargs)
    )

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
        ui.warn("ingest", f"this deletes all items/folders for '{account_id}' from the warehouse.")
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
    ui.ok("ingest", f"reset '{account_id}' (login/storage-state kept)")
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
        print("  Configured accounts:")
        for idx, (aid, atype, has_state) in enumerate(profiles, 1):
            status = "logged in" if has_state else "no login yet"
            print(f"    {idx}) {aid} [{atype}, {status}]")

    default_name = profiles[0][0] if profiles else "company"
    prompt = f"  Company label (or number) [{default_name}]: "
    raw = input(prompt).strip()
    if not raw:
        return default_name
    if raw.isdigit() and 1 <= int(raw) <= len(profiles):
        return profiles[int(raw) - 1][0]
    return _slug(raw)


def cmd_menu(args: argparse.Namespace) -> int:
    """Interactive console menu for double-click RDP operation."""
    while True:
        try:
            px_str = mask_proxy(resolve_proxy())
        except Exception as e:
            px_str = f"invalid ({e})"
        profiles = _local_profiles()
        if profiles:
            acct_str = ", ".join(
                f"{aid} [{atype}, {'logged in' if ok else 'not logged in'}]"
                for aid, atype, ok in profiles
            )
        else:
            acct_str = "(none yet — choose 1 or 2 to sign in)"

        print("\n============================================================")
        print("  M365 Lake — RDP Launcher")
        print("============================================================")
        print(f"  Proxy    : {px_str}")
        print(f"  Accounts : {acct_str}")
        print("------------------------------------------------------------")
        print("  1) Login  — Business / Work account")
        print("  2) Login  — Personal account (@outlook / @hotmail / @live)")
        print("  3) Scrape — Full pull (all sources)")
        print("  4) Scrape — Quick update (new items only)")
        print("  5) Scrape — Single source (outlook, onedrive, teams-chat…)")
        print("  6) Viewer — Open local data viewer in browser")
        print("  7) Proxy  — Set / Check exit IP / Clear")
        print("  8) Logout — Clear saved Microsoft login / Wipe data")
        print("  0) Exit")
        print("------------------------------------------------------------")

        try:
            choice = input("Select an option [0-8]: ").strip()
        except (EOFError, KeyboardInterrupt):
            print()
            return 0

        if choice in ("0", "q", "quit", "exit"):
            return 0

        try:
            if choice in ("1", "2"):
                personal = choice == "2"
                company = _ask_company(profiles, allow_new=True)
                if not company:
                    continue
                main(["login", company] + (["--personal"] if personal else ["--work"]))

            elif choice in ("3", "4"):
                if not profiles:
                    print("  [!] No account logged in yet — run option 1 or 2 first.")
                    continue
                company = _ask_company(profiles, allow_new=False)
                if not company:
                    continue
                argv = ["scrape", company] + (["--full"] if choice == "3" else [])
                main(argv)

            elif choice == "5":
                if not profiles:
                    print("  [!] No account logged in yet — run option 1 or 2 first.")
                    continue
                company = _ask_company(profiles, allow_new=False)
                if not company:
                    continue
                print(f"  Available sources: {', '.join(ALL_SOURCES)}")
                src = input("  Source name [outlook]: ").strip().lower() or "outlook"
                if src not in ALL_SOURCES:
                    print(f"  [!] Unknown source: {src}")
                    continue
                full_ans = input("  Full re-pull? [y/N]: ").strip().lower()
                argv = ["scrape", company, "--source", src]
                if full_ans in ("y", "yes"):
                    argv.append("--full")
                main(argv)

            elif choice == "6":
                main(["viewer"])

            elif choice == "7":
                print("  a) Set / replace proxy (and test exit IP)")
                print("  b) Test current exit IP")
                print("  c) Clear proxy (use direct connection)")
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
                print("  a) Logout one account (keep scraped data)")
                print("  b) Logout + wipe one account's scraped data")
                print("  c) Wipe EVERYTHING on this machine (all logins + all data)")
                sub = input("  Choose [a/b/c]: ").strip().lower()
                if sub in ("a", "b"):
                    company = _ask_company(profiles, allow_new=False)
                    if company:
                        argv = ["logout", company] + (["--wipe"] if sub == "b" else [])
                        main(argv)
                elif sub == "c":
                    confirm = input("  Type YES to wipe all logins and scraped data: ").strip()
                    if confirm == "YES":
                        main(["logout", "--all", "--wipe"])
            else:
                print("  [!] Pick a number from 0 to 8.")
        except SystemExit:
            pass
        except KeyboardInterrupt:
            print("\n  (interrupted — returning to menu)")
        except Exception as e:
            print(f"  [error] {e}", file=sys.stderr)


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
    sp.add_argument("--show", action="store_true", help="run with a visible browser window (debug)")
    sp.add_argument("--proxy", default=None,
                    help="override proxy for this run (or 'direct' to bypass)")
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
