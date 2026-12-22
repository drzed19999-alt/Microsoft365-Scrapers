"""Salesforce in its own window, beside the other scrapes.

Covers what makes running two scrapes at once safe: a run writes back only the
cookies it changed (so a long run cannot undo a newer sign-in), no second
Salesforce run starts while one is going, and the menu starts the window,
shows its state and refuses to delete data under it.

Runnable with `pytest` or `python -m unittest`.
"""
from __future__ import annotations

import asyncio
import contextlib
import io
import json
import os
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import MagicMock, patch

from m365_lake import browser as b_mod
from m365_lake import cli
from m365_lake.config import paths, save_profile
from m365_lake.scrapers.base import ScrapeReport


def _c(name, value, domain=".example.com"):
    return {"name": name, "value": value, "domain": domain, "path": "/", "expires": -1,
            "httpOnly": False, "secure": True, "sameSite": "Lax"}


class MergeTests(unittest.TestCase):
    def test_newer_sign_in_survives_a_long_run(self) -> None:
        base = {"cookies": [_c("ms", "old", ".microsoft.com"), _c("sid", "1", ".salesforce.com")]}
        ours = {"cookies": [_c("ms", "old", ".microsoft.com"), _c("sid", "2", ".salesforce.com")]}
        theirs = {"cookies": [_c("ms", "NEW", ".microsoft.com"), _c("sid", "1", ".salesforce.com"),
                              _c("bridge", "x", ".office.com")]}
        got = {c["name"]: c["value"] for c in b_mod.merge_storage_state(base, ours, theirs)["cookies"]}
        self.assertEqual(got, {"ms": "NEW", "sid": "2", "bridge": "x"})

    def test_drop_applies_only_if_untouched_since(self) -> None:
        base = {"cookies": [_c("a", "1"), _c("b", "1")]}
        ours = {"cookies": []}
        theirs = {"cookies": [_c("a", "1"), _c("b", "CHANGED")]}
        got = {c["name"]: c["value"] for c in b_mod.merge_storage_state(base, ours, theirs)["cookies"]}
        self.assertEqual(got, {"b": "CHANGED"})

    def test_origins_merge_the_same_way(self) -> None:
        o = lambda origin, v: {"origin": origin, "localStorage": [{"name": "k", "value": v}]}  # noqa: E731
        got = b_mod.merge_storage_state({"origins": [o("https://a", "1")]},
                                        {"origins": [o("https://a", "2")]},
                                        {"origins": [o("https://a", "1"), o("https://b", "9")]})
        self.assertEqual(sorted((x["origin"], x["localStorage"][0]["value"]) for x in got["origins"]),
                         [("https://a", "2"), ("https://b", "9")])


class SessionSaveTests(unittest.TestCase):
    """A real browser: a cookie rewritten on disk mid-run is not put back on exit."""

    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self._prev = os.environ.get("M365_LAKE_HOME")
        os.environ["M365_LAKE_HOME"] = self._tmp.name

    def tearDown(self) -> None:
        if self._prev is None:
            os.environ.pop("M365_LAKE_HOME", None)
        else:
            os.environ["M365_LAKE_HOME"] = self._prev
        self._tmp.cleanup()

    def test_session_writes_back_only_its_changes(self) -> None:
        state = paths().storage_state("acme")
        state.parent.mkdir(parents=True, exist_ok=True)
        state.write_text(json.dumps({"cookies": [_c("ms", "old"), _c("sid", "1")], "origins": []}))

        async def run():
            async with b_mod.BrowserSession("acme", headless=True) as s:
                # Meanwhile the Edge extension sends a fresh sign-in.
                state.write_text(json.dumps({"cookies": [_c("ms", "NEW"), _c("sid", "1"),
                                                         _c("bridge", "x")], "origins": []}))
                await s.context.add_cookies([{**_c("sid", "2"), "expires": -1}])

        asyncio.run(run())
        got = {c["name"]: c["value"] for c in json.loads(state.read_text())["cookies"]}
        self.assertEqual(got, {"ms": "NEW", "sid": "2", "bridge": "x"})
        self.assertEqual([p.name for p in state.parent.glob("*.tmp")], [])


class _Home(unittest.TestCase):
    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self._prev = os.environ.get("M365_LAKE_HOME")
        os.environ["M365_LAKE_HOME"] = self._tmp.name
        save_profile("acme", account_type="work")
        st = Path(self._tmp.name) / "profiles" / "acme" / "storage_state.json"
        st.write_text("{}")

    def tearDown(self) -> None:
        if self._prev is None:
            os.environ.pop("M365_LAKE_HOME", None)
        else:
            os.environ["M365_LAKE_HOME"] = self._prev
        self._tmp.cleanup()

    def _other_python(self) -> int:
        """A live Python process that is not this one - another window's scraper."""
        proc = subprocess.Popen([sys.executable, "-c", "import time; time.sleep(60)"])
        self.addCleanup(proc.kill)
        return proc.pid

    def _dead_pid(self) -> int:
        proc = subprocess.Popen([sys.executable, "-c", "pass"])
        proc.wait()
        return proc.pid


class LiveRunTests(_Home):
    def test_pid_alive(self) -> None:
        self.assertTrue(cli._pid_alive(os.getpid()))
        self.assertTrue(cli._pid_alive(self._other_python()))
        self.assertFalse(cli._pid_alive(self._dead_pid()))
        self.assertFalse(cli._pid_alive(None))

    def test_live_run(self) -> None:
        cli._write_run("acme", {"status": "running", "pid": self._other_python()})
        self.assertIsNotNone(cli._live_run("acme"))
        cli._write_run("acme", {"status": "running", "pid": self._dead_pid()})
        self.assertIsNone(cli._live_run("acme"))
        cli._write_run("acme", {"status": "finished", "pid": self._other_python()})
        self.assertIsNone(cli._live_run("acme"))

    def test_window_scraper_does_not_mistake_its_launcher(self) -> None:
        # The menu records the pid it started: in a venv, the scraper's parent.
        cli._write_run("acme", {"status": "starting", "pid": os.getppid(), "window": True})
        self.assertIsNone(cli._live_run("acme"))


class ScrapeGuardTests(_Home):
    def _scrape(self, source: str, reports=None, boom=None):
        seen = {}

        async def fake_run(account_id, display, sources, max_items, full, **kw):
            seen["sources"] = list(sources)
            seen["during"] = cli._read_run("acme")
            done = []
            for src in sources:
                kw["on_source"](src, done)
                if src == "onedrive":
                    seen["ms_during"] = cli._read_run("acme", "microsoft")
                done.append(ScrapeReport(source=src))
            if boom:
                raise boom
            return reports or []

        with patch.object(cli, "_ensure_server_running", lambda: None), \
             patch.object(cli, "_run_sources", fake_run), \
             contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()):
            rc = cli.main(["scrape", "acme", "--source", source])
        return rc, seen

    def test_no_second_salesforce_run(self) -> None:
        cli._write_run("acme", {"status": "running", "pid": self._other_python(), "window": True})
        rc, seen = self._scrape("salesforce")
        self.assertEqual(rc, 3)
        self.assertNotIn("sources", seen)

    def test_full_pull_leaves_salesforce_to_its_window(self) -> None:
        cli._write_run("acme", {"status": "running", "pid": self._other_python(), "window": True})
        _rc, seen = self._scrape("all")
        self.assertIn("outlook", seen["sources"])
        self.assertNotIn("salesforce", seen["sources"])

    def test_run_file_while_running_and_after(self) -> None:
        rep = ScrapeReport(source="salesforce")
        rep.items_new, rep.attachments = 3, 2
        rc, seen = self._scrape("salesforce", reports=[rep])
        self.assertEqual(rc, 0)
        self.assertEqual((seen["during"]["status"], seen["during"]["pid"]), ("running", os.getpid()))
        done = cli._read_run("acme")
        self.assertEqual(done["status"], "finished")
        self.assertEqual(done["result"], {"new": 3, "updated": 0, "files": 2, "errors": 0})

    def test_microsoft_is_every_app_but_salesforce(self) -> None:
        rep = ScrapeReport(source="outlook")
        rep.items_new, rep.attachments = 40, 5
        _rc, seen = self._scrape("microsoft", reports=[rep])
        self.assertIn("outlook", seen["sources"])
        self.assertNotIn("salesforce", seen["sources"])
        self.assertIsNone(cli._read_run("acme", "salesforce"))
        mid = seen["ms_during"]
        self.assertEqual((mid["status"], mid["label"], mid["now"]), ("running", "Microsoft apps", "onedrive"))
        self.assertEqual(mid["done"], seen["sources"][:seen["sources"].index("onedrive")])
        done = cli._read_run("acme", "microsoft")
        self.assertEqual(done["status"], "finished")
        self.assertEqual((done["result"]["new"], done["result"]["files"]), (40, 5))

    def test_no_second_microsoft_run(self) -> None:
        cli._write_run("acme", {"status": "running", "pid": self._other_python(), "window": True,
                                "label": "Microsoft apps"}, "microsoft")
        rc, seen = self._scrape("outlook")
        self.assertEqual(rc, 3)
        self.assertNotIn("sources", seen)
        _rc, seen = self._scrape("all")
        self.assertEqual(seen["sources"], ["salesforce"])

    def test_lists_done_is_remembered_by_the_next_run(self) -> None:
        async def lists_read(account_id, display, sources, max_items, full, **kw):
            kw["on_progress"]("lists_done")
            return []

        with patch.object(cli, "_ensure_server_running", lambda: None), \
             patch.object(cli, "_run_sources", lists_read), \
             contextlib.redirect_stdout(io.StringIO()):
            cli.main(["scrape", "acme", "--source", "salesforce", "--deep"])
        first = cli._read_run("acme")["lists_done_at"]
        self.assertTrue(first)
        self._scrape("salesforce")                     # a records-only run reads no lists
        self.assertEqual(cli._read_run("acme")["lists_done_at"], first)

    def test_reset_clears_run_history_but_not_under_a_window(self) -> None:
        cli._write_run("acme", {"status": "running", "pid": self._other_python()})
        with patch.object(cli, "_ensure_server_running", lambda: None), \
             patch.object(cli.urllib.request, "urlopen") as urlopen, \
             contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()):
            self.assertEqual(cli.main(["reset", "acme", "--yes"]), 3)
            urlopen.assert_not_called()
            cli._write_run("acme", {"status": "finished", "lists_done_at": cli._now()})
            cli._write_run("acme", {"status": "finished"}, "microsoft")
            self.assertEqual(cli.main(["reset", "acme", "--yes"]), 0)
        self.assertIsNone(cli._read_run("acme"))
        self.assertIsNone(cli._read_run("acme", "microsoft"))

    def test_run_file_says_stopped_on_a_crash(self) -> None:
        with self.assertRaises(RuntimeError):
            self._scrape("salesforce", boom=RuntimeError("x"))
        self.assertEqual(cli._read_run("acme")["status"], "stopped")


class ListsDoneTests(unittest.TestCase):
    """The real Salesforce scrape says "lists_done" only after a full list pass."""

    def _run(self, **ctx_kw) -> list[str]:
        from m365_lake.scrapers import salesforce as sf
        from types import SimpleNamespace
        from unittest.mock import AsyncMock

        landing = "https://acme.lightning.force.com/lightning/page/home"

        class Page:
            url = ""

            async def goto(self, url, **kw):
                self.url = url

            async def wait_for_timeout(self, ms):
                pass

            async def close(self):
                pass

        said: list[str] = []

        async def new_page():
            return Page()

        ctx = SimpleNamespace(account_id="acme", display_name="acme", full=False, max_items=None,
                              deep=True, deep_only=False, deep_objects=(), deep_match="",
                              deep_follow=True, on_progress=said.append,
                              ingest=SimpleNamespace(seen_ids=AsyncMock(return_value=set())),
                              browser=SimpleNamespace(new_page=new_page))
        for k, v in ctx_kw.items():
            setattr(ctx, k, v)
        with patch.object(sf, "salesforce_landings", lambda _a: [landing]), \
             patch.object(sf, "_org_tabs", AsyncMock(return_value=(["Account", "Contact"], {}, {}))), \
             patch.object(sf, "_extract_object", AsyncMock(return_value=1)), \
             patch.object(sf, "_deep_pass", AsyncMock()), \
             contextlib.redirect_stdout(io.StringIO()):
            asyncio.run(sf.scrape(ctx))
        return said

    def test_full_list_pass(self) -> None:
        self.assertEqual(self._run(), ["lists_done"])

    def test_not_with_a_cap_or_when_lists_are_skipped(self) -> None:
        self.assertEqual(self._run(max_items=10), [])
        self.assertEqual(self._run(deep_only=True), [])


class WindowTests(_Home):
    def test_window_waits_for_enter_even_after_ctrl_c(self) -> None:
        prompts = []

        def stop(_args):
            raise KeyboardInterrupt

        with patch.object(cli, "_scrape", stop), \
             patch("builtins.input", side_effect=lambda p="": prompts.append(p) or ""), \
             contextlib.redirect_stdout(io.StringIO()):
            rc = cli.main(["scrape", "acme", "--source", "salesforce", "--deep", "--window"])
        self.assertEqual(rc, 130)
        self.assertEqual(len(prompts), 1)
        self.assertIn("press Enter to close this window", prompts[0])


class MenuTests(_Home):
    def _menu(self, answers):
        inputs = iter(answers)
        out = io.StringIO()
        popen = MagicMock(return_value=MagicMock(pid=4242))
        self.prompts = []
        with patch("builtins.input", side_effect=lambda p="": self.prompts.append(p) or next(inputs)), \
             patch.object(cli, "_ensure_server_running", lambda: None), \
             patch.object(cli.subprocess, "Popen", popen), \
             patch.object(cli.urllib.request, "urlopen") as urlopen, \
             contextlib.redirect_stdout(out):
            cli.main([])
        return popen, urlopen, out.getvalue()

    @unittest.skipUnless(os.name == "nt", "a console window of its own is Windows-only")
    def test_s_starts_salesforce_in_its_own_window(self) -> None:
        popen, _u, text = self._menu(["s", "", "", "", "0"])     # s -> [acme] -> [a] -> Enter -> 0
        cmd = popen.call_args.args[0]
        self.assertEqual(cmd[:3], [sys.executable, "-m", "m365_lake"])
        self.assertEqual(cmd[3:], ["scrape", "acme", "--source", "salesforce", "--deep", "--window"])
        self.assertEqual(popen.call_args.kwargs["creationflags"], subprocess.CREATE_NEW_CONSOLE)
        self.assertEqual(cli._read_run("acme")["pid"], 4242)
        self.assertIn("s  Salesforce", text)
        self.assertIn("Salesforce started in its own window", text)
        self.assertIn("This menu stays free", text)

    @unittest.skipUnless(os.name == "nt", "a console window of its own is Windows-only")
    def test_quick_test_is_ten_records(self) -> None:
        popen, _u, _t = self._menu(["s", "", "c", "", "0"])
        self.assertEqual(popen.call_args.args[0][-2:], ["--max-items", "10"])

    def _lake_with(self, opened: int, total: int) -> None:
        """A lake holding `total` Salesforce records, `opened` of them opened."""
        import sqlite3
        from m365_lake.storage import db
        con = sqlite3.connect(paths().db)
        con.executescript(db.SCHEMA)
        for i in range(total):
            meta = {"deep": True} if i < opened else {}
            con.execute("INSERT INTO items(account_id,source,item_id,folder_id,item_type,subject,"
                        "raw_meta_json,scraped_at) VALUES('acme','salesforce',?,'Account','Account',"
                        "'x',?,'x')", (f"001{i:015d}", json.dumps(meta)))
        con.execute("INSERT INTO items(account_id,source,item_id,folder_id,item_type,subject,"
                    "raw_meta_json,scraped_at) VALUES('acme','outlook','m1','Inbox','mail','x','{}','x')")
        con.commit()
        con.close()

    @unittest.skipUnless(os.name == "nt", "a console window of its own is Windows-only")
    def test_after_a_stop_enter_carries_on_with_the_records(self) -> None:
        self._lake_with(opened=3, total=10)
        cli._write_run("acme", {"status": "running", "pid": self._dead_pid(), "window": True,
                                "started": cli._now(), "lists_done_at": cli._now()})
        popen, _u, text = self._menu(["s", "", "", "", "0"])      # s -> [acme] -> [b] -> Enter -> 0
        self.assertEqual(popen.call_args.args[0][3:],
                         ["scrape", "acme", "--source", "salesforce", "--deep", "--deep-only",
                          "--window"])
        self.assertIn("Choose [a/b/c] [b]", "".join(self.prompts))
        self.assertIn("7 of 10 records left", text)

    @unittest.skipUnless(os.name == "nt", "a console window of its own is Windows-only")
    def test_lists_never_read_in_full_means_everything(self) -> None:
        self._lake_with(opened=3, total=10)                    # e.g. after a 10-record test
        cli._write_run("acme", {"status": "finished", "pid": 1, "ended": cli._now()})
        popen, _u, _t = self._menu(["s", "", "", "", "0"])
        self.assertNotIn("--deep-only", popen.call_args.args[0])
        self.assertIn("Choose [a/b/c] [a]", "".join(self.prompts))

    @unittest.skipUnless(os.name == "nt", "a console window of its own is Windows-only")
    def test_carry_on_with_nothing_saved_reads_the_lists(self) -> None:
        popen, _u, text = self._menu(["s", "", "b", "", "0"])
        self.assertNotIn("--deep-only", popen.call_args.args[0])
        self.assertIn("reading the lists first", text)

    @unittest.skipUnless(os.name == "nt", "a console window of its own is Windows-only")
    def test_3_starts_over_only_when_asked(self) -> None:
        self._lake_with(opened=0, total=0)                     # one Outlook message saved
        popen, _u, text = self._menu(["3", "", "", "", "0"])     # [y/N] -> Enter = no
        popen.assert_not_called()
        self.assertIn("all 1 saved Microsoft items again", text)
        self.assertIn("use 4", text)
        popen, _u, _t = self._menu(["3", "", "y", "", "0"])
        self.assertIn("--full", popen.call_args.args[0])

    def test_labels_say_which_carries_on(self) -> None:
        _p, _u, text = self._menu(["0"])
        self.assertIn("3  Microsoft apps, start over", text)
        self.assertIn("4  Microsoft apps, carry on", text)
        cli._write_run("acme", {"status": "stopped", "ended": cli._now(), "label": "Microsoft apps",
                                "sources": ["outlook"]}, "microsoft")
        _p, _u, text = self._menu(["0"])
        self.assertIn("4 carries on", text)

    @unittest.skipUnless(os.name == "nt", "a console window of its own is Windows-only")
    def test_3_and_5_open_microsoft_windows(self) -> None:
        popen, _u, text = self._menu(["4", "", "", "0"])
        self.assertEqual(popen.call_args.args[0][3:],
                         ["scrape", "acme", "--source", "microsoft", "--window"])
        run = cli._read_run("acme", "microsoft")
        self.assertEqual((run["status"], run["label"], run["pid"]), ("starting", "Microsoft apps", 4242))
        self.assertIn("Microsoft apps started in its own window", text)

        cli._run_file("acme", "microsoft").unlink()
        popen, _u, _t = self._menu(["5", "", "onedrive", "", "", "0"])
        self.assertEqual(popen.call_args.args[0][3:],
                         ["scrape", "acme", "--source", "onedrive", "--window"])
        self.assertEqual(cli._read_run("acme", "microsoft")["label"], "OneDrive")

    def test_menu_shows_both_windows(self) -> None:
        cli._write_run("acme", {"status": "running", "pid": self._other_python(), "window": True,
                                "started": cli._now(), "label": "Microsoft apps",
                                "sources": ["outlook", "onedrive", "teams-chat"],
                                "now": "onedrive", "done": ["outlook"]}, "microsoft")
        cli._write_run("acme", {"status": "running", "pid": self._other_python(), "window": True,
                                "started": cli._now(), "label": "Salesforce"})
        _p, _u, text = self._menu(["0"])
        self.assertIn("● Microsoft apps running in its own window", text)
        self.assertIn("on OneDrive (2 of 3)", text)
        self.assertIn("● Salesforce running in its own window", text)
        self.assertIn("updates by itself while a window runs", self.prompts[0])

    def test_delete_waits_for_a_microsoft_window(self) -> None:
        cli._write_run("acme", {"status": "running", "pid": self._other_python(), "window": True,
                                "label": "Microsoft apps"}, "microsoft")
        _p, urlopen, text = self._menu(["9", "", "", "0"])
        urlopen.assert_not_called()
        self.assertIn("Microsoft apps running in a window of its own", text)

    def test_menu_shows_the_window_state(self) -> None:
        cli._write_run("acme", {"status": "running", "pid": self._other_python(), "window": True,
                                "started": cli._now()})
        _p, _u, text = self._menu(["0"])
        self.assertIn("● Salesforce running in its own window", text)

        cli._write_run("acme", {"status": "running", "pid": self._dead_pid(), "window": True,
                                "started": cli._now()})
        _p, _u, text = self._menu(["0"])
        self.assertIn("Salesforce stopped before finishing", text)

        cli._write_run("acme", {"status": "finished", "pid": 1, "ended": cli._now(),
                                "result": {"new": 5, "files": 2, "errors": 0}})
        _p, _u, text = self._menu(["0"])
        self.assertIn("✓ Salesforce finished", text)
        self.assertIn("new=5 files=2 errors=0", text)

    def test_while_running_no_second_window_and_no_delete(self) -> None:
        cli._write_run("acme", {"status": "running", "pid": self._other_python(), "window": True,
                                "started": cli._now()})
        popen, urlopen, text = self._menu(["s", "", "", "9", "", "", "0"])
        popen.assert_not_called()
        urlopen.assert_not_called()
        self.assertIn("already running in its own window", text)
        self.assertIn("Nothing deleted", text)

    @unittest.skipUnless(os.name == "nt", "the console key reader is Windows-only")
    def test_prompt_redraws_when_a_window_moves_on(self) -> None:
        import msvcrt
        states = iter(["on Outlook", "on Outlook", "on OneDrive"])
        with patch.object(cli, "_live_console", lambda: True), patch.object(cli, "_REFRESH_S", 0.01), \
             patch.object(msvcrt, "kbhit", lambda: False), contextlib.redirect_stdout(io.StringIO()):
            self.assertIsNone(cli._read_choice("> ", lambda: next(states)))

    @unittest.skipUnless(os.name == "nt", "the console key reader is Windows-only")
    def test_prompt_takes_typed_keys(self) -> None:
        import msvcrt
        keys = iter(["x", "\x08", "3", "\r"])
        with patch.object(cli, "_live_console", lambda: True), \
             patch.object(msvcrt, "kbhit", lambda: True), \
             patch.object(msvcrt, "getwch", lambda: next(keys)), contextlib.redirect_stdout(io.StringIO()):
            self.assertEqual(cli._read_choice("> ", lambda: "same"), "3")

    def test_enter_alone_redraws(self) -> None:
        _p, _u, text = self._menu(["", "0"])
        self.assertEqual(text.count("SIGN IN"), 2)


if __name__ == "__main__":
    unittest.main()
