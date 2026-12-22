"""Sign-in status that tells the truth, the after-sign-in check, and 8b's wipe.

- A run sent to the sign-in page records it: the menu says "signed out", the
  rest of the apps behind that sign-in are skipped, and a fresh sign-in or a
  run that reads items again clears it.
- `check` judges the last emails saved (sender, recipients, date, files) and
  refuses to run without a login or under a running Microsoft window.
- Logout + wipe deletes the data even when the server was not running.

Runnable with `pytest` or `python -m unittest`.
"""
from __future__ import annotations

import argparse
import asyncio
import contextlib
import io
import json
import os
import sqlite3
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import MagicMock, patch

from m365_lake import cli, signin
from m365_lake.config import paths, save_profile
from m365_lake.scrapers.base import ScrapeReport
from m365_lake.storage import db


class _Home(unittest.TestCase):
    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self._prev = os.environ.get("M365_LAKE_HOME")
        os.environ["M365_LAKE_HOME"] = self._tmp.name
        save_profile("acme", account_type="work")
        paths().storage_state("acme").write_text("{}")

    def tearDown(self) -> None:
        if self._prev is None:
            os.environ.pop("M365_LAKE_HOME", None)
        else:
            os.environ["M365_LAKE_HOME"] = self._prev
        self._tmp.cleanup()

    def _menu(self, answers):
        inputs = iter(answers)
        out = io.StringIO()
        with patch("builtins.input", side_effect=lambda p="": next(inputs)), \
             patch.object(cli, "_ensure_server_running", lambda: None), \
             patch.object(cli.urllib.request, "urlopen") as urlopen, \
             contextlib.redirect_stdout(out), contextlib.redirect_stderr(io.StringIO()):
            cli.main([])
        return urlopen, out.getvalue()


class _CM:
    """Stands in for BrowserSession / IngestClient in the run loop."""
    def __init__(self, *a, **k):
        pass

    async def __aenter__(self):
        return self

    async def __aexit__(self, *a):
        return False


class SignInStateTests(_Home):
    def test_a_report_sent_to_sign_in_marks_it_and_reading_clears_it(self) -> None:
        self.assertTrue(signin.note_report("acme", "outlook", ["cookies_expired: redirected"], False))
        self.assertEqual(signin.signed_out("acme")["microsoft"]["where"], "outlook")
        self.assertFalse(signin.note_report("acme", "onedrive", [], read_any=False))   # proves nothing
        self.assertIn("microsoft", signin.signed_out("acme"))
        signin.note_report("acme", "onedrive", [], read_any=True)
        self.assertEqual(signin.signed_out("acme"), {})

    def test_salesforce_is_its_own_sign_in(self) -> None:
        signin.note_report("acme", "salesforce", ["salesforce_login_redirect: bounced"], False)
        self.assertEqual(set(signin.signed_out("acme")), {"salesforce"})
        signin.mark_fresh("acme")
        self.assertEqual(signin.signed_out("acme"), {})

    def test_run_skips_the_other_microsoft_apps_once_signed_out(self) -> None:
        called = []

        def app(name, errors=(), items=0):
            async def fn(ctx):
                called.append(name)
                return ScrapeReport(source=name, items_new=items, errors=list(errors))
            return fn

        scrapers = {"outlook": app("outlook", ["cookies_expired: sent to sign in"]),
                    "onedrive": app("onedrive"), "salesforce": app("salesforce", items=3)}
        with patch.object(cli, "BrowserSession", _CM), patch.object(cli, "IngestClient", _CM), \
             patch.dict(cli.SCRAPERS, scrapers), contextlib.redirect_stdout(io.StringIO()) as out:
            reports = asyncio.run(cli._run_sources("acme", "acme", ["outlook", "onedrive", "salesforce"],
                                                   None, False, True))
        self.assertEqual(called, ["outlook", "salesforce"])
        self.assertEqual(reports[1].errors, ["skipped: signed out of microsoft"])
        self.assertIn("Microsoft has signed 'acme' out - skipping the other 1 app(s)", out.getvalue())
        self.assertEqual(set(signin.signed_out("acme")), {"microsoft"})

    def test_menu_says_signed_out_not_logged_in(self) -> None:
        _u, text = self._menu(["0"])
        self.assertIn("● logged in", text)
        signin.mark_signed_out("acme", "microsoft", "outlook")
        cli._write_run("acme", {"status": "finished", "started": "2000-01-01T00:00:00",
                                "ended": cli._now(), "label": "Microsoft apps",
                                "sources": ["outlook"]}, "microsoft")
        _u, text = self._menu(["0"])
        self.assertIn("○ signed out of Microsoft", text)
        self.assertNotIn("● logged in", text)
        self.assertIn("Microsoft apps stopped: signed out", text)

    def test_the_bridge_clears_it(self) -> None:
        from aiohttp.test_utils import TestClient, TestServer
        from m365_lake import ingest_server
        signin.mark_signed_out("acme", "microsoft", "outlook")

        async def send():
            app = ingest_server.build_app(paths().db, paths().blobs)
            try:
                async with TestClient(TestServer(app)) as client:
                    cookie = {"name": "c", "value": "v", "domain": ".office.com", "path": "/"}
                    r = await client.post("/session/import", json={"account_id": "acme", "cookies": [cookie]})
                    return r.status
            finally:
                with contextlib.suppress(Exception):
                    app["db"].close()
        self.assertEqual(asyncio.run(send()), 200)
        self.assertEqual(signin.signed_out("acme"), {})


class CheckTests(_Home):
    def _lake(self, rows) -> None:
        con = sqlite3.connect(paths().db)
        con.executescript(db.SCHEMA)
        for i, (sender, recips, date, meta, files) in enumerate(rows):
            con.execute("INSERT INTO items(account_id,source,item_id,item_type,subject,sender_address,"
                        "recipients_json,received_at,raw_meta_json,scraped_at) VALUES('acme','outlook',?,"
                        "'message',?,?,?,?,?,?)", (f"m{i}", f"Subject {i}", sender, json.dumps(recips), date,
                                                    json.dumps(meta), f"2026-12-22T10:00:{i:02d}"))
            for j, sha in enumerate(files):
                con.execute("INSERT INTO attachments VALUES('acme','outlook',?,?,?,NULL,?,?,NULL)",
                            (f"m{i}", j, f"f{j}.pdf", 1000 if sha else None, sha))
        con.commit()
        con.close()

    def test_complete_emails_pass(self) -> None:
        ok = {"opened": True}
        self._lake([("a@example.com", ["B"], "2026-12-21T10:00:00Z", {**ok, "files_expected": True}, ["s1"]),
                    ("c@example.com", ["D"], "2026-12-21T11:00:00Z", ok, [])])
        with contextlib.redirect_stdout(io.StringIO()) as out:
            self.assertTrue(cli._check_ten("acme", 2))
        self.assertIn("1 of 1 emails marked \"has attachments\" got their files", out.getvalue())

    def test_files_by_name_only_fail(self) -> None:
        self._lake([("a@example.com", ["B"], "2026-12-21T10:00:00Z",
                     {"opened": True, "files_expected": True}, [None])])
        with contextlib.redirect_stdout(io.StringIO()) as out:
            self.assertFalse(cli._check_ten("acme", 1))
        self.assertIn("1 saved by name only", out.getvalue())

    def test_missing_senders_fail(self) -> None:
        self._lake([(None, [], "2026-12-21T10:00:00Z", {"opened": True}, [])] * 1)
        with contextlib.redirect_stdout(io.StringIO()):
            self.assertFalse(cli._check_ten("acme", 1))

    def test_refuses_without_a_login_or_under_a_window(self) -> None:
        with contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()):
            self.assertEqual(cli.main(["check", "nobody"]), 2)
            proc = subprocess.Popen([sys.executable, "-c", "import time; time.sleep(60)"])
            self.addCleanup(proc.kill)
            cli._write_run("acme", {"status": "running", "pid": proc.pid}, "microsoft")
            self.assertEqual(cli.main(["check", "acme"]), 3)

    def test_menu_c_runs_the_check(self) -> None:
        with patch.object(cli, "cmd_check", MagicMock(return_value=0)) as check:
            self._menu(["c", "", "", "0"])
        self.assertEqual(check.call_args.args[0].company, "acme")


class WipeTests(_Home):
    def test_wipe_deletes_the_data_without_a_running_server(self) -> None:
        with patch.object(cli, "_ensure_server_running", MagicMock()) as start, \
             patch.object(cli.urllib.request, "urlopen") as urlopen, \
             contextlib.redirect_stdout(io.StringIO()):
            self.assertEqual(cli.main(["logout", "acme", "--wipe"]), 0)
        start.assert_called_once()
        self.assertTrue(urlopen.call_args.args[0].full_url.endswith("/reset"))
        self.assertFalse(paths().profile("acme").exists())

    def test_a_failed_wipe_says_so(self) -> None:
        with patch.object(cli, "_ensure_server_running", lambda: None), \
             patch.object(cli.urllib.request, "urlopen", side_effect=OSError("refused")), \
             contextlib.redirect_stdout(io.StringIO()) as out, contextlib.redirect_stderr(io.StringIO()):
            self.assertNotEqual(cli.main(["logout", "acme", "--wipe"]), 0)
        self.assertIn("was NOT deleted", out.getvalue())
        self.assertNotIn("wiped profile", out.getvalue())

    def test_menu_8b_asks_first(self) -> None:
        urlopen, text = self._menu(["8", "b", "", "nope", "", "0"])
        urlopen.assert_not_called()
        self.assertTrue(paths().storage_state("acme").is_file())
        self.assertIn("nothing deleted", text)
        urlopen, _t = self._menu(["8", "b", "", "DELETE", "", "0"])
        self.assertTrue(urlopen.called)
        self.assertFalse(paths().storage_state("acme").is_file())


if __name__ == "__main__":
    unittest.main()
