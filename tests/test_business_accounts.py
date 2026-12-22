"""Unit tests for work/business (Entra ID) account routing and scraper helpers.

Runnable with either `pytest` or zero-dependency `python -m unittest`.
"""
from __future__ import annotations

import asyncio
import os
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import AsyncMock, patch

from m365_lake import browser as b_mod
from m365_lake import cli
from m365_lake.config import (
    UNPINNED_WORK_SOURCES,
    mask_proxy,
    parse_proxy,
    resolve_proxy,
    save_machine_proxy,
    save_profile,
    surface_url,
)
from m365_lake.scrapers import copilot, onedrive, outlook, outlook_selectors, sharepoint, todo


class BusinessAccountTests(unittest.TestCase):
    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self._prev_home = os.environ.get("M365_LAKE_HOME")
        os.environ["M365_LAKE_HOME"] = self._tmp.name

    def tearDown(self) -> None:
        if self._prev_home is None:
            os.environ.pop("M365_LAKE_HOME", None)
        else:
            os.environ["M365_LAKE_HOME"] = self._prev_home
        self._tmp.cleanup()

    def test_work_vs_personal_urls(self) -> None:
        save_profile("acme", account_type="work")
        save_profile("me", account_type="personal")

        self.assertEqual(surface_url("acme", "outlook"), "https://outlook.office.com/mail/")
        self.assertEqual(surface_url("acme", "onedrive"), "https://www.office.com/launch/onedrive?auth=2")
        self.assertEqual(surface_url("acme", "sharepoint"), "https://www.office.com/launch/sharepoint?auth=2")
        self.assertEqual(surface_url("acme", "teams"), "https://teams.microsoft.com/")
        self.assertEqual(surface_url("acme", "todo"), "https://to-do.office.com/tasks/")
        self.assertEqual(surface_url("acme", "copilot"), "https://m365.cloud.microsoft/chat/")

        self.assertIsNone(surface_url("me", "sharepoint"))
        self.assertEqual(surface_url("me", "todo"), "https://to-do.live.com/tasks/")

    def test_cmd_scrape_work_all_skips_unpinned_stubs(self) -> None:
        save_profile("acme", display_name="Acme Corp", account_type="work")
        st = Path(self._tmp.name) / "profiles" / "acme" / "storage_state.json"
        st.write_text("{}")

        captured: list[str] = []

        async def fake_run(account_id, display, sources, max_items, full, headless, **kwargs):
            captured.extend(sources)
            return []

        with patch.object(cli, "_ensure_server_running", lambda: None), patch.object(
            cli, "_run_sources", fake_run
        ):
            rc = cli.main(["scrape", "acme", "--full"])
            self.assertEqual(rc, 0)
            self.assertIn("sharepoint", captured)
            self.assertIn("teams-channels", captured)
            for stub in UNPINNED_WORK_SOURCES:
                self.assertNotIn(stub, captured)

            captured.clear()
            rc2 = cli.main(["scrape", "acme", "--source", "forms"])
            self.assertEqual(rc2, 0)
            self.assertEqual(captured, ["forms"])

    def test_goto_or_fail_recovers_via_sso_tile(self) -> None:
        page = SimpleNamespace(
            url="https://login.microsoftonline.com/common/oauth2/v2.0/authorize",
            goto=AsyncMock(),
            wait_for_timeout=AsyncMock(),
        )

        async def fake_sso(p):
            p.url = "https://acme-my.sharepoint.com/personal/u/_layouts/15/onedrive.aspx"
            return True

        with patch.object(b_mod, "complete_sso_tile", side_effect=fake_sso):
            asyncio.run(b_mod.goto_or_fail(page, "https://www.office.com/launch/onedrive?auth=2"))
        self.assertIn("sharepoint.com", page.url)

    def test_goto_or_fail_raises_when_sso_tile_fails(self) -> None:
        page = SimpleNamespace(
            url="https://login.microsoftonline.com/common/oauth2/v2.0/authorize",
            goto=AsyncMock(),
            wait_for_timeout=AsyncMock(),
        )
        with patch.object(b_mod, "complete_sso_tile", AsyncMock(return_value=False)):
            with self.assertRaises(b_mod.CookiesExpired):
                asyncio.run(b_mod.goto_or_fail(page, "https://outlook.office.com/mail/"))

    def test_onedrive_work_never_navigates_to_live_com(self) -> None:
        visited: list[str] = []
        page = SimpleNamespace(
            url="https://acme-my.sharepoint.com/personal/alice_acme_com/_layouts/15/onedrive.aspx?view=1",
            wait_for_timeout=AsyncMock(),
        )

        async def fake_goto(url, **kwargs):
            visited.append(url)
            page.url = url

        page.goto = fake_goto
        waits = iter([False, True])

        with patch.object(onedrive, "_click_my_files", AsyncMock(return_value=False)), patch.object(
            onedrive, "_wait_for_list", AsyncMock(side_effect=lambda *a, **kw: next(waits))
        ):
            ok = asyncio.run(onedrive._reach_file_list(page, atype="work"))

        self.assertTrue(ok)
        self.assertTrue(all("live.com" not in u for u in visited))
        self.assertEqual(
            visited,
            ["https://acme-my.sharepoint.com/personal/alice_acme_com/_layouts/15/onedrive.aspx?view=0"],
        )

    def test_outlook_folder_name_variants(self) -> None:
        self.assertEqual(outlook._folder_name("Inbox - 12 items (3 unread)"), "Inbox")
        self.assertEqual(outlook._folder_name("Sent Items - 0 items"), "Sent Items")
        self.assertEqual(outlook._folder_name("Inbox - 4 unread"), "Inbox")
        self.assertEqual(outlook._folder_name("Archive, 25 items"), "Archive")
        self.assertEqual(outlook._folder_name("Boîte de réception - 1 élément (0 non lu)"), "Boîte de réception")
        self.assertEqual(outlook._folder_name("Éléments envoyés - 0 élément"), "Éléments envoyés")
        self.assertEqual(outlook._folder_name("Favorites"), "")
        self.assertEqual(outlook._folder_name("Favoris"), "")
        self.assertIn("favoris", outlook_selectors.FOLDER_SKIP_NAMES)
        self.assertIn("accéder aux groupes", outlook_selectors.FOLDER_SKIP_NAMES)

    def test_french_onedrive_and_todo_localization(self) -> None:
        self.assertIn("personal vault", onedrive.VAULT_NAMES)
        self.assertIn("coffre-fort", onedrive.VAULT_NAMES)
        self.assertTrue(any("Télécharger" in s for s in onedrive.COMMAND_DOWNLOAD))
        self.assertTrue(any("downloadCommand" in s for s in onedrive.COMMAND_DOWNLOAD))

        m = todo._LIST_ARIA_RE.match("Tâches, 3 tâches")
        self.assertIsNotNone(m)
        assert m is not None
        self.assertEqual(m.group("name"), "Tâches")
        self.assertEqual(m.group("count"), "3")
        self.assertIn("ma journée", todo._SMART_LISTS)

    def test_goto_or_fail_retries_http2_protocol_error(self) -> None:
        calls = 0

        async def flaky_goto(url, **kwargs):
            nonlocal calls
            calls += 1
            if calls == 1:
                raise RuntimeError("Page.goto: net::ERR_HTTP2_PROTOCOL_ERROR at https://to-do.live.com/tasks/")
            page.url = url

        page = SimpleNamespace(
            url="about:blank",
            goto=flaky_goto,
            wait_for_timeout=AsyncMock(),
        )
        asyncio.run(b_mod.goto_or_fail(page, "https://to-do.live.com/tasks/"))
        self.assertEqual(calls, 2)
        self.assertEqual(page.url, "https://to-do.live.com/tasks/")

    def test_sharepoint_discover_sites_filters_personal_onedrive(self) -> None:
        class FakePage:
            async def eval_on_selector_all(self, selector, expr):
                return [
                    {
                        "href": "https://acme.sharepoint.com/sites/Engineering/Shared%20Documents",
                        "text": "Engineering",
                    },
                    {
                        "href": "https://acme.sharepoint.com/teams/Ops",
                        "text": "Operations\nPrivate group",
                    },
                    {
                        "href": "https://acme-my.sharepoint.com/personal/alice_acme_com/Documents",
                        "text": "My OneDrive",
                    },
                ]

        sites = asyncio.run(sharepoint._discover_sites(FakePage()))
        self.assertEqual(
            sites,
            [
                {"url": "https://acme.sharepoint.com/sites/Engineering", "name": "Engineering"},
                {"url": "https://acme.sharepoint.com/teams/Ops", "name": "Operations"},
            ],
        )

    def test_copilot_convo_id_regex_supports_work_and_personal(self) -> None:
        m1 = copilot._CONVO_ID_RE.search("/chat/conversation/1234-abcd-5678")
        self.assertIsNotNone(m1)
        assert m1 is not None
        self.assertEqual(m1.group(1), "1234-abcd-5678")

        m2 = copilot._CONVO_ID_RE.search("https://m365.cloud.microsoft/chat/?conversationId=thread_99abc")
        self.assertIsNotNone(m2)
        assert m2 is not None
        self.assertEqual(m2.group(1), "thread_99abc")

    def test_parse_and_resolve_proxy_formats(self) -> None:
        p1 = parse_proxy("http://alice:s3cr3t@1.2.3.4:8080")
        self.assertEqual(p1["server"], "http://1.2.3.4:8080")
        self.assertEqual(p1["username"], "alice")
        self.assertEqual(p1["password"], "s3cr3t")
        self.assertIn("127.0.0.1", p1["bypass"])
        self.assertEqual(mask_proxy(p1), "http://alice:***@1.2.3.4:8080")

        p2 = parse_proxy("5.6.7.8:3128:bob:p:a:s:s")
        self.assertEqual(p2["server"], "http://5.6.7.8:3128")
        self.assertEqual(p2["username"], "bob")
        self.assertEqual(p2["password"], "p:a:s:s")

        p2b = parse_proxy("user_abc-country-US-ssid-123:secretpass:proxy.example.io:17521")
        self.assertEqual(p2b["server"], "http://proxy.example.io:17521")
        self.assertEqual(p2b["username"], "user_abc-country-US-ssid-123")
        self.assertEqual(p2b["password"], "secretpass")

        p3 = parse_proxy("socks5://9.9.9.9:1080")
        self.assertEqual(p3["server"], "socks5://9.9.9.9:1080")
        self.assertNotIn("username", p3)

        save_machine_proxy("10.0.0.1:8888:u1:pw1")
        resolved = resolve_proxy("acme")
        self.assertIsNotNone(resolved)
        assert resolved is not None
        self.assertEqual(resolved["server"], "http://10.0.0.1:8888")
        self.assertIsNone(resolve_proxy("acme", override="direct"))

        rc = cli.main(["proxy", "--clear"])
        self.assertEqual(rc, 0)
        self.assertIsNone(resolve_proxy("acme"))

    def test_logout_clears_storage_state_and_wipes(self) -> None:
        save_profile("acme", account_type="personal")
        st = Path(self._tmp.name) / "profiles" / "acme" / "storage_state.json"
        st.write_text('{"cookies":[1]}')
        self.assertTrue(st.is_file())

        rc = cli.main(["logout", "acme"])
        self.assertEqual(rc, 0)
        self.assertFalse(st.is_file())

        st.write_text('{"cookies":[1]}')
        with patch.object(cli, "cmd_stop", lambda _args: 0):
            rc2 = cli.main(["logout", "--all", "--wipe"])
        self.assertEqual(rc2, 0)
        self.assertFalse(Path(self._tmp.name).exists())

    def test_interactive_menu_full_pull_opens_its_window(self) -> None:
        from unittest.mock import MagicMock

        save_profile("acme", account_type="work")
        st = Path(self._tmp.name) / "profiles" / "acme" / "storage_state.json"
        st.write_text("{}")

        popen = MagicMock(return_value=MagicMock(pid=77))
        # option 3 (Microsoft apps, everything) -> default [acme] -> Enter -> 0 (exit)
        inputs = iter(["3", "", "", "0"])
        with patch("builtins.input", side_effect=lambda _p="": next(inputs)), patch.object(
            cli, "_ensure_server_running", lambda: None
        ), patch.object(cli.subprocess, "Popen", popen):
            rc = cli.main([])  # no subcommand -> defaults to menu
        self.assertEqual(rc, 0)
        if os.name == "nt":
            self.assertEqual(popen.call_args.args[0][3:],
                             ["scrape", "acme", "--source", "microsoft", "--full", "--window"])
        else:
            popen.assert_not_called()

    def _menu_delete(self, answers: list[str]):
        """Drive the menu's option 9 with typed answers; return (reset calls, output)."""
        import contextlib
        import io
        import json as _json
        from unittest.mock import MagicMock

        save_profile("acme", account_type="work")
        st = Path(self._tmp.name) / "profiles" / "acme" / "storage_state.json"
        st.write_text('{"cookies": [{"name": "sid"}]}')
        posted: list[tuple[str, dict]] = []

        def fake_urlopen(req, timeout=None):
            posted.append((req.full_url, _json.loads(req.data)))
            resp = MagicMock()
            resp.__enter__.return_value = resp
            return resp

        inputs = iter(answers)
        out = io.StringIO()
        with patch("builtins.input", side_effect=lambda _p="": next(inputs)), \
             patch.object(cli, "_ensure_server_running", lambda: None), \
             patch.object(cli.urllib.request, "urlopen", fake_urlopen), \
             contextlib.redirect_stdout(out):
            rc = cli.main([])
        self.assertEqual(rc, 0)
        self.assertEqual(st.read_text(), '{"cookies": [{"name": "sid"}]}', "session cookies touched")
        return posted, out.getvalue()

    def test_menu_offers_delete_data_that_keeps_logins(self) -> None:
        _posted, text = self._menu_delete(["0"])
        self.assertIn("9", text)
        self.assertIn("Delete scraped data", text)
        self.assertIn("logins & session cookies not touched", text)

    def test_menu_delete_data_resets_the_company_only(self) -> None:
        # 9 -> default [acme] -> DELETE -> Enter (back to menu) -> 0 (exit)
        posted, text = self._menu_delete(["9", "", "DELETE", "", "0"])
        self.assertEqual([(u.rsplit("/", 1)[-1], b) for u, b in posted],
                         [("reset", {"account_id": "acme"})])
        self.assertIn("Not touched:", text)
        self.assertIn("logins and session cookies - you stay signed in", text)
        self.assertIn("session cookies not touched, no sign-in needed", text)

    def test_menu_delete_data_needs_the_word(self) -> None:
        posted, text = self._menu_delete(["9", "", "yes", "", "0"])
        self.assertEqual(posted, [])
        self.assertIn("nothing deleted", text)


if __name__ == "__main__":
    unittest.main()
