"""Salesforce: reading the org's tabs, following related links, keeping file ids.

None of this can reach a real org from a test, so each piece is held to the
shape it was pinned against: the tab script runs in a real browser over a page
built like Lightning's (nav items behind shadow roots), the link follower reads
a real lake file, and a followed record goes through _scrape_record on a page
double that answers its scripts.

Runnable with `pytest` or `python -m unittest`.
"""
from __future__ import annotations

import asyncio
import json
import sqlite3
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import AsyncMock, patch

from m365_lake.scrapers import salesforce as sf
from m365_lake.scrapers.base import ScrapeReport
from m365_lake.storage import db

ORG = "https://acme.lightning.force.com"


def _lake(tmp: str, items: list[tuple[str, str, dict]], folders=("Account",)) -> Path:
    path = Path(tmp) / "lake.db"
    con = sqlite3.connect(path)
    con.executescript(db.SCHEMA)
    for item_id, folder, meta in items:
        con.execute(
            "INSERT INTO items(account_id,source,item_id,folder_id,item_type,subject,"
            "raw_meta_json,scraped_at) VALUES('acme','salesforce',?,?,?,?,?,'x')",
            (item_id, folder, folder, item_id, json.dumps(meta)))
    for f in folders:
        con.execute("INSERT INTO folders(account_id,source,folder_id,name,full_path,status) "
                    "VALUES('acme','salesforce',?,?,?,'active')", (f, f, f))
    con.commit()
    con.close()
    return path


def _row(name: str, href: str) -> dict:
    return {"name": name, "url": ORG + href}


PARENT = {
    "object": "Account", "deep": True,
    "related": [
        {"name": "Related Contacts", "rows": [
            _row("Saved Contact", "/lightning/r/Contact/003AAAAAAAAAAAAAAA/view"),
            _row("New Contact", "/lightning/r/003BBBBBBBBBBBBBBB/view"),
            _row("New Contact again", "/lightning/r/003BBBBBBBBBBBBBBB/view")]},
        {"name": "Users in Assigned Territories", "rows": [
            _row("Brittany Sharp", "/lightning/r/User/005CCCCCCCCCCCCCCC/view")]},
        {"name": "Notes & Attachments", "rows": [
            _row("Phx Portal Form", "/lightning/r/ContentDocument/069DDDDDDDDDDDDDDD/view"),
            _row("Bare file id", "/lightning/r/069EEEEEEEEEEEEEEE/view")]},
    ],
}


class LinkedRecordsTests(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp = tempfile.mkdtemp()

    def _with_lake(self, items, folders=("Account",)):
        path = _lake(self.tmp, items, folders)
        return patch.object(sf, "paths", lambda: SimpleNamespace(db=path))

    def test_follows_unsaved_records_not_files_saved_or_repeats(self) -> None:
        items = [("001P", "Account", PARENT),
                 ("003AAAAAAAAAAAAAAA", "Contact", {"object": "Contact", "deep": True})]
        with self._with_lake(items):
            refs = sf._linked_records("acme")
        got = {r[0]: r for r in refs}
        self.assertEqual(set(got), {"003BBBBBBBBBBBBBBB", "005CCCCCCCCCCCCCCC"})
        self.assertEqual(got["005CCCCCCCCCCCCCCC"][1:4],
                         ("Brittany Sharp", "User", "/lightning/r/User/005CCCCCCCCCCCCCCC/view"))
        # no object in the link: left blank, read from the page once it opens
        self.assertEqual(got["003BBBBBBBBBBBBBBB"][2], "")
        self.assertEqual(got["003BBBBBBBBBBBBBBB"][4], {"followed_from": "001P"})

    def test_list_only_records_and_other_parents_are_not_followed(self) -> None:
        shallow = dict(PARENT, deep=False)
        items = [("001P", "Account", shallow), ("001Q", "Account", PARENT)]
        with self._with_lake(items):
            self.assertEqual(sf._linked_records("acme", only={"001P"}), [])
            self.assertEqual(len(sf._linked_records("acme", only={"001Q"})), 3)
            self.assertEqual(sf._linked_records("acme", parent_objects=("contact",)), [])

    def test_existing_folders(self) -> None:
        with self._with_lake([], folders=("Account", "Contact")):
            self.assertEqual(sf._existing_folders("acme"), {"Account", "Contact"})


class FollowRoundsTests(unittest.TestCase):
    """The follower stops when nothing is left, skips failures, and caps a spot check."""

    def _run(self, batches, only=None, max_items=None):
        calls = []

        def linked(account_id, only_, parents):
            return batches.pop(0) if batches else []

        async def run(page, ctx, origin, fh, refs, report, what, folders, **kw):
            calls.append([r[0] for r in refs])
            return [r[0] for r in refs if not r[0].startswith("bad")]

        ctx = SimpleNamespace(account_id="acme", max_items=max_items)
        with patch.object(sf, "_linked_records", linked), \
             patch.object(sf, "_run_records", run), \
             patch.object(sf.ui, "step") as step, patch.object(sf.ui, "ok"), \
             patch.object(sf.ui, "info"):
            asyncio.run(sf._follow_links(None, ctx, ORG, "", ScrapeReport(source="salesforce"),
                                         set(), only, ()))
        self.steps = [c.args[1] for c in step.call_args_list]
        return calls

    @staticmethod
    def _refs(*ids):
        return [(i, i, "User", f"/lightning/r/{i}/view", {}) for i in ids]

    def test_rounds_until_nothing_new(self) -> None:
        calls = self._run([self._refs("a", "b"), self._refs("c"), []])
        self.assertEqual(calls, [["a", "b"], ["c"]])

    def test_a_failed_record_is_not_retried_in_the_same_run(self) -> None:
        calls = self._run([self._refs("bad1", "a"), self._refs("bad1", "c")])
        self.assertEqual(calls, [["bad1", "a"], ["c"]])

    def test_spot_check_follows_one_hop(self) -> None:
        calls = self._run([self._refs("a"), self._refs("b")], only={"001P"})
        self.assertEqual(calls, [["a"]])

    def test_log_names_object_less_links_by_id_prefix(self) -> None:
        refs = [(i, i, "", f"/lightning/r/{i}/view", {})
                for i in ("005AAAAAAAAAAAAAAA", "005BBBBBBBBBBBBBBB", "00UCCCCCCCCCCCCCCC")]
        self._run([refs])
        self.assertIn("(User 2, Event 1)", self.steps[0])

    def test_max_items_caps_each_round(self) -> None:
        calls = self._run([self._refs("a", "b", "c")], max_items=2)
        self.assertEqual(calls[0], ["a", "b"])


class FakeRecordPage:
    """Answers _scrape_record's scripts the way a loaded record page does."""

    def __init__(self, final_url: str, data: dict, layout: int = 1):
        self.url = ""
        self._final = final_url
        self._data = data
        self._layout = layout
        self.layout_polls = 0
        self.context = SimpleNamespace(request=SimpleNamespace(get=AsyncMock()))

    async def goto(self, url, **kw):
        self.url = self._final          # Lightning rewrites to /r/<Object>/<id>/view

    async def wait_for_timeout(self, ms):
        pass

    async def evaluate(self, script, *args):
        if script is sf._LAYOUT_COUNT_JS:
            self.layout_polls += 1
            return self._layout
        if script is sf._ARTICLE_COUNT_JS:
            return 0
        if script is sf._RECORD_JS:
            return self._data
        return None


class FollowedRecordTests(unittest.TestCase):
    def test_object_comes_from_the_page_and_gets_its_own_folder(self) -> None:
        page = FakeRecordPage(f"{ORG}/lightning/r/User/005CCCCCCCCCCCCCCC/view", {
            "sections": [{"title": "About", "fields": [["Name", "Brittany Sharp"],
                                                        ["Email", "b@example.invalid"]]}],
            "lists": [], "docs": []})
        ingest = SimpleNamespace(post_item=AsyncMock(), post_folder=AsyncMock())
        ctx = SimpleNamespace(account_id="acme", display_name="acme", ingest=ingest)
        folders = {"Account"}
        rec = ("005CCCCCCCCCCCCCCC", "Brittany Sharp", "",
               "/lightning/r/005CCCCCCCCCCCCCCC/view", {"followed_from": "001P"})
        asyncio.run(sf._scrape_record(page, ctx, ORG, "", rec,
                                      ScrapeReport(source="salesforce"), folders))

        folder = ingest.post_folder.await_args.args[0]
        self.assertEqual((folder["folder_id"], folder["full_path"]), ("User", "90 User"))
        self.assertIn("User", folders)
        item = ingest.post_item.await_args.args[0]
        self.assertEqual((item["folder_id"], item["subject"]), ("User", "Brittany Sharp"))
        meta = item["raw_meta"]
        self.assertEqual(meta["object"], "User")
        self.assertEqual(meta["followed_from"], "001P")
        self.assertTrue(meta["deep"])
        self.assertEqual(meta["fields"]["Email"], "b@example.invalid")

        # a second User does not post the folder again
        asyncio.run(sf._scrape_record(page, ctx, ORG, "", rec,
                                      ScrapeReport(source="salesforce"), folders))
        self.assertEqual(ingest.post_folder.await_count, 1)


class UnreadLayoutTests(unittest.TestCase):
    """User and Event pages have no field layout: flag them, and stop waiting 16s."""

    def test_flagged_warned_once_and_waits_less_after_three(self) -> None:
        ingest = SimpleNamespace(post_item=AsyncMock(), post_folder=AsyncMock())
        ctx = SimpleNamespace(account_id="acme", display_name="acme", ingest=ingest)
        misses: dict = {}
        polls = []
        with patch.object(sf.ui, "warn") as warn:
            for n in range(5):
                rid = f"005{n:015d}"
                page = FakeRecordPage(f"{ORG}/lightning/r/User/{rid}/view",
                                      {"sections": [], "lists": [], "docs": []}, layout=0)
                asyncio.run(sf._scrape_record(page, ctx, ORG, "", (rid, "U", "", f"/lightning/r/{rid}/view", {}),
                                              ScrapeReport(source="salesforce"), {"User"}, misses))
                polls.append(page.layout_polls)
        self.assertEqual(polls, [40, 40, 40, 8, 8])
        self.assertEqual(warn.call_count, 1)
        self.assertIn("User pages", warn.call_args.args[1])
        self.assertIs(ingest.post_item.await_args.args[0]["raw_meta"]["layout_read"], False)

    def test_a_page_with_a_layout_resets_the_count(self) -> None:
        ingest = SimpleNamespace(post_item=AsyncMock(), post_folder=AsyncMock())
        ctx = SimpleNamespace(account_id="acme", display_name="acme", ingest=ingest)
        misses = {"003": 2}
        page = FakeRecordPage(f"{ORG}/lightning/r/Contact/003A/view",
                              {"sections": [], "lists": [], "docs": []}, layout=5)
        asyncio.run(sf._scrape_record(page, ctx, ORG, "", ("003AAAAAAAAAAAAAAA", "C", "Contact", "/x", {}),
                                      ScrapeReport(source="salesforce"), {"Contact"}, misses))
        self.assertEqual(misses["003"], 0)
        self.assertIs(ingest.post_item.await_args.args[0]["raw_meta"]["layout_read"], True)


class ListCellTests(unittest.TestCase):
    def test_inline_edit_label_is_not_a_value(self) -> None:
        c = sf._clean_cell
        self.assertEqual(c("Phone", "Edit Phone"), "")
        self.assertEqual(c("Phone", "602-544-2273 Edit Phone"), "602-544-2273")
        self.assertEqual(c("Fax", "(817) 423-5122"), "(817) 423-5122")
        self.assertEqual(c("Fax", "Edit Phone"), "Edit Phone")        # another column's label


class DownloadKeepsDocumentIdTests(unittest.TestCase):
    def test_source_url_carries_the_069_id(self) -> None:
        resp = SimpleNamespace(
            status=200, body=AsyncMock(return_value=b"%PDF-1.7 data"),
            headers={"content-disposition": 'attachment; filename="Phx Portal Form.pdf"',
                     "content-type": "application/pdf; charset=binary"})
        page = SimpleNamespace(context=SimpleNamespace(
            request=SimpleNamespace(get=AsyncMock(return_value=resp))))
        got = asyncio.run(sf._download_doc(page, "https://acme.file.force.com",
                                           "069DDDDDDDDDDDDDDD"))
        self.assertEqual(got["filename"], "Phx Portal Form.pdf")
        self.assertEqual(got["content_type"], "application/pdf")
        self.assertIn("069DDDDDDDDDDDDDDD", got["source_url"])


# Lightning's nav: <one-app-nav-bar> with each tab an <a> behind shadow roots,
# plus a home-page component linking another object's list - which is not a tab.
NAV_PAGE = """<!doctype html><html><body>
<div id="host"></div>
<section><a href="/lightning/o/Task/home">View All</a></section>
<script>
  const host = document.getElementById('host').attachShadow({mode:'open'});
  host.innerHTML = '<one-app-nav-bar></one-app-nav-bar>';
  const bar = host.querySelector('one-app-nav-bar').attachShadow({mode:'open'});
  for (const [o, t] of [['Account','Accounts &amp; Facilities'], ['Contact','Contacts'],
                        ['Biodesix_Event__c','Biodesix Events'], ['Report','Reports']]) {
    const item = document.createElement('one-app-nav-bar-item-root');
    item.attachShadow({mode:'open'}).innerHTML =
      '<a href="/lightning/o/' + o + '/home" title="' + t + '"><span>' + t + '</span></a>';
    bar.appendChild(item);
  }
</script></body></html>"""


class TabDiscoveryTests(unittest.TestCase):
    def _evaluate(self, html: str) -> dict:
        try:
            from playwright.sync_api import sync_playwright
        except ImportError:
            self.skipTest("playwright not installed")
        with sync_playwright() as pw:
            try:
                b = pw.chromium.launch()
            except Exception as e:
                self.skipTest(f"chromium unavailable: {e}")
            try:
                page = b.new_page()
                page.set_content(html)
                return page.evaluate(sf._NAV_JS)
            finally:
                b.close()

    def test_reads_the_nav_bar_through_shadow_roots(self) -> None:
        got = self._evaluate(NAV_PAGE)
        self.assertEqual(got["nav"], [["Account", "Accounts & Facilities"], ["Contact", "Contacts"],
                                      ["Biodesix_Event__c", "Biodesix Events"], ["Report", "Reports"]])
        self.assertIn(["Task", "View All"], got["all"])     # seen, but not a tab

    def test_org_tabs_orders_labels_and_skips_reports(self) -> None:
        found = {"nav": [["Account", "Accounts & Facilities"], ["Contact", "Contacts"],
                         ["Biodesix_Event__c", "Biodesix Events"], ["Report", "Reports"]],
                 "all": []}
        page = SimpleNamespace(viewport_size={"width": 1280, "height": 720},
                               set_viewport_size=AsyncMock(), wait_for_timeout=AsyncMock(),
                               evaluate=AsyncMock(return_value=found))
        ingest = SimpleNamespace(post_folder=AsyncMock())
        ctx = SimpleNamespace(account_id="acme", display_name="acme", ingest=ingest)
        with patch.object(sf.ui, "info"), patch.object(sf.ui, "warn"):
            objects, labels, order = asyncio.run(sf._org_tabs(page, ctx))
        self.assertEqual(objects[:3], ["Account", "Contact", "Biodesix_Event__c"])
        self.assertNotIn("Report", objects)
        for builtin in sf._LIST_OBJECTS:                      # never less than before
            self.assertIn(builtin, objects)
        posted = [c.args[0] for c in ingest.post_folder.await_args_list]
        self.assertEqual([(f["folder_id"], f["name"], f["full_path"]) for f in posted],
                         [("Account", "Accounts & Facilities", "01 Accounts & Facilities"),
                          ("Contact", "Contacts", "02 Contacts"),
                          ("Biodesix_Event__c", "Biodesix Events", "03 Biodesix Events")])
        page.set_viewport_size.assert_any_await({"width": 1280, "height": 720})   # restored

    def test_no_nav_bar_falls_back_to_page_links(self) -> None:
        got = self._evaluate('<a href="/lightning/o/Lead/list?filterName=x" title="Leads">L</a>')
        self.assertEqual(got["nav"], [])
        self.assertEqual(got["all"], [["Lead", "Leads"]])


if __name__ == "__main__":
    unittest.main()
