"""Salesforce record pages in both layouts, read by the scraper's real scripts.

Account and Contact pages use the newer layout: each field is a
records-record-layout-item behind shadow roots. User and Event pages use the
older one, pinned with sf_diag_record.py on the real org: the same
.test-id__field-label / .test-id__field-value markers, in the page itself,
inside .slds-form-element boxes laid two to a row with empty spacer cells; an
owner's value carries a "Change Owner" button; an Event's related lists sit
behind a "Related" tab. The pages below are built to that shape and the
scraper's own JavaScript runs on them in a real browser.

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

try:
    from playwright.sync_api import sync_playwright
except Exception:  # pragma: no cover
    sync_playwright = None

ORG = "https://acme.lightning.force.com"


def _field(label: str, value_html: str, edit: bool = True) -> str:
    pencil = (f'<button class="slds-button test-id__inline-edit-trigger">'
              f'<span class="slds-assistive-text">Edit {label}</span></button>') if edit else ""
    return (f'<div class="slds-form__item"><div class="slds-form-element slds-form-element_readonly">'
            f'<div class="slds-form-element__label"><span class="test-id__field-label">{label}</span></div>'
            f'<div class="slds-form-element__control"><span class="slds-form-element__static '
            f'test-id__field-value">{value_html}</span>{pencil}</div></div></div>')


SPACER = ('<div class="slds-form__item"><div class="slds-form-element">'
          '<div class="slds-form-element__label"><span class="test-id__field-label"></span></div>'
          '<div class="slds-form-element__control"><span class="test-id__field-value"></span></div>'
          '</div></div>')


def _section(title: str, rows: list[str]) -> str:
    body = "".join(f'<div class="slds-form__row">{r}</div>' for r in rows)
    return (f'<div class="slds-section slds-is-open"><h3 class="slds-section__title">'
            f'<button><span>{title}</span></button></h3>'
            f'<div class="slds-section__content"><div class="slds-form">{body}</div></div></div>')


NAV = """<div id="nav"></div><script>
  document.getElementById('nav').attachShadow({mode:'open'}).innerHTML =
    '<one-app-nav-bar><a href="/lightning/o/Account/home">Accounts</a></one-app-nav-bar>';
</script>"""

# A User page as the probe saw it: About + Contact, two to a row, spacers.
USER_PAGE = "<!doctype html><body>" + NAV + _section("About", [
    _field("Name", "Alex Rivera") + _field("Title", "Sales Consultant"),
    _field("Manager", '<a href="/lightning/r/005MGRMGRMGRMGRMGR/view">Sam Carter</a>')
    + _field("Company Name", "West"),
    _field("About Me", "") + SPACER,
    _field("Case Validation Exempt", '<img src="/img/s.gif" alt="False" class="unchecked">') + SPACER,
    _field("OSC", '<input type="checkbox" disabled checked>') + SPACER,
]) + _section("Contact", [
    _field("Email", "alex.rivera@example.com") + _field("Phone", ""),
    _field("Mobile", "+1 5550100123") + _field("Fax", ""),
]) + """<article><h2>Team (3+)</h2>
  <a href="/lightning/r/User/005P/related/TeamList/view">Team (3+)</a>
  <a href="/lightning/r/005MGRMGRMGRMGRMGR/view">Sam Carter</a></article></body>"""

# An Event page: owner with its Change Owner button, a Related tab not chosen.
EVENT_PAGE = """<!doctype html><body>
<ul role="tablist">
  <li><a role="tab" aria-selected="false" href="javascript:void(0)">Meeting Digest</a></li>
  <li><a role="tab" aria-selected="true" href="javascript:void(0)">Details</a></li>
  <li><a role="tab" id="rel" aria-selected="false" href="javascript:void(0)">Related</a></li>
</ul>
<div id="panel">""" + _section("Calendar Details", [
    _field("Assigned To", 'Alex Rivera <button>Change Owner</button>')
    + _field("Start", "12/15/2026 11:40 AM"),
    _field("All-Day Event", '<img alt="False">') + _field("Subject", "Visit with Example Clinic"),
]) + _section("System Information", [
    _field("Created By", "Sync Integration , 12/15/2026 12:21 PM", edit=False) + SPACER,
]) + """</div>
<script>
  document.getElementById('rel').addEventListener('click', (e) => {
    e.target.setAttribute('aria-selected', 'true');
    setTimeout(() => {
      const a = document.createElement('article');
      a.innerHTML = '<h2>Attendees (1)</h2><a href="/lightning/r/003AAAAAAAAAAAAAAA/view">Dr Who</a>';
      document.body.appendChild(a);
    }, 200);
  });
</script></body>"""

# Account/Contact: the newer layout, every field behind a shadow root.
LWC_PAGE = """<!doctype html><body><div id="host"></div><script>
  const root = document.getElementById('host').attachShadow({mode:'open'});
  root.innerHTML = '<records-record-layout-section><h3>Address Information</h3>'
    + '<records-record-layout-item><span class="test-id__field-label">Phone</span>'
    + '<span class="test-id__field-value">555-010-2273</span></records-record-layout-item>'
    + '</records-record-layout-section>';
</script></body>"""

# The newer layout before its items exist: labels only, behind a shadow root.
LWC_LOADING = """<!doctype html><body><div id="host"></div><script>
  document.getElementById('host').attachShadow({mode:'open'}).innerHTML =
    '<records-highlights2><span class="test-id__field-label">Phone</span></records-highlights2>';
</script></body>"""


@unittest.skipIf(sync_playwright is None, "playwright not installed")
class LayoutScriptTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        cls._pw = sync_playwright().start()
        cls._browser = cls._pw.chromium.launch()

    @classmethod
    def tearDownClass(cls) -> None:
        cls._browser.close()
        cls._pw.stop()

    def _page(self, html: str):
        page = self._browser.new_page()
        self.addCleanup(page.close)
        page.set_content(html)
        return page

    def _fields(self, data) -> dict:
        return {lab: sf._clean_value(lab, val)
                for sec in data["sections"] for lab, val in sec["fields"]}

    def test_user_page_fields_sections_and_lists(self) -> None:
        page = self._page(USER_PAGE)
        self.assertEqual(page.evaluate(sf._LAYOUT_COUNT_JS), 14)    # 11 fields + 3 spacers
        data = page.evaluate(sf._RECORD_JS)
        self.assertEqual(data["layout"], "aura")
        self.assertEqual([s["title"] for s in data["sections"]], ["About", "Contact"])
        f = self._fields(data)
        self.assertEqual(f["Name"], "Alex Rivera")
        self.assertEqual(f["Title"], "Sales Consultant")
        self.assertEqual(f["Manager"], "Sam Carter")
        self.assertEqual(f["Mobile"], "+1 5550100123")
        self.assertEqual(f["Phone"], "")                    # blank, not "Edit Phone"
        self.assertEqual(f["Case Validation Exempt"], "False")
        self.assertEqual(f["OSC"], "True")
        self.assertNotIn("", f)                              # spacer cells are not fields
        self.assertEqual(len(f), 11)
        self.assertEqual([l["name"] for l in data["lists"]], ["Team"])

    def test_event_page_fields_then_related_tab(self) -> None:
        page = self._page(EVENT_PAGE)
        data = page.evaluate(sf._RECORD_JS)
        self.assertEqual([s["title"] for s in data["sections"]],
                         ["Calendar Details", "System Information"])
        f = self._fields(data)
        self.assertEqual(f["Assigned To"], "Alex Rivera")
        self.assertEqual(f["Created By"], "Sync Integration, 12/15/2026 12:21 PM")
        self.assertEqual(f["All-Day Event"], "False")
        self.assertEqual(data["lists"], [])
        self.assertEqual(page.evaluate(sf._RELATED_TAB_JS), "clicked")
        page.wait_for_timeout(400)
        more = page.evaluate(sf._RECORD_JS)
        self.assertEqual([(l["name"], l["count"]) for l in more["lists"]], [("Attendees", 1)])
        self.assertEqual(page.evaluate(sf._RELATED_TAB_JS), "open")   # not clicked twice

    def test_newer_layout_untouched(self) -> None:
        page = self._page(LWC_PAGE)
        self.assertEqual(page.evaluate(sf._LAYOUT_COUNT_JS), 1)
        data = page.evaluate(sf._RECORD_JS)
        self.assertEqual(data["layout"], "lwc")
        self.assertEqual(data["sections"],
                         [{"title": "Address Information", "fields": [["Phone", "555-010-2273"]]}])

    def test_shadow_labels_do_not_pass_for_the_older_layout(self) -> None:
        # Otherwise an Account page would be read before its fields had painted.
        page = self._page(LWC_LOADING)
        self.assertEqual(page.evaluate(sf._LAYOUT_COUNT_JS), 0)

    def test_no_tab_no_click(self) -> None:
        page = self._page(USER_PAGE)
        self.assertEqual(page.evaluate(sf._RELATED_TAB_JS), "")


class CleanValueTests(unittest.TestCase):
    def test_pencil_label_and_owner_button(self) -> None:
        c = sf._clean_value
        self.assertEqual(c("Phone", "Edit Phone"), "")
        self.assertEqual(c("Start", "12/15/2026 11:40 AM Edit Start"), "12/15/2026 11:40 AM")
        self.assertEqual(c("Assigned To", "Alex Rivera Change Owner Edit Assigned To"),
                         "Alex Rivera")
        self.assertEqual(c("KOL", "False KOL"), "False")


def _lake(tmp: str, items) -> Path:
    path = Path(tmp) / "lake.db"
    con = sqlite3.connect(path)
    con.executescript(db.SCHEMA)
    for item_id, folder, meta in items:
        con.execute(
            "INSERT INTO items(account_id,source,item_id,folder_id,item_type,subject,"
            "raw_meta_json,scraped_at) VALUES('acme','salesforce',?,?,?,?,?,'x')",
            (item_id, folder, folder, item_id, json.dumps(meta)))
    con.commit()
    con.close()
    return path


class ReReadTests(unittest.TestCase):
    """Pages saved without fields by the older reader are opened again - once."""

    def test_which_records_are_opened_again(self) -> None:
        items = [
            ("005A", "User", {"object": "User", "deep": True, "fields": {}}),           # old reader
            ("00UB", "Event", {"object": "Event", "deep": True, "fields": {},
                               "reader": 1, "layout_read": False}),
            ("005C", "User", {"object": "User", "deep": True, "fields": {}, "reader": 2}),
            ("001D", "Account", {"object": "Account", "deep": True, "fields": {"Phone": "1"}}),
            ("001E", "Account", {"object": "Account"}),                                  # never opened
        ]
        with tempfile.TemporaryDirectory() as tmp:
            path = _lake(tmp, items)
            with patch.object(sf, "paths", lambda: SimpleNamespace(db=path)):
                got = sorted(r[0] for r in sf._records_to_deepen("acme", redo=False))
        self.assertEqual(got, ["001E", "005A", "00UB"])


class FakePage:
    """_scrape_record's view of an Event page: Details first, then Related."""

    def __init__(self, first: dict, after_tab: dict):
        self.url = ""
        self._reads = [first, after_tab]
        self.tab_clicks = 0
        self.context = SimpleNamespace(request=SimpleNamespace(get=AsyncMock()))

    async def goto(self, url, **kw):
        self.url = f"{ORG}/lightning/r/Event/00UAAAAAAAAAAAAAAA/view"

    async def wait_for_timeout(self, ms):
        pass

    async def evaluate(self, script, *args):
        if script is sf._LAYOUT_COUNT_JS:
            return 15
        if script is sf._ARTICLE_COUNT_JS:
            return 1 + self.tab_clicks
        if script is sf._RELATED_TAB_JS:
            self.tab_clicks += 1
            return "clicked"
        if script is sf._RECORD_JS:
            return self._reads.pop(0)
        return None


class ScrapeEventTests(unittest.TestCase):
    def test_fields_from_details_lists_from_related(self) -> None:
        first = {"layout": "aura", "lists": [], "docs": [],
                 "sections": [{"title": "Calendar Details",
                               "fields": [["Assigned To", "Alex Rivera Change Owner"]]}]}
        after = {"layout": "aura", "docs": [], "sections": [],
                 "lists": [{"name": "Attendees", "count": 1, "truncated": False, "viewAll": "",
                            "rows": [["Dr Who", "/lightning/r/003AAAAAAAAAAAAAAA/view"]]}]}
        page = FakePage(first, after)
        ingest = SimpleNamespace(post_item=AsyncMock(), post_folder=AsyncMock())
        ctx = SimpleNamespace(account_id="acme", display_name="acme", ingest=ingest)
        rid = "00UAAAAAAAAAAAAAAA"
        asyncio.run(sf._scrape_record(page, ctx, ORG, "", (rid, "Visit", "", f"/lightning/r/{rid}/view",
                                      {"deep": True, "fields": {}}),
                                      ScrapeReport(source="salesforce"), {"Event"}, {}))
        self.assertEqual(page.tab_clicks, 1)
        meta = ingest.post_item.await_args.args[0]["raw_meta"]
        self.assertEqual(meta["fields"], {"Assigned To": "Alex Rivera"})
        self.assertEqual(meta["sections"][0]["title"], "Calendar Details")
        self.assertEqual([r["name"] for r in meta["related"]], ["Attendees"])
        self.assertEqual(meta["reader"], sf._READER)
        self.assertEqual(meta["layout"], "aura")
        self.assertFalse(sf._read_again(meta))


if __name__ == "__main__":
    unittest.main()
