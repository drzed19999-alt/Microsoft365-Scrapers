"""The Salesforce view of the viewer: list API shape and what is actually on screen.

The record page once rendered perfectly - into a grid track 0px wide. Every
check that read the pane's text passed; nothing on screen. So the browser test
here measures the panes, not their contents.

It also holds the viewer to one rule: a link inside a record opens the copy
saved here, never Salesforce. Only the links that say "Salesforce" may leave.

Runnable with `pytest` or `python -m unittest`. The browser test skips itself
when Playwright's Chromium is not installed.
"""
from __future__ import annotations

import json
import sqlite3
import threading
import unittest
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import urlparse

from m365_lake.storage import db

VIEWER = Path(__file__).resolve().parents[1] / "viewer"

COLUMNS = {"Accounts & Facilities": "02 Pulm Baylor McKinney", "Street": "5220 W University Dr",
           "City": "McKinney", "State/Province": "TX"}
ORG = "https://example.my.salesforce.com"
META = {
    "object": "Account", "columns": COLUMNS,
    "fields": {f"Field {i}": f"Value {i}" for i in range(1, 13)},
    "related": [
        {"name": "Related Contacts", "count": 2, "truncated": False, "view_all": None,
         "rows": [{"name": "Erika Quintana", "url": f"{ORG}/lightning/r/Contact/003AAAAAAAAAAAAAAA/view"},
                  {"name": "Never Scraped", "url": f"{ORG}/lightning/r/003BBBBBBBBBBBBBBB/view"}]},
        {"name": "Users in Assigned Territories", "count": 1, "truncated": False, "view_all": None,
         "rows": [{"name": "Brittany Sharp", "url": f"{ORG}/lightning/r/User/005CCCCCCCCCCCCCCC/view"}]},
        {"name": "Notes & Attachments", "count": 1, "truncated": False, "view_all": None,
         "rows": [{"name": "Phx Portal Form Phx Portal Form 1st...",
                   "url": f"{ORG}/lightning/r/ContentDocument/069DDDDDDDDDDDDDDD/view"}]},
        {"name": "Orders", "count": 9, "truncated": True,
         "view_all": f"{ORG}/lightning/r/Account/001X/related/Orders/view", "rows": []},
    ],
    "files": [{"document_id": "069DDDDDDDDDDDDDDD", "title": "Phx Portal Form Phx Portal Form 1st..."}],
    "record_url": f"{ORG}/lightning/r/Account/001X/view", "deep": True,
}
CONTACT_META = {"object": "Contact", "fields": {"Name": "Erika Quintana", "Phone": "555"},
                "related": [], "files": [], "deep": True, "followed_from": "001X"}


class ListItemsTests(unittest.TestCase):
    """The list API never returned raw_meta, so the table had no columns."""

    def test_list_rows_carry_parsed_raw_meta(self) -> None:
        conn = sqlite3.connect(":memory:")
        conn.row_factory = sqlite3.Row
        conn.executescript(db.SCHEMA)
        conn.execute(
            "INSERT INTO items(account_id,source,item_id,folder_id,item_type,subject,"
            "has_attachments,raw_meta_json,scraped_at) VALUES(?,?,?,?,?,?,?,?,?)",
            ("acme", "salesforce", "001X", "Account", "Account", "02 Pulm Baylor McKinney",
             0, json.dumps(META), "2026-12-22T00:00:00Z"))
        rows = db.list_items(conn, "acme", "salesforce")
        self.assertEqual(len(rows), 1)
        self.assertEqual(rows[0]["raw_meta"]["columns"], COLUMNS)
        self.assertNotIn("raw_meta_json", rows[0])


def _serve_viewer() -> tuple[ThreadingHTTPServer, str]:
    """The real viewer files, with a one-record Salesforce API behind them."""
    account = {"account_id": "acme", "source": "salesforce", "item_id": "001X",
               "folder_id": "Account", "item_type": "Account",
               "subject": "02 Pulm Baylor McKinney", "has_attachments": 1,
               "body_text": "02 Pulm Baylor McKinney", "raw_meta": META,
               "attachments": [{"idx": 0, "filename": "Phx Portal Form.pdf",
                                "content_type": "application/pdf", "byte_size": 1000,
                                "blob_sha256": "ab" * 32, "source_url": None}]}
    contact = {"account_id": "acme", "source": "salesforce", "item_id": "003AAAAAAAAAAAAAAA",
               "folder_id": "Contact", "item_type": "Contact", "subject": "Erika Quintana",
               "has_attachments": 0, "body_text": "Erika Quintana",
               "raw_meta": CONTACT_META, "attachments": []}
    items = {i["item_id"]: i for i in (account, contact)}
    row = {k: account[k] for k in ("account_id", "source", "item_id", "folder_id",
                                   "item_type", "subject", "has_attachments", "raw_meta")}
    routes = {
        "/accounts": {"accounts": [{"account_id": "acme", "display_name": "acme",
                                    "item_count": 2, "sources": {"salesforce": 2}}]},
        "/folders": {"folders": [
            {"folder_id": "Account", "name": "Accounts & Facilities", "full_path": "01 Accounts & Facilities", "item_count": 1},
            {"folder_id": "Contact", "name": "Contacts", "full_path": "02 Contacts", "item_count": 1}]},
        "/items": {"items": [row], "has_more": False},
        "/version": {"v": 0},
    }

    class Handler(BaseHTTPRequestHandler):
        def log_message(self, *a):  # keep test output clean
            pass

        def do_GET(self):
            url = urlparse(self.path)
            path = url.path
            qs = dict(p.split("=", 1) for p in url.query.split("&") if "=" in p)
            if path == "/item":
                hit = items.get(qs.get("item_id", ""))
                body = json.dumps({"item": hit} if hit else {"error": "not found"}).encode()
                self.send_response(200 if hit else 404)
                self.send_header("Content-Type", "application/json")
                self.send_header("Content-Length", str(len(body)))
                self.end_headers()
                self.wfile.write(body)
                return
            if path == "/known":
                from urllib.parse import unquote
                ask = unquote(qs.get("ids", "")).split(",")
                routes["/known"] = {"known": [i for i in ask if i in items]}
            if path in routes:
                body, ctype = json.dumps(routes[path]).encode(), "application/json"
            else:
                f = VIEWER / (path.lstrip("/") or "index.html")
                if not f.is_file():
                    f = VIEWER / "index.html"
                body = f.read_bytes()
                ctype = {".js": "text/javascript", ".css": "text/css"}.get(f.suffix, "text/html")
            self.send_response(200)
            self.send_header("Content-Type", ctype)
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)

    server = ThreadingHTTPServer(("127.0.0.1", 0), Handler)
    threading.Thread(target=server.serve_forever, daemon=True).start()
    return server, f"http://127.0.0.1:{server.server_address[1]}/"


class SalesforceLayoutTests(unittest.TestCase):
    """Whichever of list and record is showing must actually take up the room."""

    SIZES = ((1712, 908), (1280, 720), (1050, 700))   # the last is under the 1100px breakpoint

    def test_record_and_list_are_visible_not_just_present(self) -> None:
        try:
            from playwright.sync_api import sync_playwright
        except ImportError:
            self.skipTest("playwright not installed")
        server, url = _serve_viewer()
        try:
            with sync_playwright() as pw:
                try:
                    browser = pw.chromium.launch()
                except Exception as e:  # browsers not downloaded on this machine
                    self.skipTest(f"chromium unavailable: {e}")
                try:
                    for w, h in self.SIZES:
                        with self.subTest(size=f"{w}x{h}"):
                            self._walk(browser, url, w, h)
                finally:
                    browser.close()
        finally:
            server.shutdown()

    def _walk(self, browser, url: str, w: int, h: int) -> None:
        page = browser.new_page(viewport={"width": w, "height": h})
        try:
            page.goto(url, wait_until="networkidle")
            page.locator("#source-tabs button", has_text="Salesforce").first.click()
            page.locator(".sf-table tbody tr").first.wait_for()
            self.assertEqual(page.locator(".sf-tab > span:first-child").all_inner_texts(),
                             ["Accounts & Facilities", "Contacts"], "org tab labels")
            tabs = page.locator(".sf-tabs").bounding_box()
            self.assertGreater(tabs["width"], w * 0.95, "tab bar spans the window")
            self._assert_showing(page, "#items", "#reading", "list")

            page.locator(".sf-table tbody tr td.sf-link a").first.click()
            page.locator(".sf-rec").wait_for()
            self._assert_showing(page, "#reading", "#items", "record")
            self.assertEqual(page.locator(".sf-field").count(), 12, "stored fields shown")
            self._assert_links_stay_local(page)

            # a saved related record opens here, and Back returns to the account
            page.locator("a.sf-local", has_text="Erika Quintana").click()
            page.locator(".sf-rec h1", has_text="Erika Quintana").wait_for()
            self.assertTrue(page.url.startswith(url), f"left the viewer: {page.url}")
            self._assert_showing(page, "#reading", "#items", "linked record")
            self.assertIn("02 Pulm Baylor McKinney", page.locator(".sf-back").inner_text())
            page.locator(".sf-back").click()
            page.locator(".sf-rec h1", has_text="02 Pulm Baylor McKinney").wait_for()

            page.locator(".sf-back").click()
            self._assert_showing(page, "#items", "#reading", "back to list")
        finally:
            page.close()

    def _assert_links_stay_local(self, page) -> None:
        page.locator("a.sf-local").first.wait_for()          # /known has answered
        cards = page.locator(".sf-relcard")
        # only the link that says "Salesforce" may leave the lake
        leaving = cards.locator("a[href*='salesforce.com']:not(.sf-viewall)")
        self.assertEqual(leaving.count(), 0, "a related link points at Salesforce")
        self.assertEqual(page.locator("a.sf-local").all_inner_texts(), ["Erika Quintana"])
        self.assertEqual(page.locator(".sf-relcard .sf-missing").all_inner_texts(),
                         ["Never Scraped", "Brittany Sharp"], "unsaved rows are not links")
        f = page.locator("a.sf-file")
        self.assertEqual(f.count(), 1, "the related file opens its saved copy")
        self.assertTrue(f.get_attribute("href").startswith("/blob/" + "ab" * 32))
        self.assertIn("Phx Portal Form.pdf", f.inner_text())
        self.assertIn("full list in Salesforce", page.locator(".sf-viewall").inner_text())

    def _assert_showing(self, page, shown: str, hidden: str, state: str) -> None:
        avail = page.viewport_size["width"]              # the tab bar sits above, not beside
        box = page.locator(shown).bounding_box()
        self.assertIsNotNone(box, f"{state}: {shown} has no box")
        self.assertGreater(box["width"], avail * 0.9,
                           f"{state}: {shown} is {box['width']:.0f}px of {avail}px")
        other = page.locator(hidden).bounding_box()
        self.assertTrue(other is None or other["width"] < 2,
                        f"{state}: {hidden} should be hidden, is {other}")


if __name__ == "__main__":
    unittest.main()
