"""The Salesforce view of the viewer: list API shape and what is actually on screen.

The record page once rendered perfectly - into a grid track 0px wide. Every
check that read the pane's text passed; nothing on screen. So the browser test
here measures the panes, not their contents.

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
META = {
    "object": "Account", "columns": COLUMNS,
    "fields": {f"Field {i}": f"Value {i}" for i in range(1, 13)},
    "related": [{"name": "Contacts", "count": 1, "truncated": False, "view_all": None,
                 "rows": [{"name": "A B", "url": "https://example.invalid/c"}]}],
    "files": [], "record_url": "https://example.invalid/r", "deep": True,
}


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
    item = {"account_id": "acme", "source": "salesforce", "item_id": "001X",
            "folder_id": "Account", "item_type": "Account",
            "subject": "02 Pulm Baylor McKinney", "has_attachments": 0,
            "body_text": "02 Pulm Baylor McKinney", "raw_meta": META, "attachments": []}
    row = {k: item[k] for k in ("account_id", "source", "item_id", "folder_id",
                                "item_type", "subject", "has_attachments", "raw_meta")}
    routes = {
        "/accounts": {"accounts": [{"account_id": "acme", "display_name": "acme",
                                    "item_count": 1, "sources": {"salesforce": 1}}]},
        "/folders": {"folders": [{"folder_id": "Account", "name": "Account",
                                  "path": "Account", "item_count": 1}]},
        "/items": {"items": [row], "has_more": False},
        "/item": {"item": item},
        "/version": {"v": 0},
    }

    class Handler(BaseHTTPRequestHandler):
        def log_message(self, *a):  # keep test output clean
            pass

        def do_GET(self):
            path = urlparse(self.path).path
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
            self._assert_showing(page, "#items", "#reading", "list")

            page.locator(".sf-table tbody tr td.sf-link a").first.click()
            page.locator(".sf-rec").wait_for()
            self._assert_showing(page, "#reading", "#items", "record")
            self.assertEqual(page.locator(".sf-field").count(), 12, "stored fields shown")

            page.locator(".sf-back").click()
            self._assert_showing(page, "#items", "#reading", "back to list")
        finally:
            page.close()

    def _assert_showing(self, page, shown: str, hidden: str, state: str) -> None:
        avail = page.viewport_size["width"] - 240        # less the folder column
        box = page.locator(shown).bounding_box()
        self.assertIsNotNone(box, f"{state}: {shown} has no box")
        self.assertGreater(box["width"], avail * 0.9,
                           f"{state}: {shown} is {box['width']:.0f}px of {avail}px")
        other = page.locator(hidden).bounding_box()
        self.assertTrue(other is None or other["width"] < 2,
                        f"{state}: {hidden} should be hidden, is {other}")


if __name__ == "__main__":
    unittest.main()
