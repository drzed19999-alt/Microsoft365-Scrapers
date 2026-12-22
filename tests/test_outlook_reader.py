"""Outlook: reading an opened message in full, and the list row's date and subject.

The reading pane is read by what things look like - an address outside the
body, a "To:"/"Cc:" label, a full date, file tiles - and each attachment comes
down through its own menu, never the first Download button on the page. The
fake page below has three tiles opened three ways (a menu inside the tile, a
chevron beside it, a right-click) and a "Download all" trap. All made-up data.

Runnable with `pytest` or `python -m unittest`.
"""
from __future__ import annotations

import asyncio
import base64
import json
import os
import sqlite3
import tempfile
import unittest
from datetime import datetime, timezone
from pathlib import Path

from m365_lake.config import paths
from m365_lake.dates import to_iso
from m365_lake.scrapers import outlook as ol
from m365_lake.storage import db

try:
    from playwright.async_api import async_playwright
except ImportError:  # pragma: no cover
    async_playwright = None

PANE = r"""<!doctype html><html><body>
<div role="tree"><div role="treeitem">Inbox</div></div>
<div role="region" aria-label="Message list"><div role="listbox">
  <div role="option" data-convid="c1" onclick="openMsg()"
       aria-label="Alex Rivera Quarterly plan Has attachments 3:23 PM numbers inside">AR
Alex Rivera
Quarterly plan
3:23 PM
numbers inside</div>
  <div role="option" data-convid="c2" onclick="openBare()"
       aria-label="Sam Carter Photos Has attachments Mon 12/21 here they are">Sam Carter</div>
</div></div>
<button aria-label="Download all">Download all</button>
<div role="main" id="pane"></div>
<script>
function dl(name, text) {
  const a = document.createElement('a');
  a.href = URL.createObjectURL(new Blob([text]));
  a.download = name; document.body.appendChild(a); a.click(); a.remove();
}
document.querySelector('[aria-label="Download all"]').onclick = () => dl('all.zip', 'WRONG FILE');
function menu(x, y, name) {
  document.querySelectorAll('[role=menu]').forEach(m => m.remove());
  const m = document.createElement('div'); m.setAttribute('role', 'menu');
  for (const t of ['Preview', 'Download', 'Save to OneDrive']) {
    const i = document.createElement('div'); i.setAttribute('role', 'menuitem'); i.textContent = t;
    if (t === 'Download') i.onclick = () => { dl(name, 'bytes of ' + name); m.remove(); };
    m.appendChild(i);
  }
  document.body.appendChild(m);
}
function openMsg() {
  document.getElementById('pane').innerHTML = `
  <div class="msg">
    <div class="hdr">
      <button class="persona"><span>Alex Rivera</span> <span>&lt;alex.rivera@example.com&gt;</span></button>
      <div class="row"><span>To:</span>
        <button title="sam.carter@example.com"><span>Sam Carter</span></button>;
        <button title="jo.lee@example.com"><span>Jo Lee</span></button></div>
      <div class="row"><span>Cc:</span> <button><span>Pat Kim</span></button></div>
      <div title="Mon 12/21/2026 3:23 PM">Mon 12/21/2026 3:23 PM</div>
    </div>
    <div role="listbox" aria-label="file attachments">
      <div role="option" aria-label="plan.pdf 12 KB"><span>plan.pdf</span><span>12 KB</span>
        <button aria-label="More options" aria-haspopup="menu" onclick="menu(0,0,'plan.pdf')">v</button></div>
      <div role="option" aria-label="budget.xlsx 30 KB"><span>budget.xlsx</span></div>
      <button aria-label="More actions" aria-haspopup="menu" onclick="menu(0,0,'budget.xlsx')">v</button>
      <div role="option" aria-label="notes.docx 9 KB" oncontextmenu="event.preventDefault(); menu(0,0,'notes.docx')">
        <span>notes.docx</span></div>
    </div>
    <div aria-label="Message body">Numbers inside. Reach me at alex.rivera@example.com <img src="cid:x.png"></div>
  </div>`;
}
function openBare() {
  document.getElementById('pane').innerHTML = `<div class="msg">
    <button><span>Sam Carter</span> <span>&lt;sam.carter@example.com&gt;</span></button>
    <div aria-label="Message body">Here they are.</div></div>`;
}
</script></body></html>"""


class _Lake(unittest.TestCase):
    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self._prev = os.environ.get("M365_LAKE_HOME")
        os.environ["M365_LAKE_HOME"] = self._tmp.name
        paths().downloads("acme").mkdir(parents=True, exist_ok=True)
        ol._dumped_tags.clear()

    def tearDown(self) -> None:
        if self._prev is None:
            os.environ.pop("M365_LAKE_HOME", None)
        else:
            os.environ["M365_LAKE_HOME"] = self._prev
        self._tmp.cleanup()


@unittest.skipIf(async_playwright is None, "playwright not installed")
class ReadingPaneTests(_Lake):
    def _open(self, convid: str, aria: str, text: str = "") -> dict:
        async def go():
            async with async_playwright() as pw:
                browser = await pw.chromium.launch()
                ctx = await browser.new_context(accept_downloads=True)
                page = await ctx.new_page()
                await page.set_content(PANE)
                parsed = ol._parse_row_aria(aria, ol._sender_from_inner(text), text)
                msg = await ol._open_and_read(page, item_id=convid, real_id=convid, parsed=parsed,
                                              aria=aria, account_id="acme")
                await browser.close()
                return msg
        return asyncio.run(go())

    def test_a_message_is_read_in_full(self) -> None:
        aria = "Alex Rivera Quarterly plan Has attachments 3:23 PM numbers inside"
        msg = self._open("c1", aria, "AR\nAlex Rivera\nQuarterly plan\n3:23 PM\nnumbers inside")
        self.assertTrue(msg["opened"])
        self.assertEqual(msg["subject"], "Quarterly plan")
        self.assertEqual(msg["sender_address"], "alex.rivera@example.com")
        self.assertEqual(msg["recipients"], ["Sam Carter <sam.carter@example.com>",
                                             "Jo Lee <jo.lee@example.com>", "Pat Kim"])
        self.assertEqual(msg["cc"], ["Pat Kim"])
        self.assertEqual(to_iso(msg["received_at"]), "2026-12-21T15:23:00Z")
        self.assertTrue(msg["body_text"].startswith("Numbers inside."))

    def test_each_attachment_is_its_own_file(self) -> None:
        msg = self._open("c1", "Alex Rivera Quarterly plan Has attachments 3:23 PM numbers inside")
        got = {a["filename"]: base64.b64decode(a["data_b64"]).decode() for a in msg["attachments"]}
        # Menu inside the tile, a chevron beside it, a right-click: each brings its own file,
        # and the page's "Download all" (the first Download button on it) is never used.
        self.assertEqual(got, {"plan.pdf": "bytes of plan.pdf", "budget.xlsx": "bytes of budget.xlsx",
                               "notes.docx": "bytes of notes.docx"})
        self.assertEqual(list(paths().downloads("acme").iterdir()), [])   # bytes went to the payload

    def test_files_flagged_but_not_found_keep_the_page(self) -> None:
        msg = self._open("c2", "Sam Carter Photos Has attachments Mon 12/21 here they are", "Sam Carter")
        self.assertEqual(msg["attachments"], [])
        self.assertTrue(msg["files_expected"])
        self.assertEqual(msg["sender_address"], "sam.carter@example.com")
        self.assertTrue((paths().logs / "acme-outlook-attachments.html").is_file())


class RowTests(unittest.TestCase):
    def test_today_time_only_row(self) -> None:
        r = ol._parse_row_aria("Support Desk [EXTERNAL]Visit booked 3:23 PM Hi Alex, slot 1/2 is yours",
                               "Support Desk")
        self.assertEqual((r["subject"], r["date"]), ("[EXTERNAL]Visit booked", "3:23 PM"))

    def test_this_week_and_yesterday(self) -> None:
        for date in ("Tue 9:05 AM", "Yesterday", "Mon", "Mon 12/21"):
            r = ol._parse_row_aria(f"Sam Carter Weekly sync {date} notes attached", "Sam Carter")
            self.assertEqual((r["subject"], r["date"]), ("Weekly sync", date))

    def test_a_subject_with_its_own_time_stays_whole(self) -> None:
        r = ol._parse_row_aria("Jo Lee Moved to 3:00 PM 10:12 AM see the new invite", "Jo Lee",
                               "JL\nJo Lee\nMoved to 3:00 PM\n10:12 AM\nsee the new invite")
        self.assertEqual((r["subject"], r["date"]), ("Moved to 3:00 PM", "10:12 AM"))


class WeekdayDateTests(unittest.TestCase):
    NOW = datetime(2026, 12, 22, 18, 0, tzinfo=timezone.utc)      # a Tuesday

    def test_a_weekday_is_its_most_recent_date(self) -> None:
        cases = {"Tue": "2026-12-22T00:00:00Z", "Mon": "2026-12-21T00:00:00Z",
                 "Sunday": "2026-12-20T00:00:00Z", "Mon 3:04 PM": "2026-12-21T15:04:00Z",
                 "Wed 9:00 AM": "2026-12-16T09:00:00Z"}
        for raw, want in cases.items():
            self.assertEqual(to_iso(raw, now=self.NOW), want, raw)

    def test_dates_with_a_day_are_unchanged(self) -> None:
        self.assertEqual(to_iso("Fri 11/12", now=self.NOW), "2026-11-12T00:00:00Z")
        self.assertEqual(to_iso("Mon, Dec 8", now=self.NOW), "2026-12-08T00:00:00Z")
        self.assertEqual(to_iso("3:23 PM", now=self.NOW), "2026-12-22T15:23:00Z")


class OlderReaderTests(_Lake):
    def test_messages_from_the_older_reader_are_opened_again(self) -> None:
        con = sqlite3.connect(paths().db)
        con.executescript(db.SCHEMA)
        for iid, meta in (("old", {}), ("new", {"reader": ol._READER}), ("other", {"reader": 1})):
            con.execute("INSERT INTO items(account_id,source,item_id,item_type,raw_meta_json,scraped_at) "
                        "VALUES('acme','outlook',?,'message',?,'x')", (iid, json.dumps(meta)))
        con.execute("INSERT INTO items(account_id,source,item_id,item_type,raw_meta_json,scraped_at) "
                    "VALUES('acme','onedrive','f','file','{}','x')")
        con.commit()
        con.close()
        self.assertEqual(ol._saved_by_older_reader("acme"), {"old", "other"})
        self.assertEqual(ol._saved_by_older_reader("nobody"), set())


if __name__ == "__main__":
    unittest.main()
