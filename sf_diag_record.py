r"""Diagnostic: pin the Salesforce RECORD DETAIL page structure.

Opens the first Account record from the list view and probes, piercing shadow
DOM, for: the detail field label/value pairs, the related-list sections and
their headers, and anything that looks like a file/attachment link. Prints what
it FINDS for a battery of candidate structures rather than assuming any one of
them, and dumps the page so the rest can be pinned by eye.

Run on the box:
  & "$env:USERPROFILE\Microsoft365-Scrapers\.venv\Scripts\python.exe" \
      "$env:USERPROFILE\Microsoft365-Scrapers\sf_diag_record.py"
"""
from __future__ import annotations

import asyncio
import json
import sqlite3
import sys

from m365_lake.browser import BrowserSession
from m365_lake.config import paths, salesforce_landings
from m365_lake.scrapers.salesforce import _DQA_JS, _looks_like_login

ACCOUNT = "biodesix"

# Count how many of each candidate structure exists, piercing shadow DOM.
PROBE_JS = r"""(sels) => {
""" + _DQA_JS + r"""
  const out = {};
  for (const s of sels) {
    try { out[s] = _dqa(document, s).length; } catch (e) { out[s] = -1; }
  }
  return out;
}"""

# Field label/value pairs, tried several ways.
FIELDS_JS = r"""() => {
""" + _DQA_JS + r"""
  const txt = e => ((e.innerText || e.textContent || '').trim());
  const res = {};

  // A: Lightning's own test ids
  res.A_testid = _dqa(document, '.test-id__field-label-container, records-record-layout-item')
    .slice(0, 400).map(it => {
      const l = it.querySelector('.test-id__field-label') || _dqa(it, '.test-id__field-label')[0];
      const v = it.querySelector('.test-id__field-value') || _dqa(it, '.test-id__field-value')[0];
      return (l || v) ? [l ? txt(l) : '', v ? txt(v) : ''] : null;
    }).filter(Boolean);

  // B: generic <dt>/<dd> pairs (Lightning often renders detail as a description list)
  const dts = _dqa(document, 'dt'), dds = _dqa(document, 'dd');
  res.B_dl = dts.slice(0, 400).map((d, i) => [txt(d), dds[i] ? txt(dds[i]) : '']);

  // C: lightning-output-field with a label slot
  res.C_outputfield = _dqa(document, 'lightning-output-field').slice(0, 400)
    .map(f => [txt(_dqa(f, 'label')[0] || {innerText:''}), txt(f)]);

  return res;
}"""

# Related-list cards: observe rendered headings that look like "Name (3+)".
RELATED_JS = r"""() => {
""" + _DQA_JS + r"""
  const txt = e => ((e.innerText || e.textContent || '').trim());
  const heads = [];
  for (const e of _dqa(document, 'h1,h2,h3,span,a')) {
    const t = txt(e);
    if (t && t.length < 70 && /\(\d+\+?\)\s*$/.test(t)) heads.push(t);
  }
  return [...new Set(heads)];
}"""

# Anything that looks like a file / attachment / download target.
FILES_JS = r"""() => {
""" + _DQA_JS + r"""
  const out = [];
  for (const a of _dqa(document, 'a[href]')) {
    const h = a.getAttribute('href') || '';
    if (/sfc\/servlet|ContentDocument|contentdocument|download|\/sfc\//i.test(h)) {
      out.push([((a.innerText||a.textContent||'').trim()).slice(0, 60), h.slice(0, 120)]);
    }
  }
  return out.slice(0, 40);
}"""

CANDIDATES = [
    "records-record-layout-item",
    ".test-id__field-label",
    ".test-id__field-value",
    "lightning-output-field",
    "records-record-layout-section",
    "force-record-layout-section",
    "article",
    "lst-related-list-view-manager",
    "lst-related-list-container",
    "[data-component-id]",
    "dt",
    "dd",
    "table",
    "tr[data-row-key-value]",
    "a[href*='/lightning/r/']",
]


def _pick_record(arg: str | None) -> tuple[str, str] | None:
    """Take an Account record from the lake, or use the url passed on argv."""
    if arg:
        return ("(from argv)", arg)
    db = paths().db
    if not db.is_file():
        return None
    con = sqlite3.connect(f"file:{db}?mode=ro", uri=True)
    try:
        rows = con.execute(
            "SELECT item_id, subject, folder_id, raw_meta_json FROM items "
            "WHERE account_id=? AND source='salesforce' LIMIT 400",
            (ACCOUNT,),
        ).fetchall()
    finally:
        con.close()
    best = None
    for item_id, subject, folder_id, meta_json in rows:
        try:
            meta = json.loads(meta_json or "{}")
        except Exception:
            meta = {}
        obj = meta.get("object") or folder_id or ""
        path = meta.get("record_url") or f"/lightning/r/{item_id}/view"
        if obj == "Account":
            return (subject or item_id, path)
        if best is None:
            best = (subject or item_id, path)
    return best


async def main() -> int:
    ss = paths().storage_state(ACCOUNT)
    if not ss.is_file():
        print(f"no storage_state for {ACCOUNT} at {ss}")
        return 2
    landings = salesforce_landings(ACCOUNT)
    if not landings:
        print("no salesforce landing — bridge the session first")
        return 2
    origin = "/".join(landings[0].split("/")[:3])

    async with BrowserSession(ACCOUNT, headless=True) as bs:
        page = await bs.new_page()

        # Is the session still alive? A dead one looks exactly like an empty org.
        await page.goto(origin + "/lightning/page/home", wait_until="domcontentloaded", timeout=60_000)
        await page.wait_for_timeout(4000)
        if _looks_like_login(page.url):
            print(f"SESSION DEAD - landed on a login page: {page.url}")
            print("Re-send the session from the Edge extension, then re-run.")
            return 3
        print(f"session ok, home: {page.url}\n")

        # Pick a record we already stored, so this never depends on a list view.
        rec = _pick_record(sys.argv[1] if len(sys.argv) > 1 else None)
        if rec is None:
            print("no stored Account record and no url argument - pass one:")
            print("  sf_diag_record.py /lightning/r/Account/001.../view")
            return 2
        name, path = rec
        url = path if path.startswith("http") else origin + path
        print(f"record: {name!r}\nurl: {url}\n")

        await page.goto(url, wait_until="domcontentloaded", timeout=60_000)
        await page.wait_for_timeout(12000)  # let the record page paint
        print(f"landed: {page.url}\n")

        counts = await page.evaluate(PROBE_JS, CANDIDATES)
        print("=== structure counts (shadow-piercing) ===")
        for k in CANDIDATES:
            print(f"  {counts.get(k, 0):>6}  {k}")

        fields = await page.evaluate(FIELDS_JS)
        for key in ("A_testid", "B_dl", "C_outputfield"):
            pairs = [p for p in fields.get(key, []) if p and (p[0] or p[1])]
            print(f"\n=== fields via {key} ({len(pairs)}) ===")
            for lab, val in pairs[:18]:
                print(f"  {lab[:34]!r:38} = {val[:60]!r}")

        rel = await page.evaluate(RELATED_JS)
        print(f"\n=== related-list headings ({len(rel)}) ===")
        for r in rel[:30]:
            print(f"  {r}")

        files = await page.evaluate(FILES_JS)
        print(f"\n=== file/attachment-ish links ({len(files)}) ===")
        for name, href in files:
            print(f"  {name!r} -> {href}")

        out = paths().logs / f"{ACCOUNT}-salesforce-record-account.html"
        try:
            out.write_text(await page.content(), encoding="utf-8", errors="replace")
            print(f"\ndumped: {out.name}")
        except Exception as e:
            print(f"\ndump failed: {e}")
    return 0


if __name__ == "__main__":
    sys.exit(asyncio.run(main()))
