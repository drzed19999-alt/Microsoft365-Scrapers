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

# Reading a field value needs the COMPOSED tree, not the light DOM: the value
# sits inside its own shadow root, so innerText/textContent on the host return
# "". Walk shadow roots in place of light children, and resolve <slot> to its
# assigned nodes, which is what the browser actually paints.
_DEEP_TEXT_JS = r"""
  const _deepText = (root) => {
    const parts = [];
    const walk = (n) => {
      if (!n) return;
      if (n.nodeType === 3) { parts.push(n.nodeValue); return; }
      if (n.nodeType !== 1) return;
      if (n.tagName === 'SLOT') {
        let assigned = [];
        try { assigned = n.assignedNodes({flatten: true}); } catch (e) {}
        if (assigned.length) { assigned.forEach(walk); return; }
      }
      if (n.shadowRoot) { n.shadowRoot.childNodes.forEach(walk); return; }
      n.childNodes.forEach(walk);
    };
    walk(root);
    return parts.join(' ').replace(/\s+/g, ' ').trim();
  };
"""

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
""" + _DQA_JS + _DEEP_TEXT_JS + r"""
  const out = [];
  for (const it of _dqa(document, 'records-record-layout-item')) {
    const l = _dqa(it, '.test-id__field-label')[0];
    const v = _dqa(it, '.test-id__field-value')[0];
    if (!l && !v) continue;
    out.push([l ? _deepText(l) : '', v ? _deepText(v) : '']);
  }
  return out;
}"""

# Which section each field sits under (Details / Address Information / ...).
SECTIONS_JS = r"""() => {
""" + _DQA_JS + _DEEP_TEXT_JS + r"""
  return _dqa(document, 'records-record-layout-section').map(sec => {
    const items = _dqa(sec, 'records-record-layout-item');
    const head = _dqa(sec, 'h3')[0] || _dqa(sec, 'h2')[0]
              || _dqa(sec, '[role="heading"]')[0] || _dqa(sec, 'button')[0];
    return {
      title: head ? _deepText(head).slice(0, 60) : '(untitled)',
      via: head ? head.tagName.toLowerCase() : '-',
      fields: items.length,
    };
  });
}"""

# Related-list cards: observe rendered headings that look like "Name (3+)".
RELATED_JS = r"""() => {
""" + _DQA_JS + _DEEP_TEXT_JS + r"""
  const out = [];
  const seen = new Set();
  for (const card of _dqa(document, 'article, lst-related-list-view-manager, lst-related-list-container')) {
    const head = _dqa(card, 'h2')[0] || _dqa(card, 'h3')[0];
    if (!head) continue;
    const title = _deepText(head).replace(/\s+/g, ' ').trim();
    if (!title || seen.has(title)) continue;
    seen.add(title);
    // Every genuine related list ends in "(N)" or "(3+)"; the hover preview
    // panels nested inside the page never do. That is the discriminator.
    const anchors = _dqa(card, 'a[href]').map(a => [_deepText(a).slice(0, 44),
                                                    (a.getAttribute('href')||'').slice(0, 110)]);
    out.push({
      title: title.slice(0, 70),
      isList: /\(\d+\+?\)\s*$/.test(title),
      links: _dqa(card, "a[href*='/lightning/r/']").length,
      anchors: anchors.slice(0, 8),
    });
  }
  return out;
}"""

# Anything that looks like a file / attachment / download target.
FILES_JS = r"""() => {
""" + _DQA_JS + _DEEP_TEXT_JS + r"""
  const out = [];
  const push = (why, el, href) => out.push([why, _deepText(el).slice(0, 50), (href||'').slice(0, 130)]);

  // 1. anything whose href smells like Salesforce content delivery
  for (const a of _dqa(document, 'a[href]')) {
    const h = a.getAttribute('href') || '';
    if (/sfc\/servlet|contentdocument|contentversion|\/sfc\/|download|filePreview|\/file-asset\//i.test(h)) {
      push('href', a, h);
    }
  }
  // 2. everything inside the Notes & Attachments / Files cards, whatever it is
  for (const card of _dqa(document, 'article')) {
    const head = _dqa(card, 'h2')[0] || _dqa(card, 'h3')[0];
    if (!head) continue;
    const t = _deepText(head);
    if (!/attachment|notes|files/i.test(t)) continue;
    for (const a of _dqa(card, 'a[href]')) push('in-card', a, a.getAttribute('href'));
    for (const b of _dqa(card, 'button')) push('card-btn', b, '');
    for (const im of _dqa(card, 'img[src]')) push('card-img', im, im.getAttribute('src'));
  }
  return out.slice(0, 50);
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
    if arg and arg.startswith(("/", "http")):
        return ("(from argv)", arg)
    db = paths().db
    if not db.is_file():
        return None
    con = sqlite3.connect(f"file:{db}?mode=ro", uri=True)
    try:
        if arg:  # a record name - find it among what we already scraped
            hits = con.execute(
                "SELECT item_id, subject, folder_id, raw_meta_json FROM items "
                "WHERE account_id=? AND source='salesforce' AND subject LIKE ? "
                "ORDER BY length(subject) LIMIT 8",
                (ACCOUNT, f"%{arg}%"),
            ).fetchall()
            if not hits:
                print(f"no stored record matching {arg!r}")
                return None
            if len(hits) > 1:
                print(f"{len(hits)} matches for {arg!r}; using the first:")
                for h in hits:
                    print(f"    {h[1]}  [{h[2]}]")
            item_id, subject, _folder, meta_json = hits[0]
            try:
                meta = json.loads(meta_json or "{}")
            except Exception:
                meta = {}
            return (subject or item_id,
                    meta.get("record_url") or f"/lightning/r/{item_id}/view")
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

        # Lightning renders related lists only as they are scrolled into view.
        # Without this the page reports ~4 of its ~10 cards and zero files.
        print("scrolling to force lazy related lists…")
        last = -1
        for i in range(14):
            await page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
            await page.wait_for_timeout(1200)
            height = await page.evaluate("document.body.scrollHeight")
            cards = await page.evaluate(
                "(() => {" + _DQA_JS + " return _dqa(document, 'article').length; })()")
            if height == last and i > 3:
                break
            last = height
        print(f"  bottom-scroll settled: {cards} article cards")

        # Each card loads its own rows only when it comes into view, so walk
        # them one at a time - scrolling to the bottom is not enough.
        count_js = "(() => {" + _DQA_JS + " return _dqa(document, 'article').length; })()"
        ncards = await page.evaluate(count_js)
        for i in range(ncards):
            await page.evaluate(
                "(i) => {" + _DQA_JS +
                " const c = _dqa(document, 'article')[i];"
                " if (c) c.scrollIntoView({block: 'center'}); }", i)
            await page.wait_for_timeout(450)
        await page.wait_for_timeout(2500)
        print(f"  walked {ncards} cards into view\n")

        counts = await page.evaluate(PROBE_JS, CANDIDATES)
        print("=== structure counts (shadow-piercing) ===")
        for k in CANDIDATES:
            print(f"  {counts.get(k, 0):>6}  {k}")

        secs = await page.evaluate(SECTIONS_JS)
        print(f"\n=== layout sections ({len(secs)}) ===")
        for sec in secs:
            print(f"  {sec['fields']:>3} fields  [{sec['via']}] {sec['title']}")

        fields = await page.evaluate(FIELDS_JS)
        filled = [f for f in fields if f[1]]
        print(f"\n=== fields ({len(fields)} found, {len(filled)} with a value) ===")
        for lab, val in fields:
            print(f"  {lab[:34]!r:38} = {val[:70]!r}")

        rel = await page.evaluate(RELATED_JS)
        real = [r for r in rel if r["isList"]]
        print(f"\n=== related lists ({len(real)} real, {len(rel) - len(real)} preview panels) ===")
        for r in real:
            print(f"\n  {r['title']}   ({r['links']} record links)")
            for text, href in r["anchors"]:
                print(f"      {text!r:46} {href}")

        files = await page.evaluate(FILES_JS)
        print(f"\n=== files / attachments ({len(files)}) ===")
        for why, name, href in files:
            print(f"  [{why:8}] {name!r:40} {href}")

        out = paths().logs / f"{ACCOUNT}-salesforce-record-account.html"
        try:
            out.write_text(await page.content(), encoding="utf-8", errors="replace")
            print(f"\ndumped: {out.name}")
        except Exception as e:
            print(f"\ndump failed: {e}")
    return 0


if __name__ == "__main__":
    sys.exit(asyncio.run(main()))
