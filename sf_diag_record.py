r"""Diagnostic: pin the Salesforce RECORD DETAIL page structure.

Opens the first Account record from the list view and probes, piercing shadow
DOM, for: the detail field label/value pairs, the related-list sections and
their headers, and anything that looks like a file/attachment link. Prints what
it FINDS for a battery of candidate structures rather than assuming any one of
them, and dumps the page so the rest can be pinned by eye.

Run on the box:
  & "$env:USERPROFILE\Microsoft365-Scrapers\.venv\Scripts\python.exe" \
      "$env:USERPROFILE\Microsoft365-Scrapers\sf_diag_record.py"
  ... sf_diag_record.py "Iyengar"        # a stored record by name
  ... sf_diag_record.py --object User    # the first stored record of an object

For a page whose fields the scraper cannot read (User, Event), the census of
custom elements and the SLDS label/value pairs are what to pin from.
"""
from __future__ import annotations

import asyncio
import json
import sqlite3
import sys

from m365_lake.browser import BrowserSession
from m365_lake.config import paths, salesforce_landings
from m365_lake.scrapers.salesforce import (_ARTICLE_COUNT_JS, _DEEP_TEXT_JS, _DQA_JS,
                                          _LAYOUT_COUNT_JS, _RECORD_JS, _RELATED_TAB_JS,
                                          _clean_value, _looks_like_login)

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

# Every custom element on the page, through the shadow roots. When a page does
# not use records-record-layout-item, this is what says what it uses instead.
CENSUS_JS = r"""() => {
""" + _DQA_JS + r"""
  const counts = {};
  for (const e of _dqa(document, '*')) {
    const t = e.tagName.toLowerCase();
    if (t.indexOf('-') > 0) counts[t] = (counts[t] || 0) + 1;
  }
  return Object.entries(counts).sort((a, b) => b[1] - a[1]).slice(0, 70);
}"""

# The design system's own label/value markup, and <dt>/<dd> pairs - the two
# other shapes Lightning detail panels are built from.
PAIRS_JS = r"""() => {
""" + _DQA_JS + _DEEP_TEXT_JS + r"""
  const slds = [];
  for (const fe of _dqa(document, '.slds-form-element')) {
    const l = _dqa(fe, '.slds-form-element__label')[0];
    const v = _dqa(fe, '.slds-form-element__static')[0] || _dqa(fe, '.slds-form-element__control')[0];
    if (!l && !v) continue;
    const host = fe.getRootNode && fe.getRootNode().host;
    slds.push([l ? _deepText(l).slice(0, 40) : '', v ? _deepText(v).slice(0, 70) : '',
               host ? host.tagName.toLowerCase() : 'document']);
  }
  const dl = [];
  for (const dt of _dqa(document, 'dt')) {
    const dd = dt.nextElementSibling;
    dl.push([_deepText(dt).slice(0, 40), dd ? _deepText(dd).slice(0, 70) : '']);
  }
  return {slds: slds.slice(0, 80), dl: dl.slice(0, 60)};
}"""

TEXT_JS = r"""(name) => {
""" + _DEEP_TEXT_JS + r"""
  const t = _deepText(document.body);
  const i = name ? t.indexOf(name) : -1;
  return {title: document.title, sample: t.slice(i > 0 ? i : 0, (i > 0 ? i : 0) + 1600)};
}"""

# Where a field sits: the ancestors of the first labelled field, tag + classes.
# The section a field belongs to is read from these, so this pins it.
CHAIN_JS = r"""() => {
""" + _DQA_JS + _DEEP_TEXT_JS + r"""
  const l = _dqa(document, '.test-id__field-label').find(x => _deepText(x));
  if (!l) return [];
  const out = [];
  for (let n = l, i = 0; n && n.nodeType === 1 && i < 16; i++) {
    const cls = typeof n.className === 'string' ? n.className : '';
    const h = n.querySelector ? n.querySelector(':scope > h3, :scope > h2, :scope > .slds-section__title') : null;
    out.push(n.tagName.toLowerCase() + (cls ? '.' + cls.trim().split(/\s+/).slice(0, 4).join('.') : '')
             + (h ? '   <- heading: ' + _deepText(h).slice(0, 40) : ''));
    const p = n.parentNode;
    n = p && p.nodeType === 11 ? p.host : p;
  }
  return out;
}"""

# Fields with no text (checkboxes, blank lookups): their markup, to read them.
EMPTY_JS = r"""() => {
""" + _DQA_JS + _DEEP_TEXT_JS + r"""
  const out = [];
  for (const v of _dqa(document, '.test-id__field-value')) {
    if (_deepText(v)) continue;
    let n = v, lab = '';
    for (let i = 0; n && i < 6 && !lab; i++) {
      const l = n.querySelector && n.querySelector('.test-id__field-label');
      if (l) lab = _deepText(l);
      n = n.parentNode;
    }
    out.push([lab, v.outerHTML.replace(/\s+/g, ' ').slice(0, 260)]);
  }
  return out.slice(0, 8);
}"""

TABS_JS = r"""() => {
""" + _DQA_JS + _DEEP_TEXT_JS + r"""
  return _dqa(document, '[role="tab"]').map(t => [_deepText(t).slice(0, 30),
    t.getAttribute('aria-selected') || '', t.tagName.toLowerCase()]);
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
    ".slds-form-element",
    ".slds-form-element__label",
    ".slds-form-element__static",
    "force-record-layout-item",
    "records-highlights2",
    "records-highlights-details-item",
]


def _pick_record(arg: str | None, obj: str | None = None) -> tuple[str, str] | None:
    """Take an Account record from the lake, or use the url passed on argv."""
    if arg and arg.startswith(("/", "http")):
        return ("(from argv)", arg)
    db = paths().db
    if not db.is_file():
        return None
    con = sqlite3.connect(f"file:{db}?mode=ro", uri=True)
    try:
        if obj:
            hit = con.execute(
                "SELECT item_id, subject, raw_meta_json FROM items "
                "WHERE account_id=? AND source='salesforce' AND folder_id=? LIMIT 1",
                (ACCOUNT, obj),
            ).fetchone()
            if not hit:
                print(f"no stored {obj} record")
                return None
            try:
                meta = json.loads(hit[2] or "{}")
            except Exception:
                meta = {}
            return (hit[1] or hit[0], meta.get("record_url") or f"/lightning/r/{hit[0]}/view")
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
        argv = sys.argv[1:]
        obj = argv[1] if len(argv) > 1 and argv[0] == "--object" else None
        rec = _pick_record(None if obj else (argv[0] if argv else None), obj)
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

        print("\n=== tabs on the page ===")
        for text, sel, tag in await page.evaluate(TABS_JS):
            print(f"  {'*' if sel == 'true' else ' '} {text!r:32} <{tag}>")

        print("\n=== ancestors of the first field (section lookup) ===")
        for line in await page.evaluate(CHAIN_JS):
            print(f"  {line}")

        print("\n=== fields with no text ===")
        for lab, html in await page.evaluate(EMPTY_JS):
            print(f"  {lab!r:34} {html}")

        # What the scraper itself reads from this page - the real scripts.
        print("\n=== WHAT THE SCRAPER READS (its own scripts) ===")
        print(f"  layout markers: {await page.evaluate(_LAYOUT_COUNT_JS)}")
        data = await page.evaluate(_RECORD_JS)
        print(f"  layout: {data.get('layout')!r}")
        for sec in data.get("sections") or []:
            print(f"  ## {sec['title']}")
            for lab, val in sec["fields"]:
                print(f"     {lab:<30} = {_clean_value(lab, val)!r}")
        print(f"  related lists: {[l['name'] for l in data.get('lists') or []]}")
        if not data.get("lists"):
            tab = await page.evaluate(_RELATED_TAB_JS)
            print(f"  Related tab: {tab or 'none on the page'}")
            if tab == "clicked":
                before = await page.evaluate(_ARTICLE_COUNT_JS)
                await page.wait_for_timeout(5000)
                after = await page.evaluate(_ARTICLE_COUNT_JS)
                more = await page.evaluate(_RECORD_JS)
                print(f"  cards {before} -> {after}; lists now: "
                      f"{[(l['name'], l['count'], len(l['rows'])) for l in more.get('lists') or []]}")

        census = await page.evaluate(CENSUS_JS)
        print(f"\n=== custom elements on the page ({len(census)} kinds, most frequent first) ===")
        for tag, n in census:
            print(f"  {n:>5}  {tag}")

        pairs = await page.evaluate(PAIRS_JS)
        print(f"\n=== SLDS label/value pairs ({len(pairs['slds'])}) ===")
        for lab, val, host in pairs["slds"]:
            print(f"  {lab!r:42} = {val!r:72} in <{host}>")
        print(f"\n=== dt/dd pairs ({len(pairs['dl'])}) ===")
        for lab, val in pairs["dl"]:
            print(f"  {lab!r:42} = {val!r}")

        text = await page.evaluate(TEXT_JS, name if not name.startswith("(") else "")
        print(f"\n=== page title: {text['title']!r} ===")
        print("=== text from the record's name on ===")
        print(text["sample"])

        files = await page.evaluate(FILES_JS)
        print(f"\n=== files / attachments ({len(files)}) ===")
        for why, name, href in files:
            print(f"  [{why:8}] {name!r:40} {href}")

        out = paths().logs / f"{ACCOUNT}-salesforce-record-{(obj or 'account').lower()}.html"
        try:
            out.write_text(await page.content(), encoding="utf-8", errors="replace")
            print(f"\ndumped: {out.name}")
        except Exception as e:
            print(f"\ndump failed: {e}")
    return 0


if __name__ == "__main__":
    sys.exit(asyncio.run(main()))
