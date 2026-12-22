r"""Diagnostic: pin Outlook's READING PANE - attachments, sender address, To/Cc, date.

ms_check.py showed messages saved with no attachments at all, and most with no
sender address, recipients or date: the reading-pane selectors were never
pinned against the real page. This opens the mail, finds a message the list
marks "Has attachments" (or one whose row holds the words you give), opens it,
and prints what it FINDS for a battery of candidate structures rather than
assuming any one. Then it tries the download new Outlook offers - the file's
"More actions" menu, then a right-click - and reports the name and size of
what came down; that file is deleted straight away. Nothing in the mailbox
changes, except that the opened message counts as read, as when the scraper
opens it. The whole page is saved to logs\ to pin the rest by eye.

  ...\python.exe outlook_diag_pane.py
  ...\python.exe outlook_diag_pane.py "words from the subject"
  ...\python.exe outlook_diag_pane.py --account <company>

Also part of `m365-lake check <company>` (menu: c).
"""
from __future__ import annotations

import asyncio
import re
import sqlite3
import sys

from m365_lake.config import paths, surface_url
from m365_lake.dates import to_iso
from m365_lake.scrapers import outlook as ol
from m365_lake.scrapers import outlook_selectors as sel

# Every rendered row: its ids and aria-label, in document order (= nth()).
ROWS_JS = "() => Array.from(document.querySelectorAll(" + repr(ol._ROW_CSS) + r""")).map(e => ({
  convid: e.getAttribute('data-convid') || '', itemid: e.getAttribute('data-itemid') || '',
  id: e.id || '', aria: e.getAttribute('aria-label') || '', text: (e.innerText || '').slice(0, 200)
}))"""

PANE_JS = r"""() => {
  const SKIP = "[role='tree'], [aria-label*='Message list' i], div[role='option'][data-convid], div[role='option'][data-itemid]";
  const BODY = "[aria-label='Message body' i], div[id^='UniqueMessageBody'], div[class^='rps_'], div[class*=' rps_']";
  const skip = e => !!e.closest(SKIP);
  const inBody = e => !!e.closest(BODY);
  const cut = (s, n) => (s || '').replace(/\s+/g, ' ').trim().slice(0, n);
  const own = e => cut(Array.from(e.childNodes).filter(n => n.nodeType === 3).map(n => n.textContent).join(' '), 120);
  const desc = e => {
    let s = e.tagName.toLowerCase();
    const r = e.getAttribute('role'); if (r) s += `[role=${r}]`;
    const a = e.getAttribute('aria-label'); if (a) s += `[aria-label="${cut(a, 50)}"]`;
    const t = e.getAttribute('data-testid'); if (t) s += `[data-testid=${t}]`;
    const h = e.getAttribute('aria-haspopup'); if (h) s += `[aria-haspopup=${h}]`;
    if (e.id && e.id.length < 40) s += '#' + e.id;
    const c = (typeof e.className === 'string' ? e.className : '').split(/\s+/).filter(Boolean).slice(0, 2);
    if (c.length) s += '.' + c.join('.');
    return s;
  };
  const path = e => {
    const out = []; let p = e.parentElement;
    while (p && out.length < 5) {
      if (p.getAttribute('role') || p.getAttribute('aria-label') || p.getAttribute('data-testid')) out.push(desc(p));
      p = p.parentElement;
    }
    return out.join(' < ');
  };
  const show = e => ({el: desc(e), text: own(e) || cut(e.innerText, 100), title: cut(e.getAttribute('title'), 100), path: path(e)});
  const all = Array.from(document.body.querySelectorAll('*')).filter(e => !skip(e));
  const out = {roots: {}, body: {}, emails: [], dates: [], tocc: [], files: [], images: {}, iframes: 0,
               aria: [], testids: []};

  for (const s of ["[role='main']", "#ReadingPaneContainerId", "[aria-label='Reading Pane' i]",
                   "[data-app-section='ReadingPane']", "[role='article']", "[aria-label^='Email message' i]"])
    out.roots[s] = document.querySelectorAll(s).length;
  for (const s of BODY.split(', ')) out.body[s] = document.querySelectorAll(s).length;

  const EMAIL = /[\w.+'-]+@[\w-]+(\.[\w-]+)+/;
  const seenE = new Set();
  for (const e of all) {
    if (out.emails.length >= 25) break;
    const hay = [own(e), e.getAttribute('title') || '', e.getAttribute('aria-label') || ''].join(' | ');
    if (!EMAIL.test(hay) || inBody(e)) continue;
    const k = desc(e) + hay; if (seenE.has(k)) continue; seenE.add(k);
    out.emails.push(show(e));
  }
  const DATE = /\b(Mon|Tue|Wed|Thu|Fri|Sat|Sun)[a-z]*\b.*\d|\b\d{1,2}\/\d{1,2}\/\d{2,4}\b|\b\d{1,2}:\d{2}\s*(AM|PM)\b/i;
  for (const e of all) {
    if (out.dates.length >= 20) break;
    const t = own(e) || e.getAttribute('title') || '';
    if (t.length > 80 || !DATE.test(t) || inBody(e)) continue;
    out.dates.push(show(e));
  }
  for (const e of all) {
    if (out.tocc.length >= 12) break;
    const t = own(e), a = e.getAttribute('aria-label') || '';
    if (!/^(To|Cc|Bcc)\s*:?$/i.test(t) && !/^(To|Cc|Bcc)\b/i.test(a)) continue;
    if (inBody(e)) continue;
    const box = e.parentElement || e;
    out.tocc.push({...show(e), around: cut(box.innerText, 200)});
  }
  const FILE = /[^\\/:*?"<>|\n]{1,120}\.(pdf|docx?|xlsx?|xlsm|pptx?|csv|txt|png|jpe?g|gif|bmp|zip|msg|eml|ics|html?|rtf|tiff?|heic|mp4|mov|wav|mp3|vsdx?)\b/i;
  const tiles = [];
  for (const e of all) {
    if (out.files.length >= 12) break;
    const hay = e.getAttribute('aria-label') || e.getAttribute('title') || own(e);
    if (!hay || !FILE.test(hay) || inBody(e)) continue;
    const tile = e.closest("[role='option'], [role='listitem'], [role='button'], button, [role='group']") || e;
    if (tiles.includes(tile)) continue;
    const idx = tiles.length; tiles.push(tile);
    tile.setAttribute('data-diag-tile', String(idx));
    let menu = Array.from(tile.querySelectorAll("button, [role='button']")).find(b => b !== tile &&
      (b.getAttribute('aria-haspopup') || /more|action|option/i.test(b.getAttribute('aria-label') || '')));
    if (!menu && tile.parentElement)
      menu = Array.from(tile.parentElement.querySelectorAll(":scope > button, :scope > [role='button'], :scope > * > button"))
        .find(b => b !== tile && !tile.contains(b) && (b.getAttribute('aria-haspopup') || /more|action|option/i.test(b.getAttribute('aria-label') || '')));
    if (menu) menu.setAttribute('data-diag-menu', String(idx));
    out.files.push({...show(e), tile: desc(tile), menu: menu ? desc(menu) : '',
      buttons: Array.from(tile.querySelectorAll("button, [role='button']")).slice(0, 6).map(desc)});
  }
  for (const img of document.querySelectorAll('img')) {
    if (skip(img)) continue;
    const src = img.getAttribute('src') || '';
    const kind = src.startsWith('data:') ? 'data:' : src.startsWith('cid:') ? 'cid:' :
                 src.startsWith('blob:') ? 'blob:' : (src.match(/^https?:\/\/([^/]+)/) || [, 'other'])[1];
    const k = (inBody(img) ? 'in body: ' : 'outside body: ') + kind;
    out.images[k] = (out.images[k] || 0) + 1;
  }
  out.iframes = document.querySelectorAll('iframe').length;
  const seenA = new Set(), seenT = new Set();
  for (const e of all) {
    if (inBody(e)) continue;
    const a = e.getAttribute('aria-label');
    if (a && out.aria.length < 100) {
      const k = e.tagName + (e.getAttribute('role') || '') + cut(a, 70);
      if (!seenA.has(k)) { seenA.add(k); out.aria.push(`${e.tagName.toLowerCase()}${e.getAttribute('role') ? '[role=' + e.getAttribute('role') + ']' : ''}  "${cut(a, 70)}"`); }
    }
    const t = e.getAttribute('data-testid');
    if (t && !seenT.has(t) && out.testids.length < 60) { seenT.add(t); out.testids.push(t); }
  }
  return out;
}"""

MENU_JS = r"""() => {
  const items = Array.from(document.querySelectorAll("[role='menuitem'], [role='menuitemradio'], [role='menuitemcheckbox']"))
    .filter(e => e.getClientRects().length);
  let dl = null;
  const names = items.map(e => {
    const t = (e.innerText || e.getAttribute('aria-label') || '').replace(/\s+/g, ' ').trim();
    if (!dl && /^download$/i.test(t)) dl = e;
    return t;
  });
  document.querySelectorAll('[data-diag-dl]').forEach(e => e.removeAttribute('data-diag-dl'));
  if (dl) dl.setAttribute('data-diag-dl', '1');
  return names;
}"""


def _account(argv: list[str]) -> str | None:
    if "--account" in argv:
        i = argv.index("--account")
        return argv[i + 1] if i + 1 < len(argv) else None
    try:
        con = sqlite3.connect(f"file:{paths().db}?mode=ro", uri=True)
        try:
            row = con.execute("SELECT account_id FROM items WHERE source='outlook' GROUP BY account_id "
                              "ORDER BY COUNT(*) DESC LIMIT 1").fetchone()
        finally:
            con.close()
        if row:
            return row[0]
    except Exception:
        pass
    found = sorted(p.parent.name for p in paths().root.glob("profiles/*/storage_state.json"))
    return found[0] if found else None


def _p(*a) -> None:
    print(*a, flush=True)


async def _try_download(page, account: str, idx: int) -> bool:
    """The file's own menu, then a right-click: is there a Download, and does it deliver?"""
    tile = page.locator(f'[data-diag-tile="{idx}"]').first
    menu = page.locator(f'[data-diag-menu="{idx}"]').first
    ways = []
    if await menu.count():
        ways.append(("its menu button", lambda: menu.click(timeout=3000)))
    ways.append(("right-click", lambda: tile.click(button="right", timeout=3000)))
    for how, open_menu in ways:
        try:
            await tile.hover(timeout=2000)
        except Exception:
            pass
        try:
            await open_menu()
        except Exception as e:
            _p(f"  {how}: could not click ({str(e).splitlines()[0][:90]})")
            continue
        await page.wait_for_timeout(900)
        names = await page.evaluate(MENU_JS)
        _p(f"  {how}: menu = {names or '(no menu opened)'}")
        dl_item = page.locator('[data-diag-dl="1"]').first
        if await dl_item.count():
            try:
                async with page.expect_download(timeout=25_000) as di:
                    await dl_item.click(timeout=3000)
                d = await di.value
                tmp = paths().downloads(account) / f"diag-{d.suggested_filename}"
                await d.save_as(str(tmp))
                size = tmp.stat().st_size
                tmp.unlink(missing_ok=True)
                _p(f"  DOWNLOAD OK via {how}: {d.suggested_filename!r}, {size:,} bytes (deleted again)")
                return True
            except Exception as e:
                _p(f"  {how}: Download clicked but no file came ({str(e).splitlines()[0][:90]})")
        await page.keyboard.press("Escape")
        await page.wait_for_timeout(400)
    return False


async def probe(page, account: str, words: str) -> int:
    """Everything after the mail has loaded; split out so a test can drive it."""
    want = words.lower()
    _p("\n=== MESSAGE LIST ROWS ===")
    target = None
    rows: list[dict] = []
    for _ in range(25):
        rows = await page.evaluate(ROWS_JS)
        for i, r in enumerate(rows):
            hay = (r["aria"] + " " + r["text"]).lower()
            if (want and want in hay) or (not want and "has attachments" in hay):
                target = (i, r)
                break
        if target or not await page.evaluate(ol._SCROLL_JS):
            break
        await page.wait_for_timeout(600)
    n = len(rows)
    _p(f"  rendered: {n}; with data-convid {sum(1 for r in rows if r['convid'])}, data-itemid "
       f"{sum(1 for r in rows if r['itemid'])}, id {sum(1 for r in rows if r['id'])}, "
       f"none {sum(1 for r in rows if not (r['convid'] or r['itemid']))}")
    for r in rows[:3]:
        _p(f"  row aria: {r['aria'][:150]!r}")
        _p(f"  row text: {r['text'].splitlines()[:6]}")
    if not target:
        if not rows:
            _p("  no message rows found - nothing to open")
            return 1
        wanted = repr(words) if words else '"Has attachments"'
        _p(f"  no row matched {wanted}; opening the first row")
        target = (0, rows[0])
    i, r = target
    _p(f"  opening row {i}: {r['aria'][:120]!r}")
    await page.locator(ol._ROW_CSS).nth(i).click(timeout=5000)
    await page.wait_for_timeout(3500)

    found = await page.evaluate(PANE_JS)
    _p("\n=== CANDIDATE SELECTORS (count on the page) ===")
    for name in ("MESSAGE_SUBJECT", "MESSAGE_SENDER_NAME", "MESSAGE_SENDER_ADDRESS", "MESSAGE_TIMESTAMP",
                 "MESSAGE_RECIPIENT_TO", "MESSAGE_RECIPIENT_CC", "MESSAGE_BODY", "ATTACHMENT_ROW",
                 "ATTACHMENT_DOWNLOAD"):
        counts = []
        for s in getattr(sel, name):
            try:
                counts.append(f"{await page.locator(s).count()}")
            except Exception:
                counts.append("err")
        _p(f"  {name:<24}{' / '.join(counts)}")
    _p(f"  pane roots: {found['roots']}")
    _p(f"  body boxes: {found['body']}")

    for title, key in (("ADDRESSES (outside the body)", "emails"), ("DATES / TIMES", "dates"),
                       ("TO / CC LABELS", "tocc"), ("FILE NAMES (attachment tiles)", "files")):
        _p(f"\n=== {title} ===")
        if not found[key]:
            _p("  (none)")
        for f in found[key]:
            _p(f"  {f['el']}")
            _p(f"      text={f['text']!r}" + (f"  title={f['title']!r}" if f['title'] else ""))
            if f.get("around"):
                _p(f"      around={f['around']!r}")
            if key == "files":
                _p(f"      tile={f['tile']}")
                _p(f"      menu={f['menu'] or '(none found)'}  buttons={f['buttons']}")
            _p(f"      in: {f['path']}")

    _p("\n=== PICTURES ===")
    _p(f"  img by source: {found['images'] or '(none)'}; iframes: {found['iframes']}")

    _p("\n=== WHAT THE SCRAPER READS (its own reader) ===")
    parsed = ol._parse_row_aria(r["aria"], ol._sender_from_inner(r["text"]), r["text"])
    _p(f"  from the list row: subject={parsed['subject']!r}  date={parsed['date']!r} -> {to_iso(parsed['date'])}")
    body = await ol._read_body(page, account)
    _p(f"  body: {len(body)} chars - {body[:120]!r}")
    pane = await ol._read_pane(page, "has attachments" in r["aria"].lower())
    _p(f"  found the body: {pane.get('found_body')}   found the message box: {pane.get('found_box')}")
    _p(f"  sender: {pane.get('sender_name')!r} <{pane.get('sender_address') or '?'}>")
    _p(f"  to: {(pane.get('to') or [])[:8]}")
    _p(f"  cc: {(pane.get('cc') or [])[:8]}")
    _p(f"  dates seen: {[(d, to_iso(d)) for d in (pane.get('dates') or [])[:4]]}")
    files = pane.get("files") or []
    _p(f"  attachments: {[ol._tile_file_name(f) for f in files] or '(none found)'}")

    _p("\n=== DOWNLOAD TRY (first file) ===")
    got = False
    if files:
        dl = await ol._download_tile(page, files[0]["idx"])
        if dl is not None:
            tmp = paths().downloads(account) / f"diag-{dl.suggested_filename}"
            await dl.save_as(str(tmp))
            _p(f"  DOWNLOAD OK (the scraper's way): {dl.suggested_filename!r}, "
               f"{tmp.stat().st_size:,} bytes (deleted again)")
            tmp.unlink(missing_ok=True)
            got = True
        else:
            _p("  the scraper's way: no file came")
    if not got and found["files"]:
        _p("  trying the tiles this probe found instead:")
        found = await page.evaluate(PANE_JS)       # marks them afresh
        await _try_download(page, account, 0)
    elif not files and not found["files"]:
        _p("  no file tile found to try")

    _p("\n=== aria-labels outside the body (first 100) ===")
    for a in found["aria"]:
        _p(f"  {a}")
    _p(f"\n=== data-testid values === {found['testids'] or '(none)'}")
    return 0


async def main() -> int:
    from m365_lake.browser import BrowserSession, goto_or_fail

    argv = sys.argv[1:]
    account = _account(argv)
    if not account:
        _p("no company found - sign in first")
        return 2
    words = " ".join(a for i, a in enumerate(argv)
                     if a != "--account" and (i == 0 or argv[i - 1] != "--account"))
    url = surface_url(account, "outlook")
    _p(f"company: {account}; opening {url}")
    async with BrowserSession(account, headless=True) as bs:
        page = await bs.new_page()
        await goto_or_fail(page, url)
        await page.wait_for_timeout(8000)
        try:
            rc = await probe(page, account, words)
        finally:
            out = paths().logs / f"{account}-outlook-pane.html"
            out.parent.mkdir(parents=True, exist_ok=True)
            try:
                out.write_text(await page.content(), encoding="utf-8", errors="replace")
                _p(f"\npage saved: {out}")
            except Exception:
                pass
    return rc


if __name__ == "__main__":
    sys.exit(asyncio.run(main()))
