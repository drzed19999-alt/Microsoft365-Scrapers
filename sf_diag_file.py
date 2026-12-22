r"""Diagnostic: can we download a Salesforce file directly, without the UI?

The record page's attachment card carries a thumbnail whose URL contains the
ContentVersion id (068...). Salesforce serves the real bytes from
  /sfc/servlet.shepherd/version/download/<versionId>
and the document from
  /sfc/servlet.shepherd/document/download/<documentId>
Both are tried here with the browser's own session, reporting status, type,
filename and size. Nothing is written to disk.

  ...\python.exe sf_diag_file.py "Shobha Iyengar"
"""
from __future__ import annotations

import asyncio
import re
import sys

from m365_lake.browser import BrowserSession
from m365_lake.config import paths, salesforce_landings
from m365_lake.scrapers.salesforce import _DQA_JS, _looks_like_login
from sf_diag_record import _DEEP_TEXT_JS, ACCOUNT, _pick_record

FIND_JS = r"""() => {
""" + _DQA_JS + _DEEP_TEXT_JS + r"""
  const out = [];
  for (const card of _dqa(document, 'article')) {
    const head = _dqa(card, 'h2')[0] || _dqa(card, 'h3')[0];
    if (!head) continue;
    if (!/attachment|notes|file/i.test(_deepText(head))) continue;
    for (const a of _dqa(card, "a[href*='ContentDocument']")) {
      out.push({kind: 'doc', text: _deepText(a), url: a.href});
    }
    for (const im of _dqa(card, 'img[src]')) {
      const src = im.src || '';
      if (/renditionDownload|shepherd/i.test(src)) out.push({kind: 'rendition', text: '', url: src});
    }
  }
  // de-duplicate: the same card is reachable through nested <article>s
  const seen = new Set();
  return out.filter(o => !seen.has(o.kind + o.url) && seen.add(o.kind + o.url));
}"""


async def main() -> int:
    landings = salesforce_landings(ACCOUNT)
    if not landings:
        print("no salesforce landing - bridge the session first")
        return 2
    origin = "/".join(landings[0].split("/")[:3])

    rec = _pick_record(sys.argv[1] if len(sys.argv) > 1 else None)
    if rec is None:
        return 2
    name, path = rec
    url = path if path.startswith("http") else origin + path

    async with BrowserSession(ACCOUNT, headless=True) as bs:
        page = await bs.new_page()
        await page.goto(url, wait_until="domcontentloaded", timeout=60_000)
        await page.wait_for_timeout(9000)
        if _looks_like_login(page.url):
            print(f"SESSION DEAD: {page.url}")
            return 3
        print(f"record: {name!r}\n{page.url}\n")

        for i in range(14):  # walk the cards in so the attachments list renders
            await page.evaluate(
                "(i) => {" + _DQA_JS +
                " const c = _dqa(document, 'article')[i]; if (c) c.scrollIntoView({block:'center'}); }", i)
            await page.wait_for_timeout(400)
        await page.wait_for_timeout(2000)

        found = await page.evaluate(FIND_JS)
        print(f"=== attachment card contents ({len(found)}) ===")
        for f in found:
            print(f"  [{f['kind']:9}] {f['text'][:46]!r:48} {f['url'][:120]}")

        doc_ids = {m.group(1) for f in found
                   for m in [re.search(r"/ContentDocument/(\w{15,18})", f["url"])] if m}
        ver_ids = {m.group(1) for f in found
                   for m in [re.search(r"versionId=(\w{15,18})", f["url"])] if m}
        print(f"\nContentDocument ids: {sorted(doc_ids) or 'none'}")
        print(f"ContentVersion ids:  {sorted(ver_ids) or 'none'}")

        file_host = origin.replace("lightning.force.com", "file.force.com")
        tries = [(f"{file_host}/sfc/servlet.shepherd/version/download/{v}", f"version {v}")
                 for v in sorted(ver_ids)]
        tries += [(f"{file_host}/sfc/servlet.shepherd/document/download/{d}", f"document {d}")
                  for d in sorted(doc_ids)]

        print(f"\n=== download attempts (host {file_host}) ===")
        if not tries:
            print("  nothing to try - no ids found")
        for target, label in tries:
            try:
                resp = await page.context.request.get(target, timeout=60_000)
                body = await resp.body()
                ctype = resp.headers.get("content-type", "?")
                disp = resp.headers.get("content-disposition", "")
                fname = ""
                m = re.search(r'filename\*?=(?:UTF-8\'\')?"?([^";]+)', disp)
                if m:
                    fname = m.group(1)
                looks_html = body[:15].lstrip().lower().startswith(b"<!doctype") or b"<html" in body[:400].lower()
                verdict = "HTML (probably a login/error page)" if looks_html else "BINARY - real file"
                print(f"  {label}")
                print(f"      {resp.status}  {ctype}  {len(body):,} bytes  filename={fname!r}")
                print(f"      -> {verdict}")
            except Exception as e:
                print(f"  {label}\n      FAILED: {e}")
    return 0


if __name__ == "__main__":
    sys.exit(asyncio.run(main()))
