r"""One-shot Salesforce diagnostic — why does page.evaluate see 0 rows when the
DOM dump has 23?

Opens the Account list view with the saved session and, every 3s for ~36s,
reports for EVERY frame: the frame URL and how many tr[data-row-key-value] rows
it has (or the exact evaluate error). Then prints how many rows the serialized
content() holds. This tells us whether the rows live in a child frame, or
whether evaluate is throwing (execution context destroyed) rather than really
returning 0.

Run on the box:
  & "$env:USERPROFILE\Microsoft365-Scrapers\.venv\Scripts\python.exe" \
      "$env:USERPROFILE\Microsoft365-Scrapers\sf_diag.py"
"""
from __future__ import annotations

import asyncio
import re
import sys

from m365_lake.browser import BrowserSession
from m365_lake.config import paths, salesforce_landings

ACCOUNT = "biodesix"
ROW_JS = "() => document.querySelectorAll('tr[data-row-key-value]').length"

# Battery: compare a flat querySelectorAll against a shadow-piercing deep walk
# and against <template> content, to locate where the 23 rows actually live.
BATTERY_JS = r"""() => {
  const q = s => { try { return document.querySelectorAll(s).length; } catch(e){ return -1; } };
  function deep(sel){
    let n = 0; const seen = new Set();
    (function walk(root){
      try { n += root.querySelectorAll(sel).length; } catch(e){}
      root.querySelectorAll('*').forEach(e => {
        if (e.shadowRoot && !seen.has(e.shadowRoot)) { seen.add(e.shadowRoot); walk(e.shadowRoot); }
      });
    })(document);
    return n;
  }
  let tmplRows = 0;
  document.querySelectorAll('template').forEach(t => {
    try { tmplRows += t.content.querySelectorAll('[data-row-key-value]').length; } catch(e){}
  });
  const shadowHosts = [...document.querySelectorAll('*')].filter(e => e.shadowRoot).length;
  return {
    flat_tr_key: q('tr[data-row-key-value]'),
    flat_any_key: q('[data-row-key-value]'),
    deep_tr_key: deep('tr[data-row-key-value]'),
    deep_any_key: deep('[data-row-key-value]'),
    templates: q('template'),
    tmpl_rows: tmplRows,
    shadow_hosts: shadowHosts,
  };
}"""


async def main() -> int:
    ss = paths().storage_state(ACCOUNT)
    if not ss.is_file():
        print(f"no storage_state for {ACCOUNT} at {ss}")
        return 2
    landings = salesforce_landings(ACCOUNT)
    if not landings:
        print("no salesforce landing discovered — bridge the session first")
        return 2
    origin = "/".join(landings[0].split("/")[:3])
    url = f"{origin}/lightning/o/Account/list?filterName=__Recent"
    print(f"origin={origin}")
    print(f"opening {url}\n")

    # Use BrowserSession so the launch (proxy/--no-proxy-server, channel,
    # storage_state) is identical to the real scraper.
    async with BrowserSession(ACCOUNT, headless=True) as bs:
        page = await bs.new_page()
        await page.goto(url, wait_until="domcontentloaded", timeout=60_000)

        print(f"{'t':>4} {'content':>7} {'flatTr':>6} {'locator':>7} {'deepTr':>6} "
              f"{'deepAny':>7} {'tmpl':>4} {'tmplRows':>8} {'shadow':>6}")
        for step in range(10):
            await page.wait_for_timeout(4000)
            t = (step + 1) * 4
            content = await page.content()
            c_rows = len(re.findall(r'data-row-key-value="\w{15,18}"', content))
            try:
                bat = await page.evaluate(BATTERY_JS)
            except Exception as e:
                print(f"t={t:>2}s  battery THREW: {str(e).splitlines()[0][:70]}")
                continue
            try:
                loc = await page.locator("tr[data-row-key-value]").count()
            except Exception:
                loc = "ERR"
            print(f"{t:>3}s {c_rows:>7} {bat['flat_tr_key']:>6} {str(loc):>7} "
                  f"{bat['deep_tr_key']:>6} {bat['deep_any_key']:>7} "
                  f"{bat['templates']:>4} {bat['tmpl_rows']:>8} {bat['shadow_hosts']:>6}")

        # Show one real row's live outerHTML via whichever path finds it.
        sample = await page.evaluate(r"""() => {
          function deepFind(){
            const seen=new Set(); let hit=null;
            (function walk(root){
              if(hit) return;
              const el = root.querySelector('tr[data-row-key-value]');
              if(el){ hit=el; return; }
              root.querySelectorAll('*').forEach(e=>{ if(e.shadowRoot && !seen.has(e.shadowRoot)){seen.add(e.shadowRoot); walk(e.shadowRoot);} });
            })(document);
            return hit ? hit.outerHTML.slice(0,200) : '(none found even deep)';
          }
          return deepFind();
        }""")
        print("\nfirst deep row sample:\n" + sample)
    return 0


if __name__ == "__main__":
    sys.exit(asyncio.run(main()))
