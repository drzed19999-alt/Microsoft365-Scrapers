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

        for step in range(12):
            await page.wait_for_timeout(3000)
            t = (step + 1) * 3
            # main-frame evaluate, distinguishing a thrown error from a real 0
            try:
                main_s = str(await page.evaluate(ROW_JS))
            except Exception as e:
                main_s = f"THREW: {str(e).splitlines()[0][:70]}"
            frames = page.frames
            print(f"t={t:>2}s  url={page.url[:55]:<55}  main={main_s}  frames={len(frames)}")
            if len(frames) > 1:
                for fr in frames:
                    try:
                        c_s = str(await fr.evaluate(ROW_JS))
                    except Exception as e:
                        c_s = f"THREW:{str(e).splitlines()[0][:40]}"
                    tag = "MAIN" if fr is page.main_frame else "sub "
                    print(f"        [{tag}] rows={c_s:<6} {fr.url[:70]}")

        content = await page.content()
        n_content = len(re.findall(r'data-row-key-value="\w{15,18}"', content))
        print(f"\ncontent() rows: {n_content}")
        print(f"content() iframe tags: {content.count('<iframe')}")
    return 0


if __name__ == "__main__":
    sys.exit(asyncio.run(main()))
