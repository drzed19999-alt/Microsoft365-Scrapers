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

from m365_lake.config import BROWSER_CHANNEL, BROWSER_LOCALE, paths, salesforce_landings

ACCOUNT = "biodesix"
ROW_JS = "() => document.querySelectorAll('tr[data-row-key-value]').length"


async def main() -> int:
    from playwright.async_api import async_playwright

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

    async with async_playwright() as pw:
        kwargs = {"headless": True}
        if BROWSER_CHANNEL:
            kwargs["channel"] = BROWSER_CHANNEL
        try:
            browser = await pw.chromium.launch(**kwargs)
        except Exception:
            browser = await pw.chromium.launch(headless=True)
        ctx = await browser.new_context(storage_state=str(ss), locale=BROWSER_LOCALE)
        page = await ctx.new_page()
        await page.goto(url, wait_until="domcontentloaded", timeout=60_000)

        for step in range(12):
            await page.wait_for_timeout(3000)
            t = (step + 1) * 3
            # main-frame evaluate, distinguishing a thrown error from a real 0
            try:
                main_n = await page.evaluate(ROW_JS)
                main_s = str(main_n)
            except Exception as e:
                main_s = f"THREW: {str(e).splitlines()[0][:70]}"
            frames = page.frames
            line = f"t={t:>2}s  url={page.url[:55]:<55}  main={main_s}  frames={len(frames)}"
            print(line)
            if len(frames) > 1:
                for fr in frames:
                    try:
                        c = await fr.evaluate(ROW_JS)
                        c_s = str(c)
                    except Exception as e:
                        c_s = f"THREW:{str(e).splitlines()[0][:40]}"
                    tag = "MAIN" if fr is page.main_frame else "sub "
                    print(f"        [{tag}] rows={c_s:<6} {fr.url[:70]}")

        content = await page.content()
        n_content = len(re.findall(r'data-row-key-value="\w{15,18}"', content))
        print(f"\ncontent() rows: {n_content}")
        print(f"content() frames serialized? iframe tags: {content.count('<iframe')}")
        await browser.close()
    return 0


if __name__ == "__main__":
    sys.exit(asyncio.run(main()))
