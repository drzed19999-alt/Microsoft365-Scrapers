"""Debug helper: open an M365 surface with a saved session and dump its DOM.

Usage:
    python scripts/dump_dom.py <account> <surface> [seconds]

surface: outlook | onedrive | people | teams
Writes the rendered HTML to ~/.m365-lake/logs/<account>-<surface>-debug.html
and prints a short structural summary (role counts, candidate row selectors).
"""
from __future__ import annotations

import asyncio
import re
import sys
from collections import Counter

from m365_lake.browser import BrowserSession
from m365_lake.config import paths, surface_url

SURFACE_URLS = {
    "outlook": lambda acc: surface_url(acc, "outlook"),
    "onedrive": lambda acc: surface_url(acc, "onedrive"),
    "people": lambda acc: surface_url(acc, "people"),
    "teams": lambda acc: surface_url(acc, "teams"),
}


async def main() -> None:
    acc = sys.argv[1]
    surface = sys.argv[2]
    wait = int(sys.argv[3]) if len(sys.argv) > 3 else 12
    url = SURFACE_URLS[surface](acc)
    print(f"opening {url} (wait {wait}s)")

    async with BrowserSession(acc, headless=True) as bs:
        page = await bs.new_page()
        await page.goto(url, wait_until="domcontentloaded", timeout=60_000)
        await page.wait_for_timeout(wait * 1000)
        print("landed on:", page.url)
        html = await page.content()
        out = paths().logs / f"{acc}-{surface}-debug.html"
        out.write_text(html, encoding="utf-8", errors="replace")
        print("saved:", out, f"({len(html)} bytes)")

        roles = Counter(re.findall(r'role="([^"]+)"', html))
        print("--- role counts ---")
        for k, n in roles.most_common(15):
            print(f"{n:4} {k}")

        # Candidate row containers.
        for sel in ("div[role='row']", "div[role='option']", "div[role='treeitem']",
                    "div[data-convid]", "[data-tid]"):
            try:
                c = await page.locator(sel).count()
            except Exception:
                c = -1
            print(f"count {sel}: {c}")


if __name__ == "__main__":
    asyncio.run(main())
