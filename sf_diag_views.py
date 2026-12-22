r"""Diagnostic: enumerate the list views available per object, to find the "All" one.

For each object it opens /lightning/o/<obj>/list, opens the list-view picker, and
prints every view option it can read (Playwright locators pierce the open shadow
DOM the datatable lives in). It also reports which control opened the picker and
any anchors carrying a filterName, and dumps the page so the picker markup can be
pinned if the option labels aren't enough.

Run on the box:
  & "$env:USERPROFILE\Microsoft365-Scrapers\.venv\Scripts\python.exe" \
      "$env:USERPROFILE\Microsoft365-Scrapers\sf_diag_views.py"
"""
from __future__ import annotations

import asyncio
import re
import sys

from m365_lake.browser import BrowserSession
from m365_lake.config import paths, salesforce_landings

ACCOUNT = "biodesix"
OBJECTS = ("Account", "Contact")


async def _open_picker(page) -> str:
    """Try several ways to open the list-view picker; return a label for the one that worked."""
    candidates = [
        ("role=button name~=List View Controls", page.get_by_role("button", name=re.compile("list view controls", re.I))),
        ("role=button name~=Select a List View", page.get_by_role("button", name=re.compile("select a list view", re.I))),
        ("role=button name~=List Views", page.get_by_role("button", name=re.compile("list views", re.I))),
        ("button[title*=List View]", page.locator('button[title*="List View" i]')),
        ("role=button name=Recently Viewed", page.get_by_role("button", name=re.compile(r"^recently viewed", re.I))),
    ]
    for label, loc in candidates:
        try:
            if await loc.count() == 0:
                continue
            await loc.first.click(timeout=4000)
            await page.wait_for_timeout(1500)
            if await page.get_by_role("option").count() > 0:
                return f"opened via {label}"
            # some orgs render views as menuitems/links instead of options
            if await page.locator('a[href*="filterName="]').count() > 0:
                return f"opened via {label} (links)"
        except Exception as e:
            print(f"      (candidate {label} failed: {str(e).splitlines()[0][:50]})")
    return "could NOT open picker with any known control"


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
        for obj in OBJECTS:
            url = f"{origin}/lightning/o/{obj}/list"
            print(f"\n==== {obj} ====\n{url}")
            try:
                await page.goto(url, wait_until="domcontentloaded", timeout=60_000)
            except Exception as e:
                print(f"  nav failed: {str(e).splitlines()[0][:70]}")
                continue
            await page.wait_for_timeout(8000)  # let the header + picker render
            print(f"  landed: {page.url}")

            opened = await _open_picker(page)
            print(f"  {opened}")

            # Enumerate option labels (role=option), pierce shadow via locators.
            async def enum(tag: str):
                try:
                    opts = await page.get_by_role("option").all_inner_texts()
                except Exception:
                    opts = []
                opts = [o.strip() for o in opts if o.strip()]
                print(f"  options {tag} ({len(opts)}):")
                for o in opts[:60]:
                    mark = "  <== ALL?" if o.lower().startswith("all") or "all " in o.lower() else ""
                    print(f"      - {o!r}{mark}")
                return opts

            await enum("initial")

            # The picker shows only pinned + recent; a search box reveals the rest,
            # including Salesforce's default "All Accounts"/"All Contacts" system views.
            searched = False
            for finder in (
                page.get_by_placeholder(re.compile("search list", re.I)),
                page.get_by_role("combobox"),
                page.locator('input[type="search"]'),
            ):
                try:
                    if await finder.count() == 0:
                        continue
                    box = finder.first
                    await box.click(timeout=3000)
                    await box.fill("All")
                    await page.wait_for_timeout(2000)
                    searched = True
                    print("  (typed 'All' into picker search)")
                    await enum("after search 'All'")
                    break
                except Exception as e:
                    print(f"      (search via one finder failed: {str(e).splitlines()[0][:50]})")
            if not searched:
                print("  (no picker search box found to type into)")

            # Any anchors that carry a filterName (gives the exact value to navigate to).
            links = page.locator('a[href*="filterName="]')
            n = await links.count()
            print(f"  filterName links: {n}")
            seen = set()
            for i in range(min(n, 40)):
                href = await links.nth(i).get_attribute("href")
                txt = (await links.nth(i).inner_text() or "").strip()
                m = re.search(r"filterName=([^&]+)", href or "")
                fn = m.group(1) if m else "?"
                key = (fn, txt)
                if key in seen:
                    continue
                seen.add(key)
                mark = "  <== ALL?" if txt.lower().startswith("all") or "all " in txt.lower() else ""
                print(f"      filterName={fn!r:24} text={txt!r}{mark}")

            out = paths().logs / f"{ACCOUNT}-salesforce-picker-{obj.lower()}.html"
            try:
                out.write_text(await page.content(), encoding="utf-8", errors="replace")
                print(f"  dumped: {out.name}")
            except Exception as e:
                print(f"  dump failed: {str(e).splitlines()[0][:50]}")
    return 0


if __name__ == "__main__":
    sys.exit(asyncio.run(main()))
