"""Salesforce scraper — FIRST PASS: reach the org, diagnose the session, dump DOM.

Salesforce is not a Microsoft 365 surface; it's a separate product reached
through SSO from the M365 app launcher. Its session rides in the same
storage_state the Edge bridge imports (see config.salesforce_* and the
extension's DOMAINS), so no separate login is needed — but the user must have
opened Salesforce once in the bridged browser so the sid cookie exists.

This pass does NOT pin record selectors. Salesforce Lightning is a deeply
virtualized SPA and guessing selectors is exactly how you get a scraper that
reports success and stores nothing (see memory: feedback-dom-scraping). So it
navigates to the Lightning home and a few standard-object list views, saves
each rendered DOM to logs/, and reports clearly. Pin from those dumps next.
"""
from __future__ import annotations

import contextlib
import logging

from m365_lake import log_ui as ui
from m365_lake.config import paths, salesforce_cookie_domains, salesforce_landings

from .base import ScrapeContext, ScrapeReport

log = logging.getLogger("m365_lake.scrapers.salesforce")

SOURCE = "salesforce"

# Standard objects worth dumping a list view for. Lightning addresses each at
# /lightning/o/<Object>/list; __Recent is the one list view every org has.
_LIST_OBJECTS = ("Account", "Contact", "Lead", "Opportunity", "Case", "Task")

# Substrings that mean we landed on a sign-in / identity challenge, not the org.
_LOGIN_MARKERS = (
    "login.salesforce.com",
    "login.microsoftonline.com",
    "login.microsoft.com",
    "/login",
    "/secur/login",
    "identity/login",
)


def _looks_like_login(url: str) -> bool:
    low = url.lower()
    return any(m in low for m in _LOGIN_MARKERS)


async def _dump(page, account_id: str, label: str) -> str:
    """Save the current rendered DOM to logs/<account>-salesforce-<label>.html."""
    out = paths().logs / f"{account_id}-{SOURCE}-{label}.html"
    try:
        out.parent.mkdir(parents=True, exist_ok=True)
        out.write_text(await page.content(), encoding="utf-8", errors="replace")
        ui.info(SOURCE, f"  · DOM saved: {out.name}")
    except Exception as e:  # dumping is best-effort; never fail the run over it
        log.debug("could not dump %s: %s", label, e)
    return out.name


async def scrape(ctx: ScrapeContext) -> ScrapeReport:
    report = ScrapeReport(source=SOURCE)

    landings = salesforce_landings(ctx.account_id)
    if not landings:
        found = salesforce_cookie_domains(ctx.account_id)
        if found:
            msg = (
                "found Salesforce cookies but none name the org "
                f"({', '.join(found)}). Open Salesforce from the M365 app "
                "launcher once, then re-send the session bridge."
            )
        else:
            msg = (
                "no Salesforce session in this account. In the same Edge window "
                "you bridged, open Salesforce from the M365 app launcher (the "
                "'Salesforce SSO' tile), let it finish loading, then click the "
                "extension and Send again so its cookies carry over."
            )
        ui.warn(SOURCE, msg)
        report.errors.append(f"salesforce_no_session: {msg}")
        return report

    ui.info(SOURCE, f"Salesforce session found; org: {landings[0].split('/')[2]}")
    page = await ctx.browser.new_page()
    try:
        # Plain goto with our own detection — goto_or_fail only knows Microsoft
        # sign-in hosts, and we want to capture whatever we land on (a login
        # page included) so it can be diagnosed from the dump. Walk the landing
        # candidates until one lands in the org rather than on a sign-in page.
        reached = False
        for landing in landings:
            ui.step(SOURCE, f"opening {landing}")
            try:
                await page.goto(landing, wait_until="domcontentloaded", timeout=60_000)
            except Exception as e:
                ui.warn(SOURCE, f"  ↳ navigation error: {e}")
                continue
            await page.wait_for_timeout(6000)  # let the Lightning SPA paint
            if not _looks_like_login(page.url):
                reached = True
                break
            ui.warn(SOURCE, f"  ↳ bounced to sign-in from {landing.split('//')[1].split('/')[0]}")

        if not reached:
            await _dump(page, ctx.account_id, "login")
            msg = (
                f"every landing bounced to sign-in (last: {page.url.split('?')[0]}). "
                "The Salesforce session didn't carry. Open Salesforce via the SSO "
                "tile in the bridged browser, then re-send the bridge."
            )
            ui.warn(SOURCE, msg)
            report.errors.append(f"salesforce_login_redirect: {msg}")
            return report

        ui.ok(SOURCE, f"in the org at {page.url.split('?')[0]}")
        # Build list-view URLs from where we ACTUALLY landed (my.salesforce.com
        # often redirects to the lightning host), not the candidate we requested.
        origin = "/".join(page.url.split("/")[:3])

        seen = await ctx.ingest.seen_ids(ctx.account_id, SOURCE) if not ctx.full else set()
        budget = ctx.max_items

        any_rows = False
        for obj in _LIST_OBJECTS:
            if budget is not None and budget <= 0:
                break
            got = await _extract_object(page, ctx, obj, origin, seen, budget, report)
            if got > 0:
                any_rows = True
                if budget is not None:
                    budget -= got

        if not any_rows and not report.errors:
            msg = (
                "reached the org but no records rendered in any list view — the "
                "Recently Viewed lists may be empty. Dumps saved for review."
            )
            ui.warn(SOURCE, msg)
            report.errors.append(f"salesforce_no_rows: {msg}")
        return report
    finally:
        with contextlib.suppress(Exception):
            await page.close()


# One pass over the rendered SLDS datatable. Pinned from the real biodesix DOM:
#   <tr role="row" data-row-key-value="001RP0...">   ← record id on the row
#     <th role="rowheader" data-label="...">          ← the Name cell + link
#     <td data-label="Place of Service"> ...          ← one cell per column
#   record link href is /lightning/r/<id>/view (no object segment).
#
# Lightning renders the datatable inside OPEN shadow roots (the diagnostic found
# 31 shadow hosts; document.querySelectorAll saw 0 rows while a shadow-piercing
# walk and Playwright locators both saw all of them). So every query here walks
# into element.shadowRoot — a plain querySelectorAll does not cross that boundary
# and silently finds nothing. innerText already reports text across the composed
# tree, with textContent as a fallback for anything not laid out.
#
# _DQA is a shadow-piercing querySelectorAll('*' + sel) over a root; shared by the
# extractor and the row counter so they agree on what a "row" is.
_DQA_JS = r"""
  const _dqa = (root, sel) => {
    const out = []; const seen = new Set();
    (function walk(r) {
      try { r.querySelectorAll(sel).forEach(e => out.push(e)); } catch (e) {}
      let kids; try { kids = r.querySelectorAll('*'); } catch (e) { kids = []; }
      kids.forEach(e => {
        if (e.shadowRoot && !seen.has(e.shadowRoot)) { seen.add(e.shadowRoot); walk(e.shadowRoot); }
      });
    })(root);
    return out;
  };
  const _isId = s => !!s && /^[a-zA-Z0-9]{15,18}$/.test(s);
"""

_TABLE_JS = r"""() => {
""" + _DQA_JS + r"""
  const rows = _dqa(document, 'tr[data-row-key-value]');
  return rows.map(tr => {
    const id = tr.getAttribute('data-row-key-value');
    const cols = {};
    _dqa(tr, '[data-label]').forEach(c => {
      const label = c.getAttribute('data-label');
      const text = (c.innerText || c.textContent || '').trim();
      if (label && !(label in cols)) cols[label] = text;
    });
    const header = _dqa(tr, 'th[role="rowheader"]')[0];
    const link = _dqa(tr, 'a[href*="/lightning/r/"]')[0];
    const name = (header && (header.innerText || header.textContent || '').trim()) ||
                 (link && (link.getAttribute('title') || (link.innerText || link.textContent || '').trim())) || '';
    const href = link ? link.getAttribute('href') : null;
    return { id, name, href, cols };
  }).filter(r => _isId(r.id));
}"""


# Count only real data rows (not the HEADER row, whose key is "HEADER"), piercing
# shadow DOM the same way the extractor does — so _wait_for_rows waits for actual
# records and an empty list view times out instead of counting its header.
_ROW_COUNT_JS = r"""() => {
""" + _DQA_JS + r"""
  return _dqa(document, 'tr[data-row-key-value]')
    .filter(tr => _isId(tr.getAttribute('data-row-key-value'))).length;
}"""


async def _wait_for_rows(page, timeout_ms: int = 50_000) -> int:
    """Poll for datatable rows by DOM PRESENCE, not visibility.

    Lightning virtualizes rows inside a scroll container, so a row can be in the
    DOM yet have no layout box — which makes Playwright's default visible-state
    wait time out even though page.content() (and our extractor) see it fine.
    Counting with the same query the extractor uses is the condition we actually
    care about.

    Measured on the biodesix tenant, the datatable can take ~21s to paint (and
    more on a loaded box), so the timeout is generous. A heartbeat logs the wait
    and the exact moment rows appear, so the real render time is visible in the
    run instead of guessed.
    """
    import time as _t

    start = _t.monotonic()
    deadline = start + timeout_ms / 1000
    next_beat = start + 6
    while True:
        try:
            n = int(await page.evaluate(_ROW_COUNT_JS))
        except Exception:
            n = 0
        if n > 0:
            ui.info(SOURCE, f"  · rows appeared after {int(_t.monotonic() - start)}s ({n} in DOM)")
            return n
        now = _t.monotonic()
        if now >= deadline:
            return 0
        if now >= next_beat:
            ui.info(SOURCE, f"  · waiting for rows… ({int(now - start)}s)")
            next_beat = now + 6
        await page.wait_for_timeout(600)


async def _collect_rows(page, budget: int | None) -> list[dict]:
    """Harvest every rendered record row, scrolling to pull in virtualized ones.

    Lightning's datatable recycles off-screen rows, so a row count can stay flat
    while the actual rows change — we accumulate by record id across scrolls and
    stop when no new ids appear (not when the count holds).
    """
    found: dict[str, dict] = {}
    stable = 0
    prev = -1
    for _ in range(60):
        for r in await page.evaluate(_TABLE_JS):
            found[r["id"]] = r
        if budget is not None and len(found) >= budget:
            break
        if len(found) == prev:
            stable += 1
            if stable >= 3:
                break
        else:
            stable = 0
        prev = len(found)
        cnt = await page.locator("tr[data-row-key-value]").count()
        if cnt == 0:
            break
        with contextlib.suppress(Exception):
            await page.locator("tr[data-row-key-value]").nth(cnt - 1).scroll_into_view_if_needed(timeout=3000)
        await page.wait_for_timeout(1000)
    rows = list(found.values())
    return rows[:budget] if budget is not None else rows


async def _extract_object(page, ctx, obj: str, origin: str, seen: set, budget: int | None, report) -> int:
    """Open one object's Recently-Viewed list view and ingest its rows."""
    url = f"{origin}/lightning/o/{obj}/list?filterName=__Recent"
    ui.step(SOURCE, f"{obj}: opening list view")
    try:
        await page.goto(url, wait_until="domcontentloaded", timeout=45_000)
    except Exception as e:
        ui.warn(SOURCE, f"  ↳ {obj}: nav failed: {e}")
        report.errors.append(f"{obj}: nav failed: {e}")
        return 0
    if _looks_like_login(page.url):
        ui.warn(SOURCE, f"  ↳ {obj}: bounced to sign-in")
        report.errors.append(f"{obj}: bounced to sign-in")
        return 0

    if await _wait_for_rows(page) == 0:
        await _dump(page, ctx.account_id, f"list-{obj.lower()}-empty")
        ui.info(SOURCE, f"  ↳ {obj}: no rows rendered (dumped for review)")
        return 0

    await ctx.ingest.post_folder({
        "account_id": ctx.account_id,
        "display_name": ctx.display_name,
        "source": SOURCE,
        "folder_id": obj,
        "name": obj,
        "full_path": obj,
    })

    rows = await _collect_rows(page, budget)
    new = 0
    for r in rows:
        rid = r["id"]
        if rid in seen:
            report.items_skipped += 1
            continue
        cols = r.get("cols") or {}
        body = "\n".join(f"{k}: {v}" for k, v in cols.items() if v)
        await ctx.ingest.post_item({
            "account_id": ctx.account_id,
            "display_name": ctx.display_name,
            "source": SOURCE,
            "item_id": rid,
            "folder_id": obj,
            "item_type": obj,
            "subject": r.get("name") or rid,
            "body_text": body,
            "raw_meta": {
                "object": obj,
                "record_url": (origin + r["href"]) if r.get("href") else None,
                "columns": cols,
            },
        })
        seen.add(rid)
        new += 1
        report.items_new += 1
        if budget is not None and new >= budget:
            break
    ui.ok(SOURCE, f"  ↳ {obj}: {new} record(s)")
    return new
