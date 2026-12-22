"""Salesforce scraper — reach the org via the bridged session and ingest records.

Salesforce is not a Microsoft 365 surface; it's a separate product reached
through SSO from the M365 app launcher. Its session rides in the same
storage_state the Edge bridge imports (see config.salesforce_* and the
extension's DOMAINS), so no separate login is needed — but the user must have
opened Salesforce once in the bridged browser so the sid cookie exists.

For each standard object it opens the list view and pulls the UNION of every
list view the user has (My Accounts, Commercial, …), deduped by record id — the
fullest set reachable without creating anything in the org, since this tenant
exposes no "All" system view. Two Lightning facts were pinned from the real
biodesix DOM, not guessed:
  * the datatable renders inside OPEN shadow DOM, so every row query pierces
    element.shadowRoot (plain querySelectorAll sees nothing) — see _TABLE_JS;
  * list views are chosen through the picker (role=option), not a guessable
    filterName, which varies per org.
"""
from __future__ import annotations

import contextlib
import logging
import re
from urllib.parse import parse_qs, urlsplit

from m365_lake import log_ui as ui
from m365_lake.config import paths, salesforce_cookie_domains, salesforce_landings

from .base import ScrapeContext, ScrapeReport

log = logging.getLogger("m365_lake.scrapers.salesforce")

SOURCE = "salesforce"

# Standard objects worth pulling a list view for. Lightning addresses each at
# /lightning/o/<Object>/list; __Recent (Recently Viewed) is the fallback view
# every org has when no "All" view is defined.
_LIST_OBJECTS = ("Account", "Contact", "Lead", "Opportunity", "Case", "Task")

# This org (and many) exposes no "All Accounts"/"All Contacts" system view — only
# filtered segments (My Accounts, Commercial, …). So rather than guess a filter
# name, open the list-view picker and switch to whatever view the user named
# starting with "All" (they create one per object, scoped to all records). The
# picker button's accessible name is "Select a List View"; options are role=option
# and Playwright locators pierce the datatable's shadow DOM to read/click them.
_VIEW_PICKER_NAME = re.compile(r"select a list view", re.I)

# Substrings that mean we landed on a sign-in / identity challenge, not the org.
_LOGIN_MARKERS = (
    "login.salesforce.com",
    "login.microsoftonline.com",
    "login.microsoft.com",
    "/login",
    "/secur/login",
    "identity/login",
)


# An unauthenticated request is bounced to the org front door as
#   https://<org>.my.salesforce.com/?ec=302&startURL=<where you were going>
# "ec" is Salesforce's error code: 301/302 both mean "you must log in". That URL
# carries no /login segment, so the markers above miss it entirely and a dead
# session becomes indistinguishable from an empty org - which is how it actually
# failed: every list view rendered zero rows and reported "no rows rendered"
# instead of saying the session had expired.
_LOGIN_EC = {"301", "302"}


def _looks_like_login(url: str) -> bool:
    low = url.lower()
    if any(m in low for m in _LOGIN_MARKERS):
        return True
    try:
        params = parse_qs(urlsplit(low).query)
    except ValueError:  # malformed URL - treat as "not a login page"
        return False
    return bool(set(params.get("ec", [])) & _LOGIN_EC)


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
      if (!r) return;
      try { r.querySelectorAll(sel).forEach(e => out.push(e)); } catch (e) {}
      // The root passed in may ITSELF be a shadow host, and a host's own shadow
      // content appears in neither querySelectorAll(sel) nor querySelectorAll('*'),
      // so descending only through children would miss all of it. Invisible when
      // called on document (never a host); fatal when called on an element.
      if (r.shadowRoot && !seen.has(r.shadowRoot)) { seen.add(r.shadowRoot); walk(r.shadowRoot); }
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


# Scroll the last rendered row into view AND return the data-row count, in one
# cheap call. Doing this with Playwright locators (count + scroll_into_view_if_
# needed) cost minutes once a view held ~1000 rows, because every locator has to
# resolve against a huge shadow-DOM accessibility tree.
_SCROLL_LAST_JS = r"""() => {
""" + _DQA_JS + r"""
  const rows = _dqa(document, 'tr[data-row-key-value]');
  if (!rows.length) return 0;
  try { rows[rows.length - 1].scrollIntoView({block: 'end'}); } catch (e) {}
  return rows.filter(tr => _isId(tr.getAttribute('data-row-key-value'))).length;
}"""


_COUNT_RE = re.compile(r"([\d,]+)\s*\+?\s*items", re.I)


async def _list_count(page) -> int | None:
    """Read the list header's "N items" / "50+ items" / "No items" indicator.

    Reading rendered text (not a pinned selector) lets an empty view short-circuit
    the row wait instead of burning the whole timeout — which matters now that a
    full pull visits every view, several of which are empty. Returns the count, 0
    for an empty view, or None when it is not readable yet.
    """
    try:
        loc = page.get_by_text(re.compile(r"\d\s*\+?\s*items|no items", re.I))
        if await loc.count() == 0:
            return None
        txt = (await loc.first.inner_text()).strip()
    except Exception:
        return None
    if re.search(r"no items", txt, re.I):
        return 0
    m = _COUNT_RE.search(txt)
    return int(m.group(1).replace(",", "")) if m else None


async def _wait_for_rows(page, timeout_ms: int = 50_000) -> int:
    """Poll for datatable rows by DOM PRESENCE, not visibility.

    Lightning virtualizes rows inside a scroll container, so a row can be in the
    DOM yet have no layout box — which makes Playwright's default visible-state
    wait time out even though page.content() (and our extractor) see it fine.
    Counting with the same query the extractor uses is the condition we actually
    care about.

    Measured on the biodesix tenant, the datatable can take ~21s to paint (and
    more on a loaded box), so the timeout is generous. A heartbeat logs the wait
    and the exact moment rows appear. An empty view is detected from its header
    count and returns fast instead of waiting out the timeout.
    """
    import time as _t

    start = _t.monotonic()
    deadline = start + timeout_ms / 1000
    next_beat = start + 6
    empty_hits = 0
    while True:
        try:
            n = int(await page.evaluate(_ROW_COUNT_JS))
        except Exception:
            n = 0
        if n > 0:
            ui.info(SOURCE, f"  · rows appeared after {int(_t.monotonic() - start)}s ({n} in DOM)")
            return n
        # An empty view says "No items" / "0 items" in its header; two consecutive
        # reads (to ride out a transient loading state) end the wait early.
        if await _list_count(page) == 0:
            empty_hits += 1
            if empty_hits >= 2:
                return 0
        else:
            empty_hits = 0
        now = _t.monotonic()
        if now >= deadline:
            return 0
        if now >= next_beat:
            ui.info(SOURCE, f"  · waiting for rows… ({int(now - start)}s)")
            next_beat = now + 6
        await page.wait_for_timeout(600)


async def _collect_rows(page, budget: int | None, max_seconds: float = 600.0) -> list[dict]:
    """Harvest every rendered record row, scrolling to pull in virtualized ones.

    Lightning's datatable recycles off-screen rows, so a row count can stay flat
    while the actual rows change — we accumulate by record id across scrolls and
    stop when no new ids appear (not when the count holds).
    """
    import time as _t

    found: dict[str, dict] = {}
    stable = 0
    prev = -1
    start = _t.monotonic()
    next_beat = start + 20
    hit_cap = False
    # Stop when no NEW ids appear (stable-3), the budget is met, or this view has
    # had its share of time. The scroll cap must NOT scale with the budget: tying
    # it to --max-items 10000 gave 2060 iterations and a single view ran 5 minutes.
    # The ceilings are a safety net, not the normal exit — a 150s cap truncated
    # real views at 598 and 965 rows while they were still growing.
    for _ in range(900):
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
        now = _t.monotonic()
        if now - start >= max_seconds:
            hit_cap = True
            break
        if now >= next_beat:
            ui.info(SOURCE, f"    … {len(found)} rows so far ({int(now - start)}s)")
            next_beat = now + 20
        # One JS call scrolls and counts; locator-based scrolling got pathologically
        # slow (minutes) once a view held ~1000 rows.
        try:
            cnt = int(await page.evaluate(_SCROLL_LAST_JS))
        except Exception:
            cnt = 0
        if cnt == 0:
            break
        await page.wait_for_timeout(500)
    if hit_cap:
        ui.warn(SOURCE, f"    (stopped scrolling at {len(found)} rows after {int(max_seconds)}s)")
    rows = list(found.values())
    return rows[:budget] if budget is not None else rows


def _looks_like_view_name(text: str) -> bool:
    """A list-view name is one short line; a record row is long and multi-line."""
    return bool(text) and "\n" not in text and len(text) <= 60


async def _open_picker(page) -> list[str]:
    """Open the list-view picker and return its option labels ([] on failure).

    Two traps, both hit live:
      * Close-then-open every time. Enumerating leaves the menu animating shut, so
        a bare re-click could toggle it back closed or read a stale, empty list —
        which silently skipped the first view of every object ("My Accounts").
      * Only options that APPEAR after the click belong to the picker. The Task
        list renders its records as role=option in a split view, and reading every
        option on the page turned 26 task records into 26 bogus "views".
    """
    import time as _t

    opts = page.get_by_role("option")
    for attempt in (1, 2, 3):
        try:
            with contextlib.suppress(Exception):
                await page.keyboard.press("Escape")
                await page.wait_for_timeout(400)
            try:
                before = {t.strip() for t in await opts.all_inner_texts()}
            except Exception:
                before = set()
            btn = page.get_by_role("button", name=_VIEW_PICKER_NAME)
            if await btn.count() == 0:
                return []
            await btn.first.click(timeout=5000)
            # Poll for options the click actually added.
            deadline = _t.monotonic() + 5
            while _t.monotonic() < deadline:
                texts = [t.strip() for t in await opts.all_inner_texts()]
                fresh = [t for t in texts if t not in before and _looks_like_view_name(t)]
                if fresh:
                    return fresh
                await page.wait_for_timeout(300)
        except Exception as e:
            log.debug("picker open attempt %d failed: %s", attempt, e)
        await page.wait_for_timeout(800)
    return []


async def _list_views(page) -> list[str]:
    """Return every list-view label the user has for the current object.

    Playwright locators pierce the datatable's open shadow DOM, so role=option
    reads the real menu. The labels drive a union pull across all of a user's
    views — the fullest record set reachable without creating anything in the org.
    """
    texts = await _open_picker(page)
    with contextlib.suppress(Exception):
        await page.keyboard.press("Escape")
        await page.wait_for_timeout(400)
    return texts


async def _switch_to_view(page, label: str) -> bool:
    """Open the picker and click the option whose label equals `label`."""
    texts = await _open_picker(page)
    idx = next((i for i, t in enumerate(texts) if t == label), -1)
    if idx < 0:
        with contextlib.suppress(Exception):
            await page.keyboard.press("Escape")
        return False
    try:
        await page.get_by_role("option").nth(idx).click(timeout=5000)
        await page.wait_for_timeout(800)
        return True
    except Exception as e:
        log.debug("clicking view %r failed: %s", label, e)
        with contextlib.suppress(Exception):
            await page.keyboard.press("Escape")
        return False


async def _ingest_rows(ctx, obj, origin, view, rows, seen, report) -> int:
    """Post the not-yet-seen rows for one object; return how many were new."""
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
                "list_view": view,
                "record_url": (origin + r["href"]) if r.get("href") else None,
                "columns": cols,
            },
        })
        seen.add(rid)
        new += 1
        report.items_new += 1
    return new


async def _extract_object(page, ctx, obj: str, origin: str, seen: set, budget: int | None, report) -> int:
    """Pull one object across every available list view, deduped by record id.

    Salesforce exposes no "All" system view here, and we create nothing in the
    org, so the fullest reachable set is the union of the user's own views (My
    Accounts, Commercial, …).
    """
    base = f"{origin}/lightning/o/{obj}/list"
    ui.step(SOURCE, f"{obj}: opening list view")
    try:
        await page.goto(base, wait_until="domcontentloaded", timeout=45_000)
    except Exception as e:
        ui.warn(SOURCE, f"  ↳ {obj}: nav failed: {e}")
        report.errors.append(f"{obj}: nav failed: {e}")
        return 0
    if _looks_like_login(page.url):
        ui.warn(SOURCE, f"  ↳ {obj}: bounced to sign-in")
        report.errors.append(f"{obj}: bounced to sign-in")
        return 0

    with contextlib.suppress(Exception):
        await page.get_by_role("button", name=_VIEW_PICKER_NAME).first.wait_for(timeout=30_000)

    views = await _list_views(page)
    if not views:
        # No picker (or it didn't open): take whatever view loaded by default.
        views = ["(current view)"]
    # Pull EVERY view. There is deliberately no "All …" shortcut: Lead's only
    # view is "All Open Leads" and Case's is "All Client Services" — names that
    # start with "All" but are filtered subsets, so trusting them silently
    # narrowed a pull that is supposed to be complete.
    targets = views
    ui.info(SOURCE, f"  · {obj}: {len(targets)} view(s) to pull: {', '.join(targets)}")

    total_new = 0
    folder_posted = False
    for view in targets:
        if budget is not None and total_new >= budget:
            break
        if view != "(current view)":
            # Reload the list before switching. After scrolling deep through a big
            # view the picker refuses to open, which silently skipped the next view
            # ("My Accounts" after Commercial's 150s scroll). A fresh page is the
            # state the picker is known to work from.
            with contextlib.suppress(Exception):
                await page.goto(base, wait_until="domcontentloaded", timeout=45_000)
                await page.get_by_role("button", name=_VIEW_PICKER_NAME).first.wait_for(timeout=30_000)
            if not await _switch_to_view(page, view):
                ui.warn(SOURCE, f"  · {view}: could not open; skipped")
                continue

        if await _wait_for_rows(page) == 0:
            ui.info(SOURCE, f"  · {view}: empty")
            continue

        if not folder_posted:
            await ctx.ingest.post_folder({
                "account_id": ctx.account_id,
                "display_name": ctx.display_name,
                "source": SOURCE,
                "folder_id": obj,
                "name": obj,
                "full_path": obj,
            })
            folder_posted = True

        remaining = None if budget is None else budget - total_new
        rows = await _collect_rows(page, remaining)
        got = await _ingest_rows(ctx, obj, origin, view, rows, seen, report)
        total_new += got
        ui.ok(SOURCE, f"  · {view}: +{got} new (object total {total_new})")

    if total_new == 0 and not folder_posted:
        await _dump(page, ctx.account_id, f"list-{obj.lower()}-empty")
        ui.info(SOURCE, f"  ↳ {obj}: no new records across {len(targets)} view(s)")
    else:
        ui.ok(SOURCE, f"  ↳ {obj}: {total_new} record(s) across {len(targets)} view(s)")
    return total_new
