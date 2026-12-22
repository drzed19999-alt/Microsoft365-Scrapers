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

import base64
import contextlib
import json
import logging
import re
import sqlite3
import time
from datetime import datetime, timezone
from urllib.parse import parse_qs, unquote, urlsplit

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

        tab_objects, labels, order = await _org_tabs(page, ctx)

        any_rows = False
        objects_to_list = () if ctx.deep_only else tab_objects
        if ctx.deep_only:
            ui.info(SOURCE, "skipping the list views: resuming the record pass")
        for obj in objects_to_list:
            if budget is not None and budget <= 0:
                break
            got = await _extract_object(page, ctx, obj, origin, seen, budget, report,
                                        label=labels.get(obj), order=order.get(obj, 99))
            if got > 0:
                any_rows = True
                if budget is not None:
                    budget -= got

        # Every list view read to the end (no item cap, not skipped): a run
        # stopped after this can carry on with the records alone.
        if not ctx.deep_only and ctx.max_items is None and ctx.on_progress is not None:
            ctx.on_progress("lists_done")

        if ctx.deep or ctx.deep_only:
            await _deep_pass(page, ctx, origin, report)

        if not any_rows and not report.errors and not ctx.deep and not ctx.deep_only:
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


def _clean_cell(label: str, value: str) -> str:
    """Drop the inline-edit button's label from a list cell.

    An empty editable cell renders only its pencil button, whose accessible
    text is "Edit <column>" - so a blank Phone was stored as "Edit Phone".
    """
    v = (value or "").strip()
    tail = f"Edit {label}"
    if v == tail:
        return ""
    if v.endswith(" " + tail):
        v = v[: -len(tail) - 1].rstrip()
    return v


async def _ingest_rows(ctx, obj, origin, view, rows, seen, report) -> int:
    """Post the not-yet-seen rows for one object; return how many were new."""
    new = 0
    for r in rows:
        rid = r["id"]
        if rid in seen:
            report.items_skipped += 1
            continue
        cols = {k: _clean_cell(k, v) for k, v in (r.get("cols") or {}).items()}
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


async def _extract_object(page, ctx, obj: str, origin: str, seen: set, budget: int | None,
                          report, label: str | None = None, order: int = 99) -> int:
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
                "name": label or obj,
                # sorts the viewer's tabs into the org's own order
                "full_path": f"{order:02d} {label or obj}",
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


# ===================================================================== deep
# Everything below opens each record's own detail page and pulls what the list
# view cannot see: every field, every related list, and every attached file.
# Pinned against the real biodesix DOM (see sf_diag_record.py / sf_diag_file.py),
# never guessed.


class _SessionExpired(RuntimeError):
    """Salesforce bounced us to the front door part-way through a long run."""


# Field values live inside their own shadow root - sometimes two deep - so
# innerText and textContent on the host both return "". Read the COMPOSED tree:
# a shadow root replaces its host's light children, and <slot> resolves to its
# assigned nodes. That is what the browser actually paints.
_DEEP_TEXT_JS = r"""
  const _deepText = (root) => {
    const parts = [];
    const walk = (n) => {
      if (!n) return;
      if (n.nodeType === 3) { parts.push(n.nodeValue); return; }
      if (n.nodeType !== 1) return;
      if (n.tagName === 'SLOT') {
        let assigned = [];
        try { assigned = n.assignedNodes({flatten: true}); } catch (e) {}
        if (assigned.length) { assigned.forEach(walk); return; }
      }
      if (n.shadowRoot) { n.shadowRoot.childNodes.forEach(walk); return; }
      n.childNodes.forEach(walk);
    };
    walk(root);
    return parts.join(' ').replace(/\s+/g, ' ').trim();
  };
"""

# The org's tab bar decides what there is to pull: "Accounts & Facilities",
# "Contacts", "Biodesix Events", ... A hardcoded object list missed every
# custom object. Tabs are anchors to /lightning/o/<Object>/home; prefer the
# ones inside the nav bar element, and fall back to every such link on the page
# when no nav bar element is found, saying which it used.
_NAV_JS = r"""() => {
""" + _DQA_JS + _DEEP_TEXT_JS + r"""
  const inNav = (el) => {
    for (let n = el; n; n = n.parentNode || n.host) {
      if (n.tagName && n.tagName.indexOf('ONE-APP-NAV-BAR') === 0) return true;
    }
    return false;
  };
  const nav = [], all = [], seenNav = new Set(), seenAll = new Set();
  for (const a of _dqa(document, 'a[href]')) {
    const m = (a.getAttribute('href') || '').match(/\/lightning\/o\/([A-Za-z0-9_]+)\/(?:home|list)\b/);
    if (!m) continue;
    const label = ((a.getAttribute('title') || '') || _deepText(a)).trim().slice(0, 80);
    if (!seenAll.has(m[1])) { seenAll.add(m[1]); all.push([m[1], label]); }
    if (inNav(a) && !seenNav.has(m[1])) { seenNav.add(m[1]); nav.push([m[1], label]); }
  }
  return {nav: nav, all: all};
}"""

# Tabs that are not lists of records: reports and dashboards are query output,
# Files are downloaded with the record that holds them.
_SKIP_TABS = {"Report", "Dashboard", "ContentDocument", "CollaborationGroup", "Folder"}
_GENERIC_LABELS = {"", "view all", "view report", "more"}


async def _org_tabs(page, ctx) -> tuple[list[str], dict[str, str], dict[str, int]]:
    """Objects to pull, in the org's tab order, with the org's own labels.

    Every tab is pulled, then any built-in object the bar did not show, so a
    run never covers less than it did before. The labels are stored on the
    folders straight away, which also relabels a --deep-only run.
    """
    found: dict = {}
    size = page.viewport_size
    try:
        # A narrow window folds tabs into "More", where they are not rendered.
        if size:
            await page.set_viewport_size({"width": 2560, "height": size["height"]})
            await page.wait_for_timeout(1500)
        found = await page.evaluate(_NAV_JS) or {}
    except Exception as e:
        log.debug("tab discovery failed: %s", e)
    finally:
        if size:
            with contextlib.suppress(Exception):
                await page.set_viewport_size(size)

    tabs = found.get("nav") or found.get("all") or []
    where = "nav bar" if found.get("nav") else "links on the page (no nav bar element)"
    labels: dict[str, str] = {}
    for obj, lab in tabs:
        labels[obj] = obj if (lab or "").strip().lower() in _GENERIC_LABELS else lab
    if tabs:
        ui.info(SOURCE, f"org tabs, from the {where}: " + ", ".join(labels[o] for o, _ in tabs))
        skipped = [labels[o] for o, _ in tabs if o in _SKIP_TABS]
        if skipped:
            ui.info(SOURCE, f"  · not lists of records, not pulled: {', '.join(skipped)}")
    else:
        ui.warn(SOURCE, "could not read the org's tab bar; pulling the built-in objects only")

    objects = [o for o, _ in tabs if o not in _SKIP_TABS]
    objects += [o for o in _LIST_OBJECTS if o not in objects]
    order = {o: i for i, o in enumerate(objects, start=1)}
    for obj in objects:
        if obj in labels:
            await ctx.ingest.post_folder({
                "account_id": ctx.account_id, "display_name": ctx.display_name,
                "source": SOURCE, "folder_id": obj, "name": labels[obj],
                "full_path": f"{order[obj]:02d} {labels[obj]}",
            })
    return objects, labels, order


_LAYOUT_COUNT_JS = r"""() => {
""" + _DQA_JS + r"""
  const lwc = _dqa(document, 'records-record-layout-item').length;
  if (lwc) return lwc;
  // User and Event pages use the older layout: the same .test-id__field-label
  // markers, but in the page itself rather than inside shadow roots (pinned
  // with sf_diag_record.py --object User / Event). A plain querySelectorAll
  // sees only those - the newer layout's labels are all behind shadow roots.
  return document.querySelectorAll('.test-id__field-label').length;
}"""

_ARTICLE_COUNT_JS = r"""() => {
""" + _DQA_JS + r"""
  return _dqa(document, 'article').length;
}"""

_SCROLL_CARD_JS = r"""(i) => {
""" + _DQA_JS + r"""
  const c = _dqa(document, 'article')[i];
  if (c) { try { c.scrollIntoView({block: 'center'}); } catch (e) {} }
}"""

# One evaluate per record: sections + fields, related lists, attached documents.
_RECORD_JS = r"""() => {
""" + _DQA_JS + _DEEP_TEXT_JS + r"""
  let layout = 'lwc';
  let sections = _dqa(document, 'records-record-layout-section').map(sec => {
    const h = _dqa(sec, 'h3')[0] || _dqa(sec, 'h2')[0];
    return {
      title: h ? _deepText(h).slice(0, 80) : '',
      fields: _dqa(sec, 'records-record-layout-item').map(it => {
        const l = _dqa(it, '.test-id__field-label')[0];
        const v = _dqa(it, '.test-id__field-value')[0];
        return [l ? _deepText(l) : '', v ? _deepText(v) : ''];
      }).filter(p => p[0]),
    };
  });
  if (!sections.some(sec => sec.fields.length)) {
    const older = _olderLayout();
    if (older.length) { sections = older; layout = 'aura'; }
    else layout = '';
  }

  // A genuine related list's header ends in "(N)" or "(3+)". The hover preview
  // panels Lightning nests in the page never do, which is what separates them.
  const lists = [];
  const seenName = new Set();
  for (const card of _dqa(document, 'article')) {
    const h = _dqa(card, 'h2')[0] || _dqa(card, 'h3')[0];
    if (!h) continue;
    const title = _deepText(h);
    const m = title.match(/^(.*?)\s*\((\d+)(\+?)\)$/);
    if (!m || seenName.has(m[1])) continue;
    seenName.add(m[1]);
    let viewAll = '';
    const rows = [];
    for (const a of _dqa(card, 'a[href]')) {
      const href = a.getAttribute('href') || '';
      const text = _deepText(a);
      if (href.indexOf('/related/') >= 0) { if (!viewAll) viewAll = href; continue; }
      if (!text || href.indexOf('/lightning/r/') < 0) continue;
      rows.push([text.slice(0, 120), href]);
    }
    lists.push({name: m[1], count: parseInt(m[2], 10), truncated: m[3] === '+',
                rows: rows.slice(0, 50), viewAll: viewAll});
  }

  return {sections: sections, lists: lists, docs: _docs(), layout: layout};

  // The older layout (User, Event): each field is a .slds-form-element holding
  // a .test-id__field-label and a .test-id__field-value, laid out two to a row
  // with empty spacer cells. Pair each label with the value in its own box -
  // the nearest ancestor holding a value and no second label.
  function _olderLayout() {
    const order = [], bySec = new Map(), seen = new Set();
    for (const l of _dqa(document, '.test-id__field-label')) {
      const label = _deepText(l);
      if (!label || seen.has(label)) continue;          // spacer cell, or a repeat
      let box = null;
      for (let n = _up(l), i = 0; n && n.nodeType === 1 && i < 8; n = _up(n), i++) {
        if (_dqa(n, '.test-id__field-label').length > 1) break;
        if (_dqa(n, '.test-id__field-value').length) { box = n; break; }
      }
      if (!box) continue;
      seen.add(label);
      const title = _sectionOf(box);
      if (!bySec.has(title)) { bySec.set(title, []); order.push(title); }
      bySec.get(title).push([label, _valueOf(_dqa(box, '.test-id__field-value')[0])]);
    }
    return order.map(t => ({title: t, fields: bySec.get(t)}));
  }
  function _up(n) {
    const p = n.parentNode;
    return p && p.nodeType === 11 ? p.host : p;
  }
  // The section a field sits in ("About", "Calendar Details", "System
  // Information"): the nearest .slds-section around it. None found: Details.
  function _sectionOf(box) {
    for (let n = _up(box), i = 0; n && n.nodeType === 1 && i < 16; n = _up(n), i++) {
      if (!n.classList || !n.classList.contains('slds-section')) continue;
      const h = _dqa(n, '.slds-section__title')[0] || _dqa(n, 'h3')[0];
      const t = h ? _deepText(h).slice(0, 80) : '';
      if (t) return t;
    }
    return 'Details';
  }
  // A checkbox has no text of its own: read the box's state, or its image.
  function _valueOf(v) {
    if (!v) return '';
    const t = _deepText(v);
    if (t) return t;
    const cb = _dqa(v, 'input[type="checkbox"]')[0];
    if (cb) return cb.checked ? 'True' : 'False';
    const img = _dqa(v, 'img[alt]')[0];
    const alt = img ? (img.getAttribute('alt') || '').trim().toLowerCase() : '';
    if (alt === 'true' || alt === 'checked') return 'True';
    if (alt === 'false' || alt === 'not checked') return 'False';
    return '';
  }

  function _docs() {
    const out = []; const seen = new Set();
    for (const a of _dqa(document, "a[href*='ContentDocument']")) {
      const m = (a.getAttribute('href') || '').match(/ContentDocument\/(\w{15,18})/);
      if (m && !seen.has(m[1])) { seen.add(m[1]); out.push([_deepText(a).slice(0, 150), m[1]]); }
    }
    return out;
  }
}"""

# Event pages put their related lists behind a "Related" tab beside "Details",
# rendered only once it is chosen. Tabs are role="tab" in both layouts.
_RELATED_TAB_JS = r"""() => {
""" + _DQA_JS + _DEEP_TEXT_JS + r"""
  for (const t of _dqa(document, '[role="tab"]')) {
    const name = (_deepText(t) || t.getAttribute('title') || '').trim().toLowerCase();
    if (name !== 'related') continue;
    if (t.getAttribute('aria-selected') === 'true') return 'open';
    t.click();
    return 'clicked';
  }
  return '';
}"""

# Same document sweep, for the attachments "View All" page.
_DOCS_JS = r"""() => {
""" + _DQA_JS + _DEEP_TEXT_JS + r"""
  const out = []; const seen = new Set();
  for (const a of _dqa(document, "a[href*='ContentDocument']")) {
    const m = (a.getAttribute('href') || '').match(/ContentDocument\/(\w{15,18})/);
    if (m && !seen.has(m[1])) { seen.add(m[1]); out.push([_deepText(a).slice(0, 150), m[1]]); }
  }
  return out;
}"""

# Lightning glues its affordances into the value text: an owner reads
# "Jane Doe Preview Change Owner", a checkbox "False KOL".
_VALUE_NOISE = (" Change Owner", " Change Record Type",
                " Preview", " Show Actions", " Show actions")


def _clean_value(label: str, value: str) -> str:
    """Strip the button labels Lightning renders inside a field's value."""
    v = value
    for noise in _VALUE_NOISE:
        v = v.replace(noise, "")
    v = re.sub(r"\s+", " ", v).strip()
    # The pencil button beside an editable field reads "Edit <label>".
    tail = f"Edit {label}"
    if v == tail:
        return ""
    if v.endswith(" " + tail):
        v = v[: -len(tail) - 1].rstrip()
    # A checkbox renders as "True <its own label>" / "False <its own label>".
    for flag in ("True", "False"):
        if v == f"{flag} {label}".strip() or v == flag:
            return flag
    return re.sub(r"\s+,", ",", v).strip(" ,")


# Bump when the record reader learns a page it could not read before: every
# record an older reader opened and got no fields from is then opened again.
# 2 = the older (Aura) layout of User and Event pages.
_READER = 2


def _read_again(meta: dict) -> bool:
    """Opened before the reader knew its page's layout, and no fields came of it."""
    if not meta.get("deep") or meta.get("fields"):
        return False
    try:
        return int(meta.get("reader") or 1) < _READER
    except (TypeError, ValueError):
        return True


def _records_to_deepen(account_id: str, redo: bool,
                       objects: tuple[str, ...] = (),
                       match: str = "") -> list[tuple]:
    """(id, name, object, record_path, stored_meta) for records still to open.

    Read straight from the lake, read-only: the ingest server owns writes, and
    this is the only place that knows which records already carry detail. Going
    through the DB (rather than a per-run list) is what makes the pass
    resumable - a run that dies at record 900 of 5533 resumes at 901.
    """
    db = paths().db
    if not db.is_file():
        return []
    con = sqlite3.connect(f"file:{db}?mode=ro", uri=True)
    try:
        rows = con.execute(
            "SELECT item_id, subject, folder_id, raw_meta_json FROM items "
            "WHERE account_id=? AND source=?",
            (account_id, SOURCE),
        ).fetchall()
    finally:
        con.close()

    out = []
    for item_id, subject, folder_id, meta_json in rows:
        try:
            meta = json.loads(meta_json or "{}")
        except Exception:
            meta = {}
        if meta.get("deep") and not redo and not _read_again(meta):
            continue
        obj = meta.get("object") or folder_id or ""
        if objects and obj.lower() not in objects:
            continue
        if match and match not in (subject or "").lower():
            continue
        path = meta.get("record_url") or f"/lightning/r/{item_id}/view"
        out.append((item_id, subject or item_id, obj, path, meta))
    return out


_SF_REF = re.compile(r"/lightning/r/(?:([A-Za-z0-9_]+)/)?([a-zA-Z0-9]{15,18})/view")

# Standard objects' id prefixes - the same in every org. Only for the log: what
# an object-less link (/lightning/r/<id>/view) points at is read from the page.
_KEY_PREFIX = {"001": "Account", "003": "Contact", "005": "User", "006": "Opportunity",
               "00Q": "Lead", "00T": "Task", "00U": "Event", "500": "Case",
               "801": "Order", "00G": "Group", "701": "Campaign"}

# After this many records of one id prefix in a row show no field layout, stop
# waiting the full 16s for it: that kind of page is built differently.
_LAYOUT_MISSES = 3


def _lake_rows(account_id: str, sql: str) -> list[tuple]:
    """Read-only rows from the lake; the ingest server owns every write."""
    db = paths().db
    if not db.is_file():
        return []
    con = sqlite3.connect(f"file:{db}?mode=ro", uri=True)
    try:
        return con.execute(sql, (account_id, SOURCE)).fetchall()
    finally:
        con.close()


def _existing_folders(account_id: str) -> set[str]:
    return {r[0] for r in _lake_rows(
        account_id, "SELECT folder_id FROM folders WHERE account_id=? AND source=?")}


def _linked_records(account_id: str, only: set | None = None,
                    parent_objects: tuple[str, ...] = ()) -> list[tuple]:
    """Records the stored related lists link to that the lake does not hold.

    Same shape as _records_to_deepen, so they go through the same pass. Files
    are not records - they are downloaded with the record that lists them.
    """
    rows = _lake_rows(account_id, "SELECT item_id, folder_id, raw_meta_json FROM items "
                                  "WHERE account_id=? AND source=?")
    have = {r[0] for r in rows}
    out: dict[str, tuple] = {}
    for item_id, folder_id, meta_json in rows:
        if only is not None and item_id not in only:
            continue
        try:
            meta = json.loads(meta_json or "{}")
        except Exception:
            continue
        if not meta.get("deep"):
            continue
        if parent_objects and (meta.get("object") or folder_id or "").lower() not in parent_objects:
            continue
        for rel in meta.get("related") or []:
            for row in rel.get("rows") or []:
                m = _SF_REF.search(row.get("url") or "")
                if not m:
                    continue
                obj, rid = m.group(1) or "", m.group(2)
                if obj == "ContentDocument" or rid.startswith("069"):
                    continue
                if rid in have or rid in out:
                    continue
                path = f"/lightning/r/{obj + '/' if obj else ''}{rid}/view"
                out[rid] = (rid, (row.get("name") or rid)[:120], obj, path,
                            {"followed_from": item_id})
    return list(out.values())


async def _download_doc(page, file_host: str, doc_id: str) -> dict | None:
    """Fetch one file's bytes straight from Salesforce's content endpoint.

    /sfc/servlet.shepherd/document/download/<069...> serves the file itself,
    with its real name in content-disposition, using the session cookies the
    bridge already holds for the file.force.com host. No clicking, so none of
    OneDrive's download races. An unauthenticated request answers 200 with an
    HTML redirect page, so the body is checked rather than the status.
    """
    url = f"{file_host}/sfc/servlet.shepherd/document/download/{doc_id}"
    try:
        resp = await page.context.request.get(url, timeout=120_000)
    except Exception as e:
        log.debug("download %s failed: %s", doc_id, e)
        return None
    if resp.status != 200:
        log.debug("download %s -> HTTP %s", doc_id, resp.status)
        return None
    body = await resp.body()
    if not body:
        return None
    head = body[:400].lstrip().lower()
    if head.startswith(b"<!doctype") or b"<html" in head:
        log.debug("download %s returned HTML, not a file", doc_id)
        return None
    disp = resp.headers.get("content-disposition", "")
    m = re.search(r"filename\*?=(?:UTF-8'')?\"?([^\";]+)", disp)
    name = unquote(m.group(1)).strip() if m else f"{doc_id}.bin"
    # source_url carries the 069 document id, which is how the viewer matches a
    # "Notes & Attachments" row to this saved copy instead of linking out.
    ctype = (resp.headers.get("content-type") or "").split(";")[0].strip() or None
    return {"filename": name, "byte_size": len(body), "content_type": ctype,
            "source_url": url,
            "data_b64": base64.b64encode(body).decode("ascii")}


def _render_body(name: str, data: dict, self_id: str = "") -> str:
    """Lay the record out as readable text for search and for the viewer."""
    out = [name, ""]
    for sec in data.get("sections", []):
        pairs = [(lab, _clean_value(lab, val)) for lab, val in sec.get("fields", [])]
        pairs = [(lab, val) for lab, val in pairs if val]
        if not pairs:
            continue
        out.append(f"## {sec.get('title') or 'Details'}")
        out += [f"{lab}: {val}" for lab, val in pairs]
        out.append("")
    for lst in data.get("lists", []):
        rows, seen_href = [], set()
        for text, href in lst.get("rows", []):
            if (self_id and self_id in href) or href in seen_href:
                continue
            seen_href.add(href)
            rows.append(text)
        if not rows and not lst.get("count"):
            continue
        shown = "+" if lst.get("truncated") else ""
        out.append(f"## {lst['name']} ({lst['count']}{shown})")
        out += [f"- {t}" for t in rows]
        out.append("")
    return "\n".join(out).strip()


# /lightning/r/<Object>/<id>/view - Lightning settles on this form even when the
# link it was opened from was the object-less /lightning/r/<id>/view.
_SF_URL_OBJ = re.compile(r"/lightning/r/([A-Za-z0-9_]+)/[a-zA-Z0-9]{15,18}/view")


async def _scrape_record(page, ctx, origin: str, file_host: str, rec, report,
                         folders: set | None = None, misses: dict | None = None) -> None:
    """Open one record page and store its fields, related lists and files."""
    rid, name, obj, path, meta = rec
    url = path if path.startswith("http") else origin + path
    await page.goto(url, wait_until="domcontentloaded", timeout=60_000)
    await page.wait_for_timeout(700)
    if _looks_like_login(page.url):
        raise _SessionExpired(page.url)

    # Poll for the layout rather than waiting a fixed slice: most records paint
    # well inside a second, and at 22k records every spare second is six hours.
    # User and Event pages are not built from records-record-layout-item, so
    # the full 16s wait finds nothing on every one of them. Once a kind of page
    # has missed a few times running, give it ~3s - enough for a slow record of
    # a kind that does have the layout, not 16s for one that never will.
    kind = rid[:3]
    misses = misses if misses is not None else {}
    tries = 8 if misses.get(kind, 0) >= _LAYOUT_MISSES else 40
    layout = 0
    for _ in range(tries):
        layout = await page.evaluate(_LAYOUT_COUNT_JS)
        if layout:
            break
        await page.wait_for_timeout(400)
    if layout:
        misses[kind] = 0
    else:
        misses[kind] = misses.get(kind, 0) + 1
        if misses[kind] == _LAYOUT_MISSES:
            what = _KEY_PREFIX.get(kind, f"{kind}\u2026")
            ui.warn(SOURCE, f"  \u21b3 {what} pages: no field layout on {_LAYOUT_MISSES} in a row. "
                            "Saving their related lists; their fields need this page type "
                            "pinned (sf_diag_record.py --object). Waiting less from here.")

    # A record reached through a link may not say what it is until Lightning
    # rewrites the URL. Give it a folder of its own so the viewer can list it.
    if not obj:
        m = _SF_URL_OBJ.search(page.url)
        obj = m.group(1) if m else "Record"
    if folders is not None and obj not in folders:
        await ctx.ingest.post_folder({
            "account_id": ctx.account_id, "display_name": ctx.display_name,
            "source": SOURCE, "folder_id": obj, "name": obj, "full_path": f"90 {obj}",
        })
        folders.add(obj)

    # Related lists load only as their card comes into view: scrolling to the
    # bottom renders the headers and leaves every row behind.
    ncards = await page.evaluate(_ARTICLE_COUNT_JS)
    for i in range(min(ncards, 30)):
        await page.evaluate(_SCROLL_CARD_JS, i)
        await page.wait_for_timeout(120)
    await page.wait_for_timeout(700)

    data = await page.evaluate(_RECORD_JS)

    # No related lists on the page: they may be behind a "Related" tab (Event
    # pages). Choose it, let its cards load, and take the lists and files from
    # there - the fields were already read from Details.
    if not data.get("lists"):
        if await page.evaluate(_RELATED_TAB_JS) == "clicked":
            for _ in range(15):
                await page.wait_for_timeout(300)
                if await page.evaluate(_ARTICLE_COUNT_JS) > ncards:
                    break
            for i in range(min(await page.evaluate(_ARTICLE_COUNT_JS), 30)):
                await page.evaluate(_SCROLL_CARD_JS, i)
                await page.wait_for_timeout(120)
            await page.wait_for_timeout(700)
            more = await page.evaluate(_RECORD_JS) or {}
            data["lists"] = more.get("lists") or []
            data["docs"] = (data.get("docs") or []) + (more.get("docs") or [])

    docs = {doc_id: title for title, doc_id in data.get("docs", [])}
    # The card shows only the first few files; the rest are behind View All.
    # Most records have none, so this extra load is rare and buys completeness.
    for lst in data.get("lists", []):
        if not re.search(r"attach|file|note", lst.get("name", ""), re.I):
            continue
        if lst.get("count") and lst.get("viewAll"):
            try:
                await page.goto(origin + lst["viewAll"],
                                wait_until="domcontentloaded", timeout=60_000)
                await page.wait_for_timeout(3500)
                for title, doc_id in await page.evaluate(_DOCS_JS):
                    docs.setdefault(doc_id, title)
            except Exception as e:
                log.debug("attachments view-all failed for %s: %s", rid, e)

    attachments = []
    for doc_id, title in docs.items():
        payload = await _download_doc(page, file_host, doc_id)
        if payload:
            attachments.append(payload)
            report.attachments += 1
            report.bytes_downloaded += payload["byte_size"]
        else:
            report.errors.append(f"salesforce_file {rid}/{doc_id}: not downloaded")

    fields: dict[str, str] = {}
    sections = []
    for sec in data.get("sections", []):
        pairs = []
        for lab, val in sec.get("fields", []):
            cleaned = _clean_value(lab, val)
            if not cleaned:
                continue
            fields[lab] = cleaned
            pairs.append([lab, cleaned])
        if pairs:
            sections.append({"title": sec.get("title") or "Details", "fields": pairs})

    # Each related row links both the related record AND this one (an order
    # links its contact, a contact links its account), so the parent's own link
    # repeats down the list. Drop it: it is noise, and it is already the record
    # we are standing on.
    def _rows(lst):
        out, seen_href = [], set()
        for text, href in lst.get("rows", []):
            if rid in href or href in seen_href:
                continue
            seen_href.add(href)
            out.append({"name": text, "url": origin + href})
        return out

    related = [{
        "name": l["name"], "count": l.get("count"), "truncated": l.get("truncated"),
        "view_all": (origin + l["viewAll"]) if l.get("viewAll") else None,
        "rows": _rows(l),
    } for l in data.get("lists", [])]

    await ctx.ingest.post_item({
        "account_id": ctx.account_id,
        "display_name": ctx.display_name,
        "source": SOURCE,
        "item_id": rid,
        "folder_id": obj,
        "item_type": obj,
        "subject": name,
        "body_text": _render_body(name, data, rid),
        "attachments": attachments,
        "raw_meta": {
            **meta,
            "object": obj,
            "record_url": url,
            "deep": True,
            "deep_at": datetime.now(timezone.utc).isoformat(timespec="seconds"),
            "fields": fields,
            "sections": sections,
            "related": related,
            "files": [{"document_id": d, "title": t} for d, t in docs.items()],
            # False when the page had no field layout we know how to read, so
            # these can be found and redone once that page type is pinned.
            "layout_read": bool(layout),
            "layout": data.get("layout") or "",
            "reader": _READER,
        },
    })
    report.items_updated += 1


async def _run_records(page, ctx, origin: str, file_host: str, recs, report,
                       what: str, folders: set | None = None,
                       misses: dict | None = None) -> list[str] | None:
    """Open each record in turn. The ids done, or None if the session died."""
    total = len(recs)
    started = time.monotonic()
    done_ids: list[str] = []
    for done, rec in enumerate(recs, start=1):
        try:
            await _scrape_record(page, ctx, origin, file_host, rec, report, folders, misses)
            done_ids.append(rec[0])
        except _SessionExpired:
            msg = (f"session expired after {done - 1} of {total} {what}. "
                   "Re-send the bridge from the extension and run this again - "
                   "it resumes from where it stopped, nothing is lost.")
            ui.warn(SOURCE, msg)
            report.errors.append(f"salesforce_deep_session: {msg}")
            return None
        except Exception as e:
            ui.warn(SOURCE, f"  \u21b3 {rec[1][:40]}: {e}")
            report.errors.append(f"salesforce_deep {rec[0]}: {e}")

        if done % 10 == 0 or done == total:
            elapsed = time.monotonic() - started
            left = (total - done) * (elapsed / done)
            ui.info(SOURCE, f"  \u00b7 {done}/{total} {what} "
                            f"({elapsed / 60:.1f}m elapsed, ~{left / 60:.0f}m left, "
                            f"{report.attachments} file(s))")
    return done_ids


async def _deep_pass(page, ctx, origin: str, report) -> None:
    """Open every stored record that has no detail yet. Resumable by design."""
    objects = tuple(o.lower() for o in (ctx.deep_objects or ()))
    match = (ctx.deep_match or "").strip().lower()
    # A name match is for checking one record, so re-open it even if it already
    # has detail - otherwise the second check silently does nothing.
    pending = _records_to_deepen(ctx.account_id, redo=ctx.full or bool(match),
                                 objects=objects, match=match)
    file_host = origin.replace("lightning.force.com", "file.force.com")
    folders = _existing_folders(ctx.account_id)
    misses: dict[str, int] = {}

    done_ids: list[str] = []
    if not pending:
        if match:
            ui.warn(SOURCE, f"record detail: no stored record matches {ctx.deep_match!r}")
            return
        ui.ok(SOURCE, "record detail: every stored record already has it")
    else:
        if ctx.max_items:
            pending = pending[: ctx.max_items]
        scope = f" [{', '.join(ctx.deep_objects)}]" if ctx.deep_objects else ""
        again = sum(1 for r in pending if _read_again(r[4]))
        if again:
            scope += f", {again} of them saved earlier without fields"
        if match:
            scope += f" matching {ctx.deep_match!r}"
        ui.step(SOURCE, f"record detail: opening {len(pending)} record(s){scope}")
        got = await _run_records(page, ctx, origin, file_host, pending, report,
                                 "records", folders, misses=misses)
        if got is None:
            return
        done_ids = got

    if ctx.deep_follow:
        # A spot check follows only the records it just opened, one hop.
        await _follow_links(page, ctx, origin, file_host, report, folders,
                            only=set(done_ids) if match else None,
                            parent_objects=objects, misses=misses)


# How far to chase links in one run. Each round opens what the previous round's
# records point at; the next run carries on from the lake, so nothing is lost
# by stopping - this only bounds one sitting.
_FOLLOW_ROUNDS = 3


async def _follow_links(page, ctx, origin: str, file_host: str, report, folders: set,
                        only: set | None, parent_objects: tuple[str, ...],
                        misses: dict | None = None) -> None:
    """Save the records the related lists point at that no list view held.

    A record's related lists link Users, Orders, Kit Orders and records from
    views this account cannot open. Without them those links lead nowhere but
    back to Salesforce, so open each one and store it like any other record.
    """
    failed: set[str] = set()
    for rnd in range(1, _FOLLOW_ROUNDS + 1):
        refs = [r for r in _linked_records(ctx.account_id, only, parent_objects)
                if r[0] not in failed]
        if ctx.max_items:
            refs = refs[: ctx.max_items]
        if not refs:
            if rnd == 1:
                ui.ok(SOURCE, "linked records: every one the related lists point at is saved")
            return
        kinds: dict[str, int] = {}
        for r in refs:
            k = r[2] or _KEY_PREFIX.get(r[0][:3], f"{r[0][:3]}\u2026")
            kinds[k] = kinds.get(k, 0) + 1
        mix = ", ".join(f"{k} {n}" for k, n in sorted(kinds.items(), key=lambda kv: -kv[1]))
        ui.step(SOURCE, f"linked records, round {rnd}: opening {len(refs)} ({mix})")
        got = await _run_records(page, ctx, origin, file_host, refs, report,
                                 "linked records", folders, misses=misses)
        if got is None:
            return
        failed |= {r[0] for r in refs} - set(got)
        if only is not None:
            return
    ui.info(SOURCE, f"linked records: stopped after {_FOLLOW_ROUNDS} rounds; "
                    "the next run carries on from here")
