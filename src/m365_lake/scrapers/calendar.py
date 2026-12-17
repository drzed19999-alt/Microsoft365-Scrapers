"""Calendar DOM scraper (Outlook Web calendar, month view).

Reads events straight off the rendered month grid. Each event is a
role=button whose aria-label carries a subject followed by a time range, e.g.
"Lunch, 12:00 to 13:00, Tuesday, December 15, 2026". Empty time slots are also
role=button but their aria-label STARTS with the time (no subject) and they
carry id="selectedInterval_*", so they're excluded.

Captures the currently-shown month. The account this was pinned against had no
events, so the event-row shape is pinned defensively from the empty-slot markup
(subject-before-time heuristic); it will capture events once any exist.
"""
from __future__ import annotations

import hashlib
import logging

from m365_lake import log_ui as ui
from m365_lake.browser import CookiesExpired, goto_or_fail
from m365_lake.config import surface_url

from .base import ScrapeContext, ScrapeReport

log = logging.getLogger("m365_lake.scrapers.calendar")

SOURCE = "calendar"

# Harvest candidate event buttons: role=button with an aria-label, skipping the
# empty interval slots (id^='selectedInterval') and the "New event" command.
# A real event's aria-label has a subject BEFORE the "HH:MM to HH:MM" time; an
# empty slot's begins with the time. We split on that to get subject + when.
_EVENTS_JS = r"""() => {
  const out = [];
  const timeRe = /(?:de\s+)?(\d{1,2}:\d{2})\s+(?:to|à|-|–)\s+(\d{1,2}:\d{2})/i;
  for (const e of document.querySelectorAll("[role='button'][aria-label]")) {
    const id = e.getAttribute('id') || '';
    if (id.startsWith('selectedInterval')) continue;      // empty slot
    const label = (e.getAttribute('aria-label') || '').trim();
    if (!label || label.length < 4) continue;
    const isAllDay = /(?:all day|toute la journée|journée entière)/i.test(label);
    const m = label.match(timeRe);
    let subject = '';
    if (m) {
      subject = label.slice(0, m.index).replace(/[,\s]+$/, '').trim();
    } else if (isAllDay) {
      subject = label.replace(/,?\s*(?:all day|toute la journée|journée entière).*$/i, '').trim();
    } else {
      continue;                                           // not an event label
    }
    if (!subject) continue;                               // empty slot / chrome
    out.push({ subject, when: label });
  }
  return out;
}"""


async def scrape(ctx: ScrapeContext) -> ScrapeReport:
    report = ScrapeReport(source=SOURCE)
    seen = await ctx.ingest.seen_ids(ctx.account_id, SOURCE) if not ctx.full else set()
    budget = ctx.max_items

    url = surface_url(ctx.account_id, "calendar")
    if not url:
        ui.err(SOURCE, "no calendar url for this account type")
        report.errors.append("calendar not available for this account type")
        return report
    # Month view shows ~5-6 weeks of events in one page; prefer it over week.
    url = url.replace("/view/week", "/view/month")

    ui.step(SOURCE, f"navigating to {url}")
    page = await ctx.browser.new_page()
    try:
        await goto_or_fail(page, url)
    except CookiesExpired as e:
        ui.err(SOURCE, "cookies expired — re-run `m365-lake login`")
        report.errors.append(f"cookies_expired: {e}")
        await page.close()
        return report

    ui.info(SOURCE, "waiting for the calendar grid to render…")
    await page.wait_for_timeout(6000)

    await ctx.ingest.post_folder({
        "account_id": ctx.account_id,
        "display_name": ctx.display_name,
        "source": SOURCE,
        "folder_id": "default",
        "name": "Calendar",
        "full_path": "Calendar",
    })

    try:
        events = await page.evaluate(_EVENTS_JS)
    except Exception as e:
        events = []
        report.errors.append(f"read events: {e}")

    # Dedupe by the full aria-label (stable within a view).
    uniq: dict[str, dict] = {}
    for ev in events:
        key = (ev.get("when") or ev.get("subject") or "").strip()
        if key and key not in uniq:
            uniq[key] = ev

    ui.ok(SOURCE, f"{len(uniq)} events on the visible month")
    if not uniq:
        ui.info(SOURCE, "  · no events in view (calendar may be empty this month)")

    for key, ev in uniq.items():
        if budget is not None and budget <= 0:
            break
        eid = hashlib.sha1(key.encode("utf-8", errors="replace")).hexdigest()[:20]
        if eid in seen:
            report.items_skipped += 1
            continue
        await ctx.ingest.post_item({
            "account_id": ctx.account_id,
            "display_name": ctx.display_name,
            "source": SOURCE,
            "item_id": eid,
            "folder_id": "default",
            "item_type": "event",
            "subject": ev.get("subject") or "(untitled event)",
            "sender_name": None,
            "sender_address": None,
            "recipients": [],
            "received_at": ev.get("when"),
            "body_text": ev.get("when") or "",
            "raw_meta": {"aria_label": ev.get("when")},
            "attachments": [],
        })
        report.items_new += 1
        seen.add(eid)
        if budget is not None:
            budget -= 1

    await page.close()
    return report
