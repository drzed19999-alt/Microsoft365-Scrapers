"""Microsoft To Do DOM scraper — consumer surface at to-do.live.com.

Personal To Do tasks are served by the OWA-hosted app at to-do.live.com, which
rides the existing live.com session (no passkey, no separate OAuth, headless is
fine). to-do.OFFICE.com is the work surface and only shows a marketing page for
personal accounts, so this scraper targets to-do.live.com.

Pinned against a signed-in dump:
  * Left-rail lists: <li class="listItem-container"> (and <li class="todayToolbar">
    for My Day) with aria-label "<Name>, <N> tasks[, Selected]".
  * Task grid: role=grid with role=row rows; the header row is .grid-header-row
    (skipped). Each task row is div.grid-row[role='row'] and holds a cell
    id="<TASK_ID>_markTaskAsComplete" whose aria-label begins with the task
    title, a role=checkbox for completion, and gridcells (Title/Due/Importance).

Smart/virtual lists (My Day, Important, Planned, Assigned to me, Flagged email)
are views over real lists, so they are skipped to avoid duplicates; real lists
(Tasks inbox + any custom lists) are scraped.
"""
from __future__ import annotations

import contextlib
import logging
import re

from m365_lake import log_ui as ui
from m365_lake.browser import BrowserSession, CookiesExpired, goto_or_fail
from m365_lake.config import LOGIN_REDIRECT_HOSTS, paths, surface_url

from .base import ScrapeContext, ScrapeReport

log = logging.getLogger("m365_lake.scrapers.todo")

SOURCE = "todo"

# Text that only appears on the signed-out marketing/landing page (EN + FR).
_MARKETING = (
    "download to do", "to do gives you focus", "welcome to to do",
    "télécharger to do", "bienvenue dans to do",
)

# Left-rail list items carry "<Name>, <N> tasks[, Selected]" or localized
# equivalents like "Tâches, 2 tâches" / "Ma journée, 0 tâche, Sélectionné".
LIST_ITEM = "li.listItem-container, li.todayToolbar, li[class*='listItem']"
_LIST_ARIA_RE = re.compile(
    r"^(?P<name>.+?),\s*(?P<count>\d+)\s*(?:tasks?|tâches?|tareas?|aufgaben?|attività|tarefas?)\b",
    re.I,
)

# Smart/virtual lists (views, not containers) — skip to avoid duplicate tasks (EN + FR + ES + DE).
_SMART_LISTS = {
    "my day", "important", "planned", "assigned to me", "flagged email",
    "ma journée", "planifié", "affecté à moi", "attribué à moi",
    "courrier avec indicateur", "courriers avec indicateur",
    "mi día", "importante", "planeado", "asignado a mí", "correo marcado",
    "mein tag", "wichtig", "geplant", "mir zugewiesen", "gekennzeichnete e-mail",
}

_LISTS_JS = r"""
() => {
  const out = [];
  for (const el of document.querySelectorAll(
      "li.listItem-container, li.todayToolbar, li[class*='listItem']")) {
    const al = el.getAttribute('aria-label') || '';
    if (/,\s*\d+\s*(?:tasks?|tâches?|tareas?|aufgaben?|attività|tarefas?)\b/i.test(al)) out.push(al);
  }
  return out;
}
"""

# Harvest task rows from the currently open list's grid.
_TASKS_JS = r"""
() => {
  const rows = [...document.querySelectorAll("div.grid-row[role='row']")];
  return rows.map(r => {
    const cell = r.querySelector("[id$='_markTaskAsComplete']");
    const id = cell ? cell.id.replace(/_markTaskAsComplete$/, '') : null;
    let title = '';
    if (cell) {
      const al = cell.getAttribute('aria-label') || '';
      title = al.split(/\s*(?:Mark as (?:completed|not completed)|Marquer comme (?:terminée?|non terminée?))/i)[0].trim();
    }
    if (!title) title = (r.innerText || '').split('\n')[0].trim();
    const cb = r.querySelector("[role='checkbox']");
    const completed = cb ? (cb.getAttribute('aria-checked') === 'true') : false;
    const cells = [...r.querySelectorAll("[role='gridcell']")]
      .map(c => (c.innerText || '').trim()).filter(Boolean);
    return {id, title, completed, cells};
  }).filter(t => t.id || t.title);
}
"""


def _is_signed_out(url: str, title: str, body: str) -> bool:
    u, t, b = (url or "").lower(), (title or "").lower(), (body or "").lower()
    if any(h in u for h in LOGIN_REDIRECT_HOSTS):
        return True
    if any(s in b for s in _MARKETING) and "my day" not in b and "ma journée" not in b:
        return True
    return False


async def _harvest_list_names(page) -> list[str]:
    try:
        return await page.evaluate(_LISTS_JS)
    except Exception:
        return []


async def _open_list(page, aria_label: str) -> bool:
    """Click a left-rail list by its aria-label and wait for its grid."""
    try:
        loc = page.locator(f"li[aria-label=\"{aria_label}\"]").first
        if not await loc.count():
            # aria-label may carry a trailing ", Selected"; match on the prefix.
            prefix = aria_label.split(",")[0]
            loc = page.locator(f"li[aria-label^=\"{prefix},\"]").first
        if not await loc.count():
            return False
        await loc.click(timeout=4000)
    except Exception:
        return False
    try:
        await page.wait_for_selector("div.grid-row[role='row']", timeout=6000)
    except Exception:
        pass
    await page.wait_for_timeout(1200)
    return True


async def _harvest_tasks(page) -> list[dict]:
    """Read task rows, scrolling the grid to load any virtualized rows."""
    by_id: dict = {}
    extra = 0
    stable = 0
    for _ in range(14):
        before = len(by_id)
        for t in await page.evaluate(_TASKS_JS):
            key = t["id"] or f"t{extra}"
            if not t["id"]:
                extra += 1
            by_id.setdefault(key, t)
        try:
            await page.evaluate(
                "() => { const g = document.querySelector(\"[role='grid']\");"
                " if (g) g.scrollTop = g.scrollHeight; }")
        except Exception:
            pass
        await page.wait_for_timeout(500)
        stable = stable + 1 if (by_id and len(by_id) == before) else 0
        if stable >= 2:
            break
    return list(by_id.values())


async def scrape(ctx: ScrapeContext) -> ScrapeReport:
    report = ScrapeReport(source=SOURCE)
    seen = await ctx.ingest.seen_ids(ctx.account_id, SOURCE) if not ctx.full else set()
    budget = ctx.max_items

    url = surface_url(ctx.account_id, "todo")
    if not url:
        ui.err(SOURCE, "no To Do url for this account type")
        report.errors.append("todo not available for this account type")
        return report

    ui.step(SOURCE, f"navigating to {url}")
    page = await ctx.browser.new_page()
    h1_session: BrowserSession | None = None
    try:
        try:
            await goto_or_fail(page, url)
        except CookiesExpired as e:
            ui.err(SOURCE, "cookies expired — re-run `m365-lake login`")
            report.errors.append(f"cookies_expired: {e}")
            return report
        except Exception as e:
            if "ERR_HTTP2_PROTOCOL_ERROR" not in str(e):
                raise
            # Datacenter / RDP IPs sometimes hit Akamai HTTP/2 resets on to-do.live.com;
            # retry automatically in an HTTP/1.1 browser session.
            ui.info(SOURCE, "HTTP/2 reset by edge CDN — retrying over HTTP/1.1…")
            await page.close()
            h1_session = BrowserSession(
                ctx.account_id,
                headless=getattr(ctx.browser, "headless", True),
                disable_http2=True,
                proxy_override=getattr(ctx.browser, "proxy_override", None),
            )
            await h1_session.__aenter__()
            page = await h1_session.new_page()
            try:
                await goto_or_fail(page, url)
            except CookiesExpired as ce:
                ui.err(SOURCE, "cookies expired — re-run `m365-lake login`")
                report.errors.append(f"cookies_expired: {ce}")
                return report

        return await _scrape_loaded_todo(ctx, page, url, report, seen, budget)
    finally:
        with contextlib.suppress(Exception):
            await page.close()
        if h1_session is not None:
            with contextlib.suppress(Exception):
                await h1_session.__aexit__(None, None, None)


async def _scrape_loaded_todo(ctx, page, url, report, seen, budget) -> ScrapeReport:
    ui.info(SOURCE, "waiting for To Do to render…")
    try:
        await page.wait_for_selector(LIST_ITEM, timeout=20_000)
    except Exception:
        pass
    await page.wait_for_timeout(1500)

    title = await page.title()
    try:
        body = await page.inner_text("body", timeout=4000)
    except Exception:
        body = ""

    if _is_signed_out(page.url, title, body):
        dump = paths().logs / f"{ctx.account_id}-todo-debug.html"
        try:
            dump.write_text(await page.content(), encoding="utf-8", errors="replace")
        except Exception:
            pass
        msg = (f"To Do isn't signed in on this session. Re-run `m365-lake login`, "
               f"open {url}, sign in (password is fine — "
               f"pick 'Sign-in options' to skip the passkey), then scrape again.")
        ui.warn(SOURCE, msg)
        report.errors.append("todo_not_authenticated: " + msg)
        await page.close()
        return report

    # Enumerate the left-rail lists, keeping only real (non-smart) lists.
    names = await _harvest_list_names(page)
    targets: list[tuple[str, str, int]] = []  # (name, aria_label, count)
    for al in names:
        m = _LIST_ARIA_RE.match(al)
        if not m:
            continue
        name = m.group("name").strip()
        if name.lower() in _SMART_LISTS:
            continue
        targets.append((name, al, int(m.group("count"))))

    if not targets:
        ui.warn(SOURCE, "signed in but found no task lists")
        await page.close()
        return report
    ui.ok(SOURCE, f"found {len(targets)} list(s): " + ", ".join(
        f"{n} ({c})" for n, _, c in targets))

    for name, aria_label, _count in targets:
        if budget is not None and budget <= 0:
            break
        await ctx.ingest.post_folder({
            "account_id": ctx.account_id,
            "display_name": ctx.display_name,
            "source": SOURCE,
            "folder_id": name,
            "name": name,
            "full_path": name,
        })
        if not await _open_list(page, aria_label):
            ui.warn(SOURCE, f"couldn't open list {name!r}")
            report.errors.append(f"list_open_failed:{name}")
            continue
        tasks = await _harvest_tasks(page)
        ui.info(SOURCE, f"· {name!r}: {len(tasks)} tasks")

        for t in tasks:
            if budget is not None and budget <= 0:
                break
            tid = t["id"] or f"{name}:{t['title']}"
            if tid in seen:
                report.items_skipped += 1
                continue
            cols = t.get("cells") or []
            await ctx.ingest.post_item({
                "account_id": ctx.account_id,
                "display_name": ctx.display_name,
                "source": SOURCE,
                "item_id": tid,
                "folder_id": name,
                "item_type": "todo_task",
                "subject": t["title"],
                "sender_name": None,
                "sender_address": None,
                "recipients": [],
                "received_at": None,
                "body_text": t["title"],
                "raw_meta": {
                    "list": name,
                    "completed": t["completed"],
                    "columns": cols,
                },
                "attachments": [],
            })
            report.items_new += 1
            seen.add(tid)
            if budget is not None:
                budget -= 1

    await page.close()
    return report
