"""OneDrive DOM scraper.

Works against both business OneDrive (SPFx file list) and personal OneDrive
(onedrive.live.com, which uses a completely different React UI). Each row gets
clicked, then the toolbar Download command is used to pull the file.

Narration goes through m365_lake.log_ui so you can watch what happens.
"""
from __future__ import annotations

import base64
import contextlib
import logging
import re
from pathlib import Path
from urllib.parse import parse_qsl, urlsplit

from m365_lake import log_ui as ui
from m365_lake.browser import CookiesExpired, goto_or_fail, scroll_until_stable
from m365_lake.config import account_type, paths, surface_urls

from .base import ScrapeContext, ScrapeReport

log = logging.getLogger("m365_lake.scrapers.onedrive")

SOURCE = "onedrive"

# Exact selectors confirmed from a live onedrive.live.com ("My files") DOM.
# The list is an odsp "spartan" DetailsList: a role=grid with one role=row per
# item, data-automationid="row-<n>". The name lives in a rowheader cell under
# data-automationid="field-LinkFilename"; the type icon (file ext vs folder) is
# an <img aria-label> inside the field-DocIcon cell.
ROW_SELECTORS = [
    "div[role='row'][data-automationid^='row-']",
    "div[role='row'][data-selection-index]",
    "div[role='row']",
]

# The filename cell. Data rows carry it as role=rowheader; the column-header row
# carries it as role=columnheader (title="Name"). Business OneDrive (SharePoint
# Online) uses either field-LinkFilename (modern spartan) or FieldRenderer-name.
NAME_CELL = (
    "[data-automationid='field-LinkFilename'], "
    "[data-automationid='FieldRenderer-name'], "
    "[data-automationid='FieldRender-name']"
)
NAME_CELL_DATA = (
    "[role='rowheader'][data-automationid='field-LinkFilename'], "
    "[role='gridcell'] [data-automationid='FieldRenderer-name'], "
    "[role='rowheader'] [data-automationid='FieldRenderer-name'], "
    "[data-automationid='FieldRender-name']"
)
NAME_TEXT = (
    "[role='rowheader'][data-automationid='field-LinkFilename'] span[data-id='heroField'], "
    "[role='rowheader'][data-automationid='field-LinkFilename'] span[title], "
    "[role='rowheader'][data-automationid='field-LinkFilename'] span, "
    "[data-automationid='FieldRenderer-name'], "
    "a[data-automationid='FieldRender-name']"
)
ICON_IMG = "[data-automationid='field-DocIcon'] img"
SELECTION_CHECKBOX = "input[data-automationid='selection-checkbox']"
MORE_ACTIONS = "button[data-automationid='moreActionsHeroField']"

# Toolbar / context-menu Download command across locales (EN, FR, ES, DE, IT, PT, NL).
# ODSP uses data-automationid='downloadCommand' and/or Fluent icon data-icon-name='Download'
# independent of UI language, plus localized labels in Fluent v9 menus.
COMMAND_DOWNLOAD = [
    "button[data-automationid='downloadCommand']",
    "[role='menuitem'][data-automationid='downloadCommand']",
    "button[data-automationid='download']",
    "[role='menuitem'][data-automationid='download']",
    "[data-command-key='download']",
    "[role='menuitem']:has(i[data-icon-name='Download'])",
    "button:has(i[data-icon-name='Download'])",
    "button[name='Download']",
    "button[name='Télécharger']",
    "button[aria-label='Download']",
    "button[aria-label='Télécharger']",
    "button[aria-label^='Download']",
    "button[aria-label^='Télécharger']",
    "[role='menuitem']:has-text('Download')",
    "[role='menuitem']:has-text('Télécharger')",
    "[role='menuitem']:has-text('Descargar')",
    "[role='menuitem']:has-text('Herunterladen')",
    "[role='menuitem']:has-text('Scarica')",
    "[role='menuitem']:has-text('Baixar')",
    "[role='menuitem']:has-text('Downloaden')",
    "button:has-text('Download')",
    "button:has-text('Télécharger')",
]

# aria-label substrings on the type icon that mean "folder" (localized variants).
FOLDER_ICON_MARKERS = ("folder", "dossier", "carpeta", "ordner", "cartella")

# OneDrive's 2FA-locked Personal Vault row cannot be downloaded as a file.
VAULT_NAMES = {
    "personal vault", "coffre-fort", "coffre-fort personnel",
    "almacén personal", "persönlicher tresor", "cassaforte personale",
}


async def scrape(ctx: ScrapeContext) -> ScrapeReport:
    report = ScrapeReport(source=SOURCE)
    seen = await ctx.ingest.seen_ids(ctx.account_id, SOURCE) if not ctx.full else set()
    budget = ctx.max_items

    urls = surface_urls(ctx.account_id, "onedrive")
    if not urls:
        ui.err(SOURCE, "no landing url for this account type")
        report.errors.append("onedrive not available for this account type")
        return report
    url = urls[0]

    ui.step(SOURCE, f"navigating to {url}")
    page = await ctx.browser.new_page()
    try:
        await goto_or_fail(page, url)
    except CookiesExpired as e:
        ui.err(SOURCE, "cookies expired — re-run `m365-lake login`")
        report.errors.append(f"cookies_expired: {e}")
        await page.close()
        return report

    # Personal OneDrive sometimes lands on the marketing site (no host-specific
    # cookies yet) or on the dashboard / Home view (needs to be driven into the
    # "My files" file list, which the ?v=browse URL does not always open to).
    atype = account_type(ctx.account_id)
    if atype == "personal":
        await _bounce_if_marketing(page)
        if _landed_on_marketing(page.url):
            msg = (
                "landed on the OneDrive marketing page — your saved session has "
                "no onedrive.live.com cookies. Re-run `m365-lake login acme "
                "--personal` and this time open https://onedrive.live.com/ in "
                "the browser window (sign in, let the file list load) before "
                "closing it."
            )
            ui.err(SOURCE, msg)
            report.errors.append(msg)
            await page.close()
            return report

    ui.info(SOURCE, f"on {page.url}")
    ui.info(SOURCE, "reaching the file list…")
    ready = await _reach_file_list(page, atype=atype, plans=tuple(urls[1:]))
    if not ready:
        ui.warn(SOURCE, "file list never rendered; current page: " + page.url)

    await ctx.ingest.post_folder({
        "account_id": ctx.account_id,
        "display_name": ctx.display_name,
        "source": SOURCE,
        "folder_id": "root",
        "name": "My files",
        "full_path": "/",
    })

    entries = await _list_entries(page)
    if not entries:
        ui.warn(SOURCE, "no rows found — saving DOM dump for inspection")
        await _dump_dom(page, ctx.account_id)
        report.errors.append(
            "no rows found; DOM dump saved to "
            f"{paths().logs / f'{ctx.account_id}-onedrive-dom.html'}"
        )
        await page.close()
        return report

    ui.ok(SOURCE, f"root level: {len(entries)} entries")

    dumped_on_fail = False
    async for entry in _walk_tree(
        page, atype,
        entries=entries, path="/", folder_id="root",
        depth=0, visited=set(), caps={"folders": _MAX_FOLDERS},
    ):
        if budget is not None and budget <= 0:
            break
        if entry["is_folder"]:
            ui.info(SOURCE, f"folder: {entry['path']}")
            await ctx.ingest.post_folder({
                "account_id": ctx.account_id,
                "display_name": ctx.display_name,
                "source": SOURCE,
                "folder_id": entry["path"],
                "name": entry["name"],
                "full_path": entry["path"],
            })
            continue

        iid = entry["path"]
        if iid in seen:
            ui.info(SOURCE, f"  · seen: {entry['name']}")
            report.items_skipped += 1
            continue

        ui.step(SOURCE, f"downloading: {entry['name']}")
        atts_payload: list[dict] = []
        try:
            payload = await _download_row(page, entry["row_key"], ctx.account_id)
            if payload:
                atts_payload.append(payload)
                report.attachments += 1
                report.bytes_downloaded += payload["byte_size"]
                ui.ok(SOURCE, f"  ↳ {payload['byte_size']} bytes → blob")
            else:
                ui.warn(SOURCE, f"  ↳ no download produced for {entry['name']}")
                # First failure: capture the file row AND its opened ⋯ menu so
                # the Download control for this OneDrive UI/locale can be pinned
                # from real markup instead of guessed. (Downloads work on the EN
                # UI; some FR/newer builds expose the per-row menu differently.)
                if not dumped_on_fail:
                    dumped_on_fail = True
                    with contextlib.suppress(Exception):
                        await _dump_download_probe(page, entry["row_key"], ctx.account_id)
                    with contextlib.suppress(Exception):
                        await _dump_dom(page, ctx.account_id)
        except Exception as e:
            ui.err(SOURCE, f"  ↳ download failed: {e}")
            report.errors.append(f"download {iid}: {e}")

        await ctx.ingest.post_item({
            "account_id": ctx.account_id,
            "display_name": ctx.display_name,
            "source": SOURCE,
            "item_id": iid,
            "folder_id": entry["parent"],
            "item_type": "file",
            "subject": entry["name"],
            "sender_name": None,
            "sender_address": None,
            "recipients": [],
            "received_at": entry.get("modified_at"),
            "body_text": iid,
            "raw_meta": {"folder_path": entry["parent"], "web_url": page.url},
            "attachments": atts_payload,
        })
        report.items_new += 1
        seen.add(iid)
        if budget is not None:
            budget -= 1

    await page.close()
    return report


async def _wait_for_list(page, *, timeout_ms: int) -> bool:
    """Poll until named filename cells render (not just empty virtualized shells).

    ODC's SPA paints the grid chrome within a second but fills rows a beat later,
    so waiting on a bare role=row returns too early. We wait on the actual
    filename cell having text, which is the only reliable "data is here" signal.
    """
    import time as _t
    deadline = _t.monotonic() + timeout_ms / 1000
    last_report = 0.0
    while _t.monotonic() < deadline:
        try:
            cells = page.locator(NAME_TEXT)
            n = await cells.count()
            if n > 0:
                txt = (await cells.first.inner_text(timeout=1000)).strip()
                if txt:
                    await page.wait_for_timeout(1200)  # let the rest settle
                    return True
        except Exception:
            pass
        now = _t.monotonic()
        if now - last_report > 5:
            ui.info(SOURCE, f"  · still loading… ({int(deadline - now)}s left)")
            last_report = now
        await page.wait_for_timeout(1000)
    return False


def _landed_on_marketing(url: str) -> bool:
    return "microsoft.com" in url and "live.com" not in url


async def _bounce_if_marketing(page) -> None:
    """If we hit www.microsoft.com (marketing redirect), try the mru view."""
    if not _landed_on_marketing(page.url):
        return
    for retry_url in (
        "https://onedrive.live.com/?qt=mru",
        "https://onedrive.live.com/?v=browse",
        "https://onedrive.live.com/?id=root",
    ):
        ui.info(SOURCE, f"bounced to marketing; retrying {retry_url}")
        try:
            await page.goto(retry_url, wait_until="domcontentloaded", timeout=30_000)
            await page.wait_for_timeout(2500)
        except Exception as e:
            ui.warn(SOURCE, f"  ↳ retry failed: {e}")
            continue
        if not _landed_on_marketing(page.url):
            return


async def _click_my_files(page) -> bool:
    """Click 'My files' in the left rail if present. Returns True if clicked."""
    for selector in (
        "a[data-automationid='MyFiles']",
        "button[data-automationid='MyFiles']",
        "a[aria-label*='My files' i]",
        "a[aria-label*='Mes fichiers' i]",
        "a[href*='view=0']",
        "a:has-text('My files')",
        "a:has-text('Mes fichiers')",
        "button:has-text('My files')",
        "button:has-text('Mes fichiers')",
        "div[role='menuitem']:has-text('My files')",
        "div[role='menuitem']:has-text('Mes fichiers')",
        "span:has-text('My files')",
        "span:has-text('Mes fichiers')",
    ):
        try:
            loc = page.locator(selector).first
            if await loc.count() and await loc.is_visible():
                await loc.click(timeout=2500)
                ui.info(SOURCE, "clicked 'My files'")
                await page.wait_for_timeout(1500)
                return True
        except Exception:
            continue
    return False


async def _reach_file_list(page, *, atype: str = "work", plans: tuple[str, ...] = ()) -> bool:
    """Get to the rendered 'My files' grid for either work or personal OneDrive.

    For personal accounts, ?v=browse sometimes opens the Home dashboard, so we
    fall back across onedrive.live.com deep links. For work accounts (OneDrive
    for Business on <tenant>-my.sharepoint.com), we NEVER navigate to live.com;
    instead we wait for the office.com launcher redirect to settle onto
    onedrive.aspx, click 'My files', and fall back to `?view=0` on the tenant
    onedrive.aspx host if it landed on the Home view (`?view=1`).

    `plans` are extra work-account URLs to try in order if that fails — the
    tenant-direct hosts from config.surface_urls(). They matter because
    office.com/launch/onedrive now redirects to onedrive.cloud.microsoft,
    which can answer with "sign-in isn't working right now".
    """
    if atype == "personal":
        personal_plans: tuple[str | None, ...] = (
            None,
            "https://onedrive.live.com/?id=root",
            "https://onedrive.live.com/?v=browse",
            "https://onedrive.live.com/?id=root&qt=allmyfiles",
        )
        for url in personal_plans:
            if url is not None:
                ui.info(SOURCE, f"  · file list not up yet; navigating {url}")
                try:
                    await page.goto(url, wait_until="domcontentloaded", timeout=30_000)
                    await page.wait_for_timeout(2500)
                except Exception as e:
                    ui.warn(SOURCE, f"  ↳ nav failed: {e}")
                    continue
            await _click_my_files(page)
            if await _wait_for_list(page, timeout_ms=18_000):
                return True
        return False

    # Work / OneDrive for Business: allow time for office.com/launch/onedrive redirect.
    for _ in range(10):
        if "sharepoint.com" in page.url or "cloud.microsoft" in page.url:
            break
        await page.wait_for_timeout(1500)

    await _click_my_files(page)
    if await _wait_for_list(page, timeout_ms=25_000):
        return True

    if await _force_my_files_view(page):
        return True

    # Tenant-direct fallbacks: the office.com launcher is no longer reliable, so
    # try the tenant's own -my.sharepoint.com host before giving up.
    for url in plans:
        ui.info(SOURCE, f"  · file list not up yet; navigating {url}")
        try:
            await page.goto(url, wait_until="domcontentloaded", timeout=30_000)
            await page.wait_for_timeout(2500)
        except Exception as e:
            ui.warn(SOURCE, f"  ↳ nav failed: {e}")
            continue
        await _click_my_files(page)
        if await _wait_for_list(page, timeout_ms=20_000):
            return True
        if await _force_my_files_view(page):
            return True
    return False


async def _force_my_files_view(page) -> bool:
    """On <tenant>-my.sharepoint.com/.../onedrive.aspx, force `?view=0` ("My files").

    MySiteRedirect and the launcher both tend to land on the Home view
    (`?view=1`), which renders tiles rather than the file grid.
    """
    m = re.match(
        r"(https?://[^/?#]+/personal/[^/?#]+/_layouts/15/onedrive\.aspx)", page.url, re.I
    )
    if not m:
        return False
    my_files_url = f"{m.group(1)}?view=0"
    ui.info(SOURCE, f"  · forcing OneDrive for Business 'My files' view: {my_files_url}")
    try:
        await page.goto(my_files_url, wait_until="domcontentloaded", timeout=30_000)
        await page.wait_for_timeout(2500)
    except Exception as e:
        ui.warn(SOURCE, f"  ↳ nav failed: {e}")
        return False
    return await _wait_for_list(page, timeout_ms=20_000)


# A trailing ".<ext>" of 1-5 chars means it's a file. Folders never have one.
_EXT_RE = re.compile(r"\.[A-Za-z0-9]{1,5}$")


async def _list_entries(page) -> list[dict]:
    """Return one entry per real file/folder row.

    A real data row is identified by having a selection-checkbox AND a stable
    data-automationid="row-<n>"; the column-header row (role=columnheader name
    cell, no checkbox) is excluded. We capture the data-automationid so each row
    can be re-located by a stable selector at download time — nth() indices go
    stale once selection reorders the grid.
    """
    best: tuple[int, list[dict], str] = (0, [], "")
    for sel in ROW_SELECTORS:
        try:
            if await page.locator(sel).count() == 0:
                continue
            await scroll_until_stable(page, sel, max_loops=25, idle_ms=700)
            rows = page.locator(sel)
            n = await rows.count()
            out: list[dict] = []
            for i in range(n):
                row = rows.nth(i)
                try:
                    # Real data rows have a data name cell; the column-header row
                    # has role=columnheader instead, so this drops "Name".
                    if await row.locator(NAME_CELL_DATA).count() == 0:
                        continue
                    row_key = (
                        await row.get_attribute("data-automationid")
                        or await row.get_attribute("data-selection-index")
                    )
                    name = await _row_name(row)
                    if not name or row_key is None:
                        continue
                    if name.strip().lower() in VAULT_NAMES:
                        ui.info(SOURCE, f"  · skipping Personal Vault shortcut: {name}")
                        continue
                    is_folder = await _row_is_folder(row, name)
                except Exception:
                    continue
                out.append({"name": name, "is_folder": is_folder, "row_key": str(row_key)})
            if len(out) > best[0]:
                best = (len(out), out, sel)
        except Exception:
            continue
    if best[0]:
        ui.info(SOURCE, f"matched {best[0]} rows via: {best[2]}")
    return best[1]


async def _row_name(row) -> str:
    # Preferred: the hero filename span's text or title, or FieldRenderer-name button/link.
    for sel in (
        "span[data-id='heroField']",
        "[data-automationid='FieldRenderer-name']",
        "a[data-automationid='FieldRender-name']",
        "[data-automationid='field-LinkFilename'] span[title]",
        "[data-automationid='field-LinkFilename'] span",
    ):
        try:
            el = row.locator(sel).first
            if await el.count():
                t = (await el.get_attribute("title")) or (await el.inner_text(timeout=500))
                t = (t or "").strip()
                if t:
                    return t
        except Exception:
            continue
    # Fallback: the selection checkbox carries the item name as aria-label.
    try:
        cb = row.locator(SELECTION_CHECKBOX).first
        if await cb.count():
            t = (await cb.get_attribute("aria-label") or "").strip()
            if t:
                return t
    except Exception:
        pass
    return ""


async def _row_is_folder(row, name: str) -> bool:
    """Folder detection: icon aria-label first, then absence of a file extension.

    The icon <img> can lag the name text on first paint, so we don't rely on it
    alone — a name with no trailing .ext is treated as a folder.
    """
    try:
        img = row.locator(ICON_IMG).first
        if await img.count():
            label = (await img.get_attribute("aria-label") or "").lower()
            if any(m in label for m in FOLDER_ICON_MARKERS):
                return True
            if label.startswith("."):
                return False
    except Exception:
        pass
    # Icon unavailable/ambiguous — fall back to the name.
    return _EXT_RE.search(name) is None


_MAX_DEPTH = 8          # how deep to recurse into nested folders
_MAX_FOLDERS = 300      # safety cap on total folders entered per scrape


async def _walk_tree(page, atype, *, entries, path, folder_id, depth, visited, caps):
    """Yield every file/folder in the tree, descending into subfolders.

    Files at a level are yielded (and downloaded by the caller) BEFORE any descent,
    so even if entering a subfolder fails, this level's files are already captured —
    descent can only add data, never regress. Folders are entered by dispatch
    dblclick (overlay-proof) and verified by a grid/URL change; we return to the
    parent via its saved URL (personal OneDrive is URL-addressable, ?id=...).
    """
    subfolders: list[tuple[str, str]] = []
    for e in entries:
        child_path = _join(path, e["name"])
        is_folder = e["is_folder"]
        yield {
            "name": e["name"],
            "path": child_path + "/" if is_folder else child_path,
            "parent": folder_id,
            "is_folder": is_folder,
            "row_key": e["row_key"],
        }
        if is_folder:
            subfolders.append((e["name"], child_path + "/"))

    if depth >= _MAX_DEPTH or not subfolders:
        return

    here = page.url
    for name, child in subfolders:
        if caps["folders"] <= 0:
            break
        if child in visited:
            continue
        visited.add(child)
        if not await _enter_folder(page, name, atype):
            log.debug("could not descend into %s", child)
            with contextlib.suppress(Exception):
                await _dump_descent_once(page, name)
            await _return_to(page, here, atype)
            continue
        # A descent that "succeeded" but left us on the view we came from (or on
        # one already walked) means the grid never really moved. Recursing there
        # would re-read this level under a deeper name, forever.
        key = _view_key(page.url)
        if key == _view_key(here) or key in visited:
            ui.warn(SOURCE, f"  ↳ {child} did not open a new view; skipping")
            await _return_to(page, here, atype)
            continue
        visited.add(key)
        caps["folders"] -= 1
        ui.info(SOURCE, f"  ↓ entered {child}")
        sub_entries = await _list_entries(page)
        async for sub in _walk_tree(
            page, atype, entries=sub_entries, path=child.rstrip("/"),
            folder_id=child, depth=depth + 1, visited=visited, caps=caps,
        ):
            yield sub
        await _return_to(page, here, atype)


async def _first_row_name(page) -> str | None:
    try:
        r = page.locator("div[role='row'][data-automationid^='row-']").first
        if await r.count():
            return await _row_name(r)
    except Exception:
        pass
    return None


async def _find_row_by_name(page, name: str, *, want_folder: bool):
    try:
        rows = page.locator("div[role='row'][data-automationid^='row-']")
        n = await rows.count()
        for i in range(n):
            r = rows.nth(i)
            try:
                nm = await _row_name(r)
            except Exception:
                continue
            if nm == name and (not want_folder or await _row_is_folder(r, nm)):
                return r
    except Exception:
        pass
    return None


async def _grid_changed(page, before_url: str, before_first: str | None) -> bool:
    for _ in range(20):
        await page.wait_for_timeout(300)
        if page.url != before_url:
            return True
        cur = await _first_row_name(page)
        if cur and cur != before_first:
            return True
    return False


async def _enter_folder(page, name: str, atype: str) -> bool:
    """Open a subfolder by dispatch-dblclick on its name (overlay-proof), with a
    select+Enter fallback. Returns True once the grid or URL changes."""
    before_url = page.url
    before_first = await _first_row_name(page)
    row = await _find_row_by_name(page, name, want_folder=True)
    if row is None:
        return False
    target = row.locator(NAME_TEXT).first
    if await target.count() == 0:
        target = row
    with contextlib.suppress(Exception):
        await target.scroll_into_view_if_needed(timeout=2000)
    with contextlib.suppress(Exception):
        await target.dispatch_event("dblclick")
    if await _grid_changed(page, before_url, before_first):
        await _settle_grid(page)
        return True
    # Fallback: select the row and press Enter.
    with contextlib.suppress(Exception):
        cb = row.locator(SELECTION_CHECKBOX).first
        if await cb.count():
            await cb.dispatch_event("click")
            await page.keyboard.press("Enter")
    if await _grid_changed(page, before_url, before_first):
        await _settle_grid(page)
        return True
    return False


async def _settle_grid(page) -> None:
    """Wait for the file grid to repaint after moving to another folder.

    NEVER call _reach_file_list() here. Its job is to get back to the TOP of
    the library, and it does that by clicking 'My files' — so using it after a
    descent lands us on the root again while the caller still believes it is
    inside the subfolder. Every level then lists the root's rows, and the
    walker recurses /Attachments/Attachments/... re-downloading the same files
    until the depth cap stops it hours later.
    """
    with contextlib.suppress(Exception):
        await _wait_for_list(page, timeout_ms=20_000)


def _view_key(url: str) -> str:
    """Stable identity for a library view, so we can tell folders apart.

    OneDrive addresses a folder with `?id=<server-relative path>`; fall back to
    the path when that is absent. Query noise (wdOrigin, correlation ids) is
    dropped so the same folder always yields the same key.
    """
    parts = urlsplit(url)
    qs = {k.lower(): v for k, v in parse_qsl(parts.query)}
    ident = qs.get("id") or parts.path
    return "view:" + ident.rstrip("/").lower()


async def _return_to(page, url: str, atype: str) -> None:
    try:
        await page.goto(url, wait_until="domcontentloaded", timeout=45_000)
    except Exception:
        with contextlib.suppress(Exception):
            await page.go_back()
    await _settle_grid(page)
    await page.wait_for_timeout(500)


_descent_dumped = False


async def _dump_descent_once(page, name: str) -> None:
    global _descent_dumped
    if _descent_dumped:
        return
    _descent_dumped = True
    with contextlib.suppress(Exception):
        html = await page.content()
        out = paths().logs / "onedrive-descent-dom.html"
        out.parent.mkdir(parents=True, exist_ok=True)
        out.write_text(html, encoding="utf-8", errors="replace")
        ui.info(SOURCE, f"couldn't open folder {name!r}; saved DOM to pin descent: {out}")


async def _download_row(page, row_key: str, account_id: str) -> dict | None:
    """Download exactly one file: clear selection, select this row, Download.

    Selection must be cleared first — ticking checkboxes accumulates, and a
    multi-item selection makes OneDrive serve a ZIP of everything selected (which
    is what caused the near-identical ~1 MB "downloads" earlier). We re-locate the
    row by its stable data-automationid so a reordered grid can't desync us.
    """
    row = page.locator(
        f"div[role='row'][data-automationid='{row_key}'], "
        f"div[role='row'][data-selection-index='{row_key}']"
    ).first
    if await row.count() == 0:
        log.debug("row %s vanished before download", row_key)
        return None

    # Consecutive downloads can race — a prior file's menu/overlay is still
    # settling when the next click fires — which shows up as an occasional "no
    # download produced" or a 0-byte file. Retry, clearing menus/overlays between
    # tries, and NEVER accept an empty or zip download (store no bad blob).
    for attempt in range(4):
        # Measured on a real tenant: the download control works on a freshly
        # loaded view and then stops working on that same view once one file
        # has come down — every later file on the page fails all its retries,
        # and the first file after the next navigation succeeds again. So if
        # the in-page retries are exhausted, reload to get a clean view back
        # rather than losing the file.
        if attempt == 3:
            ui.info(SOURCE, "  ↻ reloading the view and retrying the download")
            if not await _reload_view(page):
                break
            if await row.count() == 0:
                break
        await _dismiss_blocking_layers(page)
        dl = await _attempt_download(page, row)
        # Leave the grid clean so the next file (or retry) starts from a known state.
        with contextlib.suppress(Exception):
            await page.keyboard.press("Escape")

        if dl is None:
            await page.wait_for_timeout(500)
            continue

        suggested = dl.suggested_filename
        # A .zip we didn't ask for means a multi-select slipped through.
        if suggested.lower().endswith(".zip"):
            log.debug("got a zip for %s — selection leaked, retrying", row_key)
            await page.wait_for_timeout(500)
            continue

        target = paths().downloads(account_id) / suggested
        await dl.save_as(str(target))
        raw = Path(target).read_bytes()
        if not raw:  # 0-byte / partial download — drop it and retry
            log.debug("0-byte download for %s (attempt %d) — retrying", row_key, attempt + 1)
            with contextlib.suppress(Exception):
                Path(target).unlink()
            await page.wait_for_timeout(700)
            continue

        return {
            "filename": suggested,
            "byte_size": len(raw),
            "data_b64": base64.b64encode(raw).decode("ascii"),
        }

    return None


async def _reload_view(page) -> bool:
    """Reload the current folder view and wait for its grid to come back.

    Stays on the same URL, so the reloaded page is the same folder.
    """
    try:
        await page.reload(wait_until="domcontentloaded", timeout=45_000)
    except Exception as e:
        log.debug("view reload failed: %s", e)
        return False
    await _settle_grid(page)
    return True


async def _attempt_download(page, row):
    """One download attempt across three overlay-proof paths (dispatch clicks):
    the per-row ⋯ menu, checkbox selection + command bar, and the right-click
    context menu. Returns a Playwright Download or None."""
    dl = None

    # Path 1 (preferred): the per-row "More Actions" (⋯) menu → Download. The ⋯
    # button is already rendered (heroCommands has the 'show' class), so no hover
    # is needed. The click is dispatched to the element instead of a coordinate
    # click: OneDrive overlays the grid with a fixed ms-Layer portal that
    # intercepts pointer events, so a real click lands on the overlay and does
    # nothing — dispatch bypasses hit-testing and reaches the button.
    try:
        more = row.locator(MORE_ACTIONS).first
        if await more.count():
            await more.scroll_into_view_if_needed(timeout=3000)
            await more.dispatch_event("click")
            await page.wait_for_timeout(600)
            dl = await _click_download_button(page)
            if dl is None:
                await page.keyboard.press("Escape")  # close menu before fallback
    except Exception as e:
        log.debug("more-actions download failed: %s", e)

    # Path 2: select via checkbox (dispatch, overlay-proof), command-bar Download.
    if dl is None:
        try:
            await _dismiss_blocking_layers(page)
            cb = row.locator(SELECTION_CHECKBOX).first
            if await cb.count():
                await cb.dispatch_event("click")
            else:
                await row.dispatch_event("click")
            await page.wait_for_timeout(700)
            dl = await _click_download_button(page)
        except Exception as e:
            log.debug("toolbar download failed: %s", e)

    # Path 3: right-click context menu (contextmenu event, overlay-proof).
    if dl is None:
        try:
            await _dismiss_blocking_layers(page)
            await row.dispatch_event("contextmenu")
            await page.wait_for_timeout(800)
            dl = await _click_download_button(page)
        except Exception as e:
            log.debug("context-menu download failed: %s", e)

    return dl


async def _click_download_button(page):
    """Poll for a Download command; dispatch-click it inside an expect_download.
    Returns a Playwright Download or None.

    The click is dispatched to the element (not a coordinate click) so OneDrive's
    fixed overlay layer can't intercept it — the same layer that made every
    earlier download produce nothing."""
    import time as _t
    deadline = _t.monotonic() + 8
    while _t.monotonic() < deadline:
        for sel in COMMAND_DOWNLOAD:
            try:
                btn = page.locator(sel).first
                if await btn.count() == 0:
                    continue
                async with page.expect_download(timeout=45_000) as dl_info:
                    await btn.dispatch_event("click")
                return await dl_info.value
            except Exception as e:
                log.debug("download via %s failed: %s", sel, e)
                continue
        await page.wait_for_timeout(600)
    return None


async def _dismiss_blocking_layers(page) -> None:
    """Clear transient Fluent popovers/teaching coachmarks that render in a fixed
    ms-Layer portal and intercept pointer events over the file grid. Escape
    closes most; we also click obvious dismiss buttons across locales."""
    with contextlib.suppress(Exception):
        await page.keyboard.press("Escape")
        await page.wait_for_timeout(150)
    for sel in (
        "button:has-text('Got it')", "button:has-text('Compris')",
        "button:has-text('Ignorer')",
        "button:has-text('Fermer')", "button:has-text('Close')",
        "button:has-text('Dismiss')", "button:has-text('Pas maintenant')",
        "button[aria-label='Close']", "button[aria-label='Fermer']",
        ".ms-TeachingBubble button", "[class*='TeachingBubble'] button[aria-label*='lose' i]",
    ):
        try:
            b = page.locator(sel).first
            if await b.count() and await b.is_visible():
                await b.dispatch_event("click")
                await page.wait_for_timeout(150)
        except Exception:
            continue


def _join(a: str, b: str) -> str:
    if a.endswith("/"):
        return a + b
    return a + "/" + b


async def _dump_dom(page, account_id: str) -> None:
    try:
        html = await page.content()
    except Exception:
        return
    out = paths().logs / f"{account_id}-onedrive-dom.html"
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(html, encoding="utf-8", errors="replace")
    ui.info(SOURCE, f"DOM saved: {out}")


async def _dump_download_probe(page, row_key: str, account_id: str) -> None:
    """Capture a single file row AND its opened ⋯ menu, so the download control
    for this OneDrive UI/locale can be pinned from real markup. Small + focused
    (unlike the whole-page _dump_dom), so it is easy to share."""
    parts: list[str] = []
    row = page.locator(
        f"div[role='row'][data-automationid='{row_key}'], "
        f"div[role='row'][data-selection-index='{row_key}']"
    ).first
    try:
        parts.append("<!-- ===== FILE ROW ===== -->\n" + await row.evaluate("e => e.outerHTML"))
    except Exception as e:
        parts.append(f"<!-- row capture failed: {e} -->")

    # Dump any fixed overlay layer that intercepts clicks over the grid — the
    # root cause of failed downloads — so it can be identified if needed.
    try:
        for i, lyr in enumerate((await page.locator(
            "[data-portal-element='true'], .ms-Layer--fixed"
        ).all())[:3]):
            html = await lyr.evaluate("e => e.outerHTML")
            parts.append(f"<!-- ===== OVERLAY LAYER {i} ===== -->\n" + html[:4000])
    except Exception as e:
        parts.append(f"<!-- overlay capture failed: {e} -->")

    # Open the per-row "more actions" menu via dispatch (overlay-proof) and record
    # which selector opened something.
    opened_with = None
    try:
        for sel in (
            "button[data-automationid='moreActionsHeroField']",
            "button[data-automationid='moreCommandsButton']",
            "button[aria-label*='More' i]",
            "button[aria-label*='actions' i]",
            "button[aria-label*='Plus' i]",
            "button:has(i[data-icon-name='More'])",
            "button:has(i[data-icon-name='MoreVertical'])",
        ):
            b = row.locator(sel).first
            if await b.count():
                try:
                    with contextlib.suppress(Exception):
                        await b.scroll_into_view_if_needed(timeout=2000)
                    await b.dispatch_event("click")
                    await page.wait_for_timeout(700)
                    if await page.locator("[role='menu'], .ms-ContextualMenu-list").count():
                        opened_with = sel
                        break
                except Exception:
                    continue
    except Exception as e:
        parts.append(f"<!-- menu open failed: {e} -->")
    parts.append(f"<!-- more-actions selector that opened a menu: {opened_with!r} -->")

    try:
        callouts = await page.locator(
            "[role='menu'], .ms-ContextualMenu, [class*='Callout'], [class*=' contextualMenu']"
        ).all()
        for i, c in enumerate(callouts[:3]):
            parts.append(f"<!-- ===== MENU/CALLOUT {i} ===== -->\n" + await c.evaluate("e => e.outerHTML"))
    except Exception as e:
        parts.append(f"<!-- menu capture failed: {e} -->")

    with contextlib.suppress(Exception):
        await page.keyboard.press("Escape")

    out = paths().logs / f"{account_id}-onedrive-download-probe.html"
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text("\n\n".join(parts), encoding="utf-8", errors="replace")
    ui.info(SOURCE, f"download-control probe saved: {out}")
