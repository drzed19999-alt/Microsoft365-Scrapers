"""Local ingest HTTP server. 127.0.0.1 only, no auth.

Collectors POST items/attachments; the viewer GETs accounts/items.
"""
from __future__ import annotations

import asyncio
import base64
import json
import logging
import mimetypes
from datetime import datetime, timezone
from pathlib import Path

from aiohttp import web

from m365_lake.config import INGEST_HOST, INGEST_PORT, paths, save_profile
from m365_lake import signin
from m365_lake.dates import to_iso
from m365_lake.storage import blobs, db

log = logging.getLogger("m365_lake.ingest")


def _now_iso() -> str:
    return datetime.now(timezone.utc).isoformat(timespec="seconds").replace("+00:00", "Z")


def _loopback_only(request: web.Request) -> web.Response | None:
    host = request.transport.get_extra_info("peername")
    if not host:
        return web.json_response({"error": "no peer"}, status=403)
    ip = host[0]
    if ip not in ("127.0.0.1", "::1"):
        return web.json_response({"error": "loopback only"}, status=403)
    return None


async def ingest_item(request: web.Request) -> web.Response:
    if r := _loopback_only(request):
        return r
    body = await request.json()
    conn = request.app["db"]
    now = _now_iso()
    account_id = body["account_id"]
    display_name = body.get("display_name", account_id)
    source = body["source"]
    item_id = body["item_id"]

    db.upsert_account(conn, account_id, display_name, now)

    atts = body.get("attachments") or []
    # Normalize whatever date string the UI showed into sortable ISO-8601 so the
    # warehouse's "newest first" ordering is meaningful. Keep the original string
    # in raw_meta when we had to change (or couldn't parse) it.
    raw_received = body.get("received_at")
    received_at = to_iso(raw_received)
    raw_meta = dict(body.get("raw_meta") or {})
    if raw_received and received_at != raw_received:
        raw_meta.setdefault("received_at_raw", raw_received)
    db.upsert_item(
        conn,
        {
            "account_id": account_id,
            "source": source,
            "item_id": item_id,
            "folder_id": body.get("folder_id"),
            "item_type": body.get("item_type", source),
            "subject": body.get("subject"),
            "sender_name": body.get("sender_name"),
            "sender_address": body.get("sender_address"),
            "recipients_json": json.dumps(body.get("recipients") or []),
            "received_at": received_at,
            "body_text": body.get("body_text"),
            "body_html_sha256": body.get("body_html_sha256"),
            "has_attachments": 1 if atts else 0,
            "raw_meta_json": json.dumps(raw_meta),
            "scraped_at": now,
        },
    )

    blob_root = request.app["blobs"]
    for idx, att in enumerate(atts):
        blob_sha = att.get("blob_sha256")
        data_b64 = att.get("data_b64")
        byte_size = att.get("byte_size")
        if data_b64 and not blob_sha:
            raw = base64.b64decode(data_b64)
            blob_sha = blobs.write_blob_bytes(blob_root, raw)
            byte_size = len(raw)
        db.upsert_attachment(
            conn,
            {
                "account_id": account_id,
                "source": source,
                "item_id": item_id,
                "idx": idx,
                "filename": att.get("filename") or f"attachment-{idx}",
                "content_type": att.get("content_type"),
                "byte_size": byte_size,
                "blob_sha256": blob_sha,
                "source_url": att.get("source_url"),
            },
        )

    return web.json_response({"ok": True, "item_id": item_id})


async def ingest_folder(request: web.Request) -> web.Response:
    if r := _loopback_only(request):
        return r
    body = await request.json()
    conn = request.app["db"]
    now = _now_iso()
    db.upsert_account(conn, body["account_id"], body.get("display_name", body["account_id"]), now)
    db.upsert_folder(
        conn,
        body["account_id"],
        body["source"],
        body["folder_id"],
        body["name"],
        body.get("full_path") or body["name"],
        body.get("status") or "active",
        body.get("item_count"),
    )
    return web.json_response({"ok": True})


async def ingest_seen(request: web.Request) -> web.Response:
    if r := _loopback_only(request):
        return r
    body = await request.json()
    conn = request.app["db"]
    account_id = body["account_id"]
    source = body["source"]
    ids = db.get_seen_ids(conn, account_id, source)
    return web.json_response({"ids": sorted(ids)})


async def list_accounts(request: web.Request) -> web.Response:
    if r := _loopback_only(request):
        return r
    conn = request.app["db"]
    accounts = db.list_accounts(conn)
    for a in accounts:
        a["sources"] = db.source_counts(conn, a["account_id"])
    return web.json_response({"accounts": accounts})


async def list_folders(request: web.Request) -> web.Response:
    if r := _loopback_only(request):
        return r
    conn = request.app["db"]
    account_id = request.query["account_id"]
    source = request.query["source"]
    return web.json_response({"folders": db.list_folders(conn, account_id, source)})


async def list_items(request: web.Request) -> web.Response:
    if r := _loopback_only(request):
        return r
    conn = request.app["db"]
    account_id = request.query["account_id"]
    source = request.query["source"]
    folder_id = request.query.get("folder_id") or None
    q = request.query.get("q") or None
    limit = min(int(request.query.get("limit", 200)), 1000)
    offset = int(request.query.get("offset", 0))
    return web.json_response({
        "items": db.list_items(
            conn, account_id, source,
            folder_id=folder_id, q=q, limit=limit, offset=offset,
        ),
    })


async def get_item(request: web.Request) -> web.Response:
    if r := _loopback_only(request):
        return r
    conn = request.app["db"]
    account_id = request.query["account_id"]
    source = request.query["source"]
    item_id = request.query["item_id"]
    item = db.get_item(conn, account_id, source, item_id)
    if not item:
        return web.json_response({"error": "not found"}, status=404)
    return web.json_response({"item": item})


async def known_items(request: web.Request) -> web.Response:
    """GET /known?account_id=&source=&ids=a,b,c -> the subset stored in the lake."""
    if r := _loopback_only(request):
        return r
    q = request.query
    ids = [i.strip() for i in q.get("ids", "").split(",") if i.strip()]
    found = db.known_ids(request.app["db"], q["account_id"], q["source"], ids)
    return web.json_response({"known": found})


async def get_blob(request: web.Request) -> web.Response | web.StreamResponse:
    if r := _loopback_only(request):
        return r
    sha = request.match_info["sha"]
    if len(sha) != 64 or not all(c in "0123456789abcdef" for c in sha.lower()):
        return web.json_response({"error": "bad sha"}, status=400)
    path = blobs.blob_path(request.app["blobs"], sha.lower())
    if not path.is_file():
        return web.json_response({"error": "not found"}, status=404)
    filename = request.query.get("filename")
    content_type = request.query.get("content_type")
    if not content_type and filename:
        content_type = mimetypes.guess_type(filename)[0]
    content_type = content_type or "application/octet-stream"
    resp = web.FileResponse(path, chunk_size=256 * 1024)
    resp.headers["Content-Type"] = content_type
    if filename:
        resp.headers["Content-Disposition"] = f'attachment; filename="{filename}"'
    return resp


async def compact(request: web.Request) -> web.Response:
    if r := _loopback_only(request):
        return r
    db.compact(request.app["db"])
    return web.json_response({"ok": True})


async def reset(request: web.Request) -> web.Response:
    if r := _loopback_only(request):
        return r
    body = await request.json()
    account_id = body["account_id"]
    db.reset_account(request.app["db"], account_id)
    return web.json_response({"ok": True, "account_id": account_id})


# --- session bridge -------------------------------------------------------
# The Edge extension posts the browser's live Microsoft cookies here; we write
# them as a Playwright storage_state so the scrapers reuse the user's existing
# sign-in instead of needing their own. Edge's popup runs on a chrome-extension://
# origin, so these routes need CORS (the server is loopback-only regardless).

_CORS = {
    "Access-Control-Allow-Origin": "*",
    "Access-Control-Allow-Methods": "POST, OPTIONS",
    "Access-Control-Allow-Headers": "Content-Type",
    "Access-Control-Max-Age": "600",
}

# Chrome/Edge sameSite values -> the three Playwright accepts.
_SAMESITE = {
    "no_restriction": "None",
    "lax": "Lax",
    "strict": "Strict",
    "unspecified": "Lax",
}


def _to_playwright_cookies(raw: list) -> list[dict]:
    """Convert chrome.cookies.getAll() records into Playwright storage_state form."""
    out: list[dict] = []
    for c in raw:
        if not isinstance(c, dict):
            continue
        name, domain = c.get("name"), c.get("domain")
        if not name or not domain:
            continue
        secure = bool(c.get("secure"))
        same = _SAMESITE.get(str(c.get("sameSite", "")).lower(), "Lax")
        # Playwright (like the browser) rejects SameSite=None without Secure.
        if same == "None" and not secure:
            same = "Lax"
        exp = c.get("expirationDate")
        try:
            expires = float(exp) if exp else -1.0  # -1 = session cookie
        except (TypeError, ValueError):
            expires = -1.0
        out.append({
            "name": name,
            "value": c.get("value", ""),
            "domain": domain,
            "path": c.get("path") or "/",
            "expires": expires,
            "httpOnly": bool(c.get("httpOnly")),
            "secure": secure,
            "sameSite": same,
        })
    return out


async def session_import_options(request: web.Request) -> web.Response:
    return web.Response(status=204, headers=_CORS)


async def session_import(request: web.Request) -> web.Response:
    if r := _loopback_only(request):
        return r
    try:
        body = await request.json()
    except Exception:
        return web.json_response({"error": "invalid JSON"}, status=400, headers=_CORS)

    account_id = str(body.get("account_id") or "").strip()
    raw = body.get("cookies")
    if not account_id or not isinstance(raw, list):
        return web.json_response(
            {"error": "account_id and cookies[] are required"}, status=400, headers=_CORS
        )

    cookies = _to_playwright_cookies(raw)
    if not cookies:
        return web.json_response(
            {"error": "no usable cookies - sign in to Microsoft 365 in this browser first"},
            status=400, headers=_CORS,
        )

    state = paths().storage_state(account_id)
    state.parent.mkdir(parents=True, exist_ok=True)
    tmp = state.with_suffix(".tmp")
    tmp.write_text(json.dumps({"cookies": cookies, "origins": []}, indent=2), encoding="utf-8")
    tmp.replace(state)  # atomic: never leave a half-written session behind

    atype = body.get("account_type")
    if atype in ("work", "personal"):
        save_profile(account_id, account_type=atype)
    signin.mark_fresh(account_id)   # a new session: what earlier runs found no longer holds

    hosts = sorted({str(c["domain"]).lstrip(".") for c in cookies})
    log.info("session bridge: imported %d cookies for %s", len(cookies), account_id)
    return web.json_response(
        {"ok": True, "account_id": account_id, "cookies": len(cookies), "hosts": hosts},
        headers=_CORS,
    )


async def get_version(request: web.Request) -> web.Response:
    """The build the server has on disk, so a page can tell it is out of date."""
    viewer_root = request.app["viewer_root"]
    v = 0
    if viewer_root:
        f = viewer_root / "app.js"
        if f.is_file():
            v = int(f.stat().st_mtime)
    return web.json_response({"v": v}, headers={"Cache-Control": "no-store"})


async def serve_viewer(request: web.Request) -> web.Response | web.FileResponse:
    viewer_root = request.app["viewer_root"]
    if not viewer_root or not viewer_root.is_dir():
        return web.Response(text="viewer not bundled; see /viewer-missing", status=404)
    path = request.match_info.get("path") or "index.html"
    candidate = (viewer_root / path).resolve()
    try:
        candidate.relative_to(viewer_root.resolve())
    except ValueError:
        return web.Response(status=400, text="bad path")
    if candidate.is_dir():
        candidate = candidate / "index.html"
    if not candidate.is_file():
        candidate = viewer_root / "index.html"
    # The viewer is updated in place by update.ps1, so a cached app.js silently
    # runs yesterday's code against today's data - which looks like a bug in the
    # app rather than a stale file, and costs a round of "did you hard refresh?".
    # It is a loopback server reading from disk per request; revalidating always
    # costs nothing worth having.
    no_cache = {
        "Cache-Control": "no-cache, no-store, must-revalidate",
        "Pragma": "no-cache",
        "Expires": "0",
    }
    # Stamp the asset links in index.html with their file's mtime. no-store on
    # its own still lets a browser reuse an app.js it fetched earlier under the
    # old headers; a URL it has never seen cannot come from any cache.
    if candidate.name == "index.html":
        try:
            html = candidate.read_text(encoding="utf-8")
            for asset in ("app.js", "app.css"):
                f = viewer_root / asset
                if f.is_file():
                    html = html.replace(f"/{asset}", f"/{asset}?v={int(f.stat().st_mtime)}")
            return web.Response(text=html, content_type="text/html", headers=no_cache)
        except Exception:
            pass  # fall through to serving the file as-is
    return web.FileResponse(candidate, headers=no_cache)


def build_app(db_path: Path | None = None, blob_root: Path | None = None, viewer_root: Path | None = None) -> web.Application:
    p = paths()
    db_path = db_path or p.db
    blob_root = blob_root or p.blobs
    conn = db.connect(db_path)
    db.init_schema(conn)

    app = web.Application(client_max_size=256 * 1024 * 1024)
    app["db"] = conn
    app["blobs"] = blob_root
    app["viewer_root"] = viewer_root or _default_viewer_root()

    app.router.add_post("/ingest/item", ingest_item)
    app.router.add_post("/ingest/folder", ingest_folder)
    app.router.add_post("/ingest/seen-ids", ingest_seen)
    app.router.add_get("/version", get_version)
    app.router.add_get("/accounts", list_accounts)
    app.router.add_get("/folders", list_folders)
    app.router.add_get("/items", list_items)
    app.router.add_get("/item", get_item)
    app.router.add_get("/known", known_items)
    app.router.add_get("/blob/{sha}", get_blob)
    app.router.add_post("/compact", compact)
    app.router.add_post("/reset", reset)
    app.router.add_post("/session/import", session_import)
    app.router.add_options("/session/import", session_import_options)

    app.router.add_get("/", serve_viewer)
    app.router.add_get(r"/{path:.*}", serve_viewer)

    return app


def _default_viewer_root() -> Path | None:
    candidates = [
        Path(__file__).resolve().parents[2] / "viewer",
        Path(__file__).resolve().parents[3] / "viewer",
    ]
    for c in candidates:
        if c.is_dir() and (c / "index.html").is_file():
            return c
    return None


async def _run() -> None:
    app = build_app()
    runner = web.AppRunner(app)
    await runner.setup()
    site = web.TCPSite(runner, INGEST_HOST, INGEST_PORT)
    await site.start()
    log.info("ingest server on http://%s:%s", INGEST_HOST, INGEST_PORT)
    while True:
        await asyncio.sleep(3600)


def serve_forever() -> None:
    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(name)s %(message)s")
    try:
        asyncio.run(_run())
    except KeyboardInterrupt:
        log.info("stopping ingest server")
