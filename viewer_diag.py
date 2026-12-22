"""Ask the running viewer server what it is actually serving.

A blank reading pane can mean the browser is running an old app.js, or that a
record's stored shape is not what the renderer expects. This tells the two
apart without opening devtools: it checks the served assets for the markers a
current build has, then walks one real record's JSON and reports its shape.

    python viewer_diag.py            # first record of the first source
    python viewer_diag.py salesforce # first record of that source
"""

from __future__ import annotations

import json
import sys
import urllib.error
import urllib.request

BASE = "http://127.0.0.1:8765"

# urllib honours the Windows system proxy even for 127.0.0.1, so on a box with
# a proxy configured every request here came back 407 and the whole report was
# a lie about the server. Same trap that needs --no-proxy-server for Chromium.
_OPENER = urllib.request.build_opener(urllib.request.ProxyHandler({}))

# Markers a current build has. If the served app.js is missing any of these the
# browser can only be running something older than the fixes.
MARKERS = {
    "renderSfTable": "Salesforce list table",
    "renderSfRecord": "Salesforce record page",
    "Could not render this record": "render-error message",
    "is not in the lake": "missing-item message",
    "showFatal": "uncaught-error banner",
}


def get(path: str) -> tuple[int, bytes]:
    try:
        with _OPENER.open(BASE + path, timeout=15) as r:
            return r.status, r.read()
    except urllib.error.HTTPError as e:
        return e.code, e.read()
    except OSError as e:
        print(f"  cannot reach {BASE} - is the server running?  ({e})")
        sys.exit(1)


def getj(path: str) -> tuple[int, object]:
    code, body = get(path)
    try:
        return code, json.loads(body)
    except Exception:
        return code, None


def shape(v: object) -> str:
    if isinstance(v, dict):
        return f"dict({len(v)})"
    if isinstance(v, list):
        inner = {shape(x) for x in v[:4]}
        return f"list({len(v)}) of {', '.join(sorted(inner)) or '-'}"
    if isinstance(v, str):
        return f"str({len(v)})"
    return type(v).__name__


def main() -> int:
    want = sys.argv[1] if len(sys.argv) > 1 else None

    print("== served assets ==")
    code, html = get("/")
    print(f"  index.html  HTTP {code}  {len(html)} bytes")
    for line in html.decode("utf-8", "replace").splitlines():
        if "app.js" in line or "app.css" in line:
            print("   ", line.strip())
    code, js = get("/app.js")
    text = js.decode("utf-8", "replace")
    print(f"  app.js      HTTP {code}  {len(js)} bytes")
    missing = [m for m in MARKERS if m not in text]
    for m, what in MARKERS.items():
        print(f"    {'ok  ' if m not in missing else 'MISS'}  {what}")
    if missing:
        print("\n  -> the server is serving an OLD app.js. Run update.ps1.")

    print("\n== data ==")
    code, data = getj("/accounts")
    accounts = (data or {}).get("accounts") or []
    if not accounts:
        print("  no accounts"); return 1
    acct = accounts[0]
    sources = acct.get("sources") or {}
    print(f"  account {acct['account_id']}  sources: {sources}")
    source = want or next((s for s, n in sources.items() if n), None)
    if not source:
        print("  no source with items"); return 1

    code, data = getj(f"/items?account_id={acct['account_id']}&source={source}&limit=1")
    items = (data or {}).get("items") or []
    print(f"  /items HTTP {code}  returned {len(items)}")
    if not items:
        return 1
    row = items[0]
    print(f"    row keys      : {sorted(row)}")
    print(f"    raw_meta      : {shape(row.get('raw_meta'))}"
          f"   <- missing means the list cannot build its columns")
    if isinstance(row.get("raw_meta"), dict):
        print(f"    columns       : {shape(row['raw_meta'].get('columns'))}")

    iid = row["item_id"]
    code, data = getj(
        f"/item?account_id={acct['account_id']}&source={source}&item_id={iid}")
    print(f"\n  /item HTTP {code} for {iid}")
    if code != 200:
        print(f"    body: {data}")
        print("    -> the pane would show this as an error, not a blank page")
        return 1
    item = (data or {}).get("item")
    if item is None:
        print("    item is null  -> pane shows 'not in the lake'")
        return 1
    print(f"    item keys     : {sorted(item)}")
    print(f"    body_text     : {shape(item.get('body_text'))}")
    print(f"    attachments   : {shape(item.get('attachments'))}")
    meta = item.get("raw_meta")
    print(f"    raw_meta      : {shape(meta)}")
    if isinstance(meta, dict):
        for k in ("object", "columns", "fields", "sections", "related", "files"):
            if k in meta:
                print(f"      {k:<12}: {shape(meta[k])}")
        # the two shapes the record renderer walks, and what it needs of them
        secs = meta.get("sections")
        if isinstance(secs, list):
            for s in secs[:3]:
                if not isinstance(s, dict):
                    print(f"      BAD section (not a dict): {shape(s)}")
                    continue
                f = s.get("fields")
                ok = isinstance(f, list) and all(
                    isinstance(x, (list, tuple)) and len(x) == 2 for x in f)
                print(f"      section {str(s.get('title'))[:28]!r:32} fields={shape(f)}"
                      f" {'ok' if ok else '<- NOT [label, value] pairs'}")
        rel = meta.get("related")
        if isinstance(rel, list):
            for r in rel[:3]:
                if not isinstance(r, dict):
                    print(f"      BAD related (not a dict): {shape(r)}")
                    continue
                print(f"      related {str(r.get('name'))[:28]!r:32} rows={shape(r.get('rows'))}")
    print("\n  nothing above marked BAD or MISS means the pane should render.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
