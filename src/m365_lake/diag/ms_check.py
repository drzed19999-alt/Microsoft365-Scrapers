r"""Is each Microsoft app being scraped in full? Read-only check of the lake.

For every app but Salesforce: how many items, how many with a real body, how
many files were saved with their bytes and how many only by name, files whose
bytes are missing from disk, and - for Outlook - messages the list marks
"Has attachments" with nothing stored, or one file saved under two names.
Safe to run while a scrape is going: it only reads.

  ...\python.exe ms_check.py            # the company with the most Microsoft items
  ...\python.exe ms_check.py <company>

Also part of `m365-lake check <company>` (menu: c).
"""
from __future__ import annotations

import json
import sqlite3
import sys
from collections import Counter, defaultdict
from pathlib import PurePath

from m365_lake.config import paths

IMAGE_EXT = {".png", ".jpg", ".jpeg", ".gif", ".bmp", ".webp", ".heic", ".tif", ".tiff", ".svg"}
# What each app is built to keep. Where it says text, no files are expected.
KEEPS = {
    "outlook": "message text + attachments (no inline pictures, no HTML)",
    "onedrive": "every file, downloaded",
    "sharepoint": "library files, downloaded",
    "teams-chat": "message text only (no pictures or shared files)",
    "teams-channels": "post text only (no pictures or shared files)",
    "calendar": "event text only (no event attachments)",
    "contacts": "contact details only (no photos)",
    "todo": "task text only (no task files)",
    "lists": "list rows as text",
    "onenote": "page text only (no page pictures)",
    "copilot": "chat text only",
}


def _ext(name: str) -> str:
    return PurePath(name or "").suffix.lower()


def main(account: str | None = None) -> int:
    db = paths().db
    if not db.is_file():
        print(f"no lake at {db}")
        return 2
    con = sqlite3.connect(f"file:{db}?mode=ro", uri=True)
    con.row_factory = sqlite3.Row
    try:
        if not account:
            row = con.execute("SELECT account_id, COUNT(*) n FROM items WHERE source != 'salesforce' "
                              "GROUP BY account_id ORDER BY n DESC LIMIT 1").fetchone()
            if not row:
                print("no Microsoft items in the lake yet")
                return 0
            account = row["account_id"]
        items = con.execute(
            "SELECT source, item_id, folder_id, subject, sender_name, sender_address, "
            "recipients_json, received_at, body_text, raw_meta_json, scraped_at "
            "FROM items WHERE account_id=? AND source != 'salesforce'", (account,)).fetchall()
        atts = con.execute(
            "SELECT source, item_id, idx, filename, content_type, byte_size, blob_sha256 "
            "FROM attachments WHERE account_id=? AND source != 'salesforce'", (account,)).fetchall()
        folders = Counter(r[0] for r in con.execute(
            "SELECT source FROM folders WHERE account_id=? AND source != 'salesforce'", (account,)))
    finally:
        con.close()

    blob_root = paths().blobs
    by_item = defaultdict(list)
    for a in atts:
        by_item[(a["source"], a["item_id"])].append(a)

    stats: dict[str, Counter] = defaultdict(Counter)
    problems: dict[str, list[str]] = defaultdict(list)
    examples: dict[tuple[str, str], list[str]] = defaultdict(list)
    images = Counter()
    last: dict[str, str] = {}
    sample: dict[str, sqlite3.Row] = {}

    def note(src, kind, text):
        stats[src][kind] += 1
        if len(examples[(src, kind)]) < 3:
            examples[(src, kind)].append(text)

    for it in items:
        src = it["source"]
        s = stats[src]
        s["items"] += 1
        last[src] = max(last.get(src, ""), it["scraped_at"] or "")
        try:
            meta = json.loads(it["raw_meta_json"] or "{}")
        except Exception:
            meta = {}
        body = (it["body_text"] or "").strip()
        title = (it["subject"] or it["item_id"] or "")[:60]
        if not body:
            note(src, "empty body", title)
        aria = (meta.get("aria_label") or "").strip()
        if src == "outlook":
            if aria and body == aria:
                note(src, "not opened", title)           # body is just the list row's text
            if not it["sender_address"]:
                s["no sender address"] += 1
            if not json.loads(it["recipients_json"] or "[]"):
                s["no recipients"] += 1
            if not it["received_at"]:
                s["no date"] += 1
        mine = by_item.get((src, it["item_id"]), [])
        if src == "outlook" and "has attachments" in aria.lower() and not mine:
            note(src, "flagged, none stored", title)
        shas = defaultdict(set)
        for a in mine:
            s["files"] += 1
            name = a["filename"] or ""
            if a["blob_sha256"] and (a["byte_size"] or 0) > 0:
                s["files with bytes"] += 1
                s["bytes"] += a["byte_size"] or 0
                if not (blob_root / a["blob_sha256"][:2] / f"{a['blob_sha256']}.bin").is_file():
                    note(src, "bytes missing on disk", f"{name} in {title}")
                shas[a["blob_sha256"]].add(name)
                if _ext(name) in IMAGE_EXT or (a["content_type"] or "").startswith("image/"):
                    images[src] += 1
            elif a["blob_sha256"]:
                note(src, "empty file", f"{name} in {title}")
            else:
                note(src, "name only, no file", f"{name} in {title}")
        for sha, names in shas.items():
            if len(names) > 1:
                note(src, "one file under 2+ names", f"{', '.join(sorted(names))[:80]} in {title}")
        if mine or src not in sample:
            if src not in sample or len(mine) > len(by_item.get((src, sample[src]["item_id"]), [])):
                sample[src] = it

    print(f"=== Microsoft apps in the lake: {account} ===")
    print(f"  {'app':<15}{'items':>7}{'folders':>9}{'with body':>11}{'files':>7}"
          f"{'w/ bytes':>10}{'MB':>8}   last scraped")
    for src in sorted(stats):
        s = stats[src]
        print(f"  {src:<15}{s['items']:>7}{folders.get(src, 0):>9}"
              f"{s['items'] - s['empty body']:>11}{s['files']:>7}{s['files with bytes']:>10}"
              f"{s['bytes'] / 1048576:>8.1f}   {(last.get(src) or '')[:16].replace('T', ' ')}")
    missing_apps = [k for k in KEEPS if k not in stats]
    if missing_apps:
        print(f"  nothing yet from: {', '.join(missing_apps)}")

    print("\n=== problems ===")
    order = ["not opened", "empty body", "flagged, none stored", "name only, no file",
             "empty file", "bytes missing on disk", "one file under 2+ names"]
    any_problem = False
    for src in sorted(stats):
        for kind in order:
            n = stats[src][kind]
            if not n:
                continue
            any_problem = True
            print(f"  {src}: {n} {kind}")
            for ex in examples[(src, kind)]:
                print(f"      e.g. {ex}")
        if src == "outlook":
            s = stats[src]
            gaps = [f"{s[k]} {k}" for k in ("no sender address", "no recipients", "no date") if s[k]]
            if gaps:
                any_problem = True
                print(f"  outlook: of {s['items']} messages - {', '.join(gaps)}")
    if not any_problem:
        print("  none found")

    print("\n=== pictures ===")
    print(f"  image files saved: {sum(images.values())}"
          + (f" ({', '.join(f'{k} {v}' for k, v in images.items())})" if images else ""))
    print("  not captured by design: pictures inside email bodies, Teams messages and OneNote pages")

    print("\n=== what each app keeps ===")
    for src in sorted(set(stats) | set(KEEPS)):
        print(f"  {src:<15}{KEEPS.get(src, '?')}")

    print("\n=== one item per app (the one with the most files) ===")
    for src in sorted(sample):
        it = sample[src]
        mine = by_item.get((src, it["item_id"]), [])
        body = (it["body_text"] or "").strip()
        print(f"\n  [{src}] {(it['subject'] or it['item_id'])[:70]}")
        if it["sender_name"] or it["sender_address"]:
            print(f"    from: {it['sender_name'] or ''} <{it['sender_address'] or '?'}>")
        if it["received_at"]:
            print(f"    date: {it['received_at']}")
        print(f"    body: {len(body)} chars - {body[:140]!r}")
        for a in mine[:6]:
            size = a["byte_size"] or 0
            got = ("NAME ONLY" if not a["blob_sha256"] else
                   f"{size:,} bytes" if size < 1024 else f"{size / 1024:,.0f} KB")
            print(f"    file: {a['filename']}  [{got}]")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1] if len(sys.argv) > 1 else None))
