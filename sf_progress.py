r"""How far has the --deep pass got, and what did it actually store?

Reads the lake read-only: progress per object, then one scraped record in full
so the stored detail can be eyed against Salesforce itself.

  ...\python.exe sf_progress.py              # progress + newest deep record
  ...\python.exe sf_progress.py "Example"    # progress + that record
"""
from __future__ import annotations

import json
import sqlite3
import sys

from m365_lake.config import paths

ACCOUNT = "biodesix"


def main() -> int:
    db = paths().db
    if not db.is_file():
        print(f"no lake at {db}")
        return 2
    con = sqlite3.connect(f"file:{db}?mode=ro", uri=True)
    con.row_factory = sqlite3.Row
    try:
        rows = con.execute(
            "SELECT item_id, subject, folder_id, body_text, raw_meta_json, scraped_at "
            "FROM items WHERE account_id=? AND source='salesforce'",
            (ACCOUNT,),
        ).fetchall()
        atts = {r[0]: (r[1], r[2]) for r in con.execute(
            "SELECT item_id, COUNT(*), COALESCE(SUM(byte_size), 0) FROM attachments "
            "WHERE account_id=? AND source='salesforce' GROUP BY item_id",
            (ACCOUNT,),
        ).fetchall()}
    finally:
        con.close()

    per: dict[str, list[int]] = {}
    deep_rows = []
    for r in rows:
        try:
            meta = json.loads(r["raw_meta_json"] or "{}")
        except Exception:
            meta = {}
        obj = meta.get("object") or r["folder_id"] or "?"
        slot = per.setdefault(obj, [0, 0, 0, 0])
        slot[0] += 1
        if meta.get("deep"):
            slot[1] += 1
            deep_rows.append((r, meta))
            n = len(meta.get("fields") or {})
            if n:
                slot[2] += 1
                slot[3] += n

    total = len(rows)
    done = sum(v[1] for v in per.values())
    # "detail" only says the page was opened. Whether its fields were READ is
    # what matters: a page laid out differently opens fine and yields nothing.
    print(f"=== record detail progress: {done}/{total} "
          f"({100 * done / total if total else 0:.1f}%) ===")
    print(f"  {'object':<22} {'opened':>11}   {'with fields':>11}  avg")
    for obj in sorted(per):
        have, deep, with_fields, nfields = per[obj]
        avg = nfields / with_fields if with_fields else 0
        flag = "   <- opened, but NO fields read" if deep and not with_fields else ""
        print(f"  {obj:<22} {deep:>5}/{have:<5}   {with_fields:>5}/{deep:<5}  {avg:>3.0f}{flag}")
    nfiles = sum(c for c, _ in atts.values())
    nbytes = sum(b for _, b in atts.values())
    print(f"\n  files stored: {nfiles} across {len(atts)} record(s), "
          f"{nbytes / 1048576:.1f} MB")

    if not deep_rows:
        print("\nno record has detail yet - run with --deep")
        return 0

    want = sys.argv[1].lower() if len(sys.argv) > 1 else None
    pick = None
    if want:
        pick = next((x for x in deep_rows if want in (x[0]["subject"] or "").lower()), None)
        if pick is None:
            print(f"\nno scraped record matching {sys.argv[1]!r}")
    if pick is None:
        pick = max(deep_rows, key=lambda x: x[0]["scraped_at"] or "")

    row, meta = pick
    print(f"\n=== {row['subject']}  [{meta.get('object')}] ===")
    print(f"  {meta.get('record_url')}")
    print(f"  scraped {meta.get('deep_at')}")
    fields = meta.get("fields") or {}
    related = meta.get("related") or []
    files = meta.get("files") or []
    print(f"  {len(fields)} field(s), {len(related)} related list(s), {len(files)} file(s)")
    got = atts.get(row["item_id"])
    if got:
        print(f"  downloaded: {got[0]} file(s), {got[1] / 1024:.0f} KB")

    print("\n--- stored body ---")
    body = row["body_text"] or ""
    print(body[:2600] + ("\n… (truncated)" if len(body) > 2600 else ""))
    if related:
        print("\n--- related lists ---")
        for rel in related:
            mark = "+" if rel.get("truncated") else ""
            print(f"  {rel['name']} ({rel.get('count')}{mark}) "
                  f"{len(rel.get('rows') or [])} row(s) stored")
    return 0


if __name__ == "__main__":
    sys.exit(main())
