r"""Diagnostic: what Salesforce cookies does the bridge actually hold?

Reports the storage_state's Salesforce cookies by host - names, expiry and
whether the file was written recently enough to be the bridge send you just
did. Cookie VALUES are never read or printed: they are live credentials.

  & "$env:USERPROFILE\Microsoft365-Scrapers\.venv\Scripts\python.exe" \
      "$env:USERPROFILE\Microsoft365-Scrapers\sf_diag_session.py"
"""
from __future__ import annotations

import json
import sys
import time
from datetime import datetime

from m365_lake.config import paths

ACCOUNT = "biodesix"
SF_HINTS = ("salesforce", "force.com", "sfdc")


def _age(ts: float) -> str:
    secs = max(0, time.time() - ts)
    if secs < 90:
        return f"{int(secs)}s ago"
    if secs < 5400:
        return f"{int(secs // 60)}m ago"
    if secs < 172800:
        return f"{secs / 3600:.1f}h ago"
    return f"{int(secs // 86400)}d ago"


def main() -> int:
    ss = paths().storage_state(ACCOUNT)
    if not ss.is_file():
        print(f"no storage_state at {ss}")
        return 2

    mtime = ss.stat().st_mtime
    print(f"storage_state: {ss}")
    print(f"last written:  {datetime.fromtimestamp(mtime):%Y-%m-%d %H:%M:%S}  ({_age(mtime)})")
    print("  ^ if that is not within a few minutes, the extension did not write;")
    print("    the Send did not reach the server on 127.0.0.1:8765.\n")

    data = json.loads(ss.read_text(encoding="utf-8"))
    cookies = data.get("cookies", [])
    sf = [c for c in cookies if any(h in (c.get("domain") or "").lower() for h in SF_HINTS)]
    print(f"cookies: {len(cookies)} total, {len(sf)} Salesforce\n")

    by_host: dict[str, list[dict]] = {}
    for c in sf:
        by_host.setdefault((c.get("domain") or "?").lstrip("."), []).append(c)

    now = time.time()
    for host in sorted(by_host):
        items = by_host[host]
        names = []
        for c in sorted(items, key=lambda x: x.get("name") or ""):
            exp = c.get("expires", -1)
            if exp is None or exp <= 0:
                when = "session"
            elif exp < now:
                when = f"EXPIRED {_age(exp)}"
            else:
                when = f"valid {(exp - now) / 3600:.1f}h"
            names.append(f"{c.get('name')}[{when}]")
        print(f"  {host}")
        print(f"      {', '.join(names)}")

    # The one that matters: Lightning needs a sid on the lightning host.
    def has_sid(pred) -> list[str]:
        return [h for h in by_host if pred(h) and any(c.get("name") == "sid" for c in by_host[h])]

    light = has_sid(lambda h: "lightning.force.com" in h)
    myorg = has_sid(lambda h: "my.salesforce.com" in h)
    print("\n=== verdict ===")
    print(f"  sid on lightning host: {light or 'MISSING'}")
    print(f"  sid on my.salesforce:  {myorg or 'MISSING'}")
    if not light:
        print("\n  Lightning pages need a sid on *.lightning.force.com.")
        print("  In the bridged Edge, open Salesforce from the app launcher and let")
        print("  the Lightning UI finish painting (URL shows lightning.force.com),")
        print("  THEN click the extension and Send.")
    elif not myorg:
        print("\n  Visit https://biodesix.my.salesforce.com/ once, then re-send.")
    else:
        print("\n  Both sids present. If the org still bounces, Salesforce timed the")
        print("  session out server-side (org session timeout) - sign in again in")
        print("  Edge, then re-send.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
