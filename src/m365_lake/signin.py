"""Is a company still signed in? What its last runs found - not just a cookie file.

A saved session file says nothing about whether Microsoft or Salesforce still
accept it: Microsoft can sign an account out at any time (a password change,
the company's sign-in policy), and a run then lands on the sign-in page. Runs
record that here, per company and per service, so the menu can say "signed out"
instead of "logged in", and a window can stop at once instead of walking every
app into the same sign-in page. A fresh sign-in clears it; so does a run that
reads items again.
"""
from __future__ import annotations

import contextlib
import json
from datetime import datetime
from pathlib import Path

from m365_lake.config import paths

SERVICES = ("microsoft", "salesforce")

# Errors a scraper reports when it was sent to sign in, per service.
_SIGNED_OUT = {
    "microsoft": ("cookies_expired",),
    "salesforce": ("salesforce_login_redirect", "salesforce_no_session"),
}


def _file(account_id: str) -> Path:
    return paths().profile(account_id) / "signin.json"


def _read(account_id: str) -> dict:
    try:
        data = json.loads(_file(account_id).read_text(encoding="utf-8"))
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def _write(account_id: str, data: dict) -> None:
    f = _file(account_id)
    with contextlib.suppress(Exception):
        if not data:
            f.unlink(missing_ok=True)
            return
        f.parent.mkdir(parents=True, exist_ok=True)
        tmp = f.with_name(f.name + ".tmp")
        tmp.write_text(json.dumps(data), encoding="utf-8")
        tmp.replace(f)


def service_of(source: str) -> str:
    return "salesforce" if source == "salesforce" else "microsoft"


def mark_signed_out(account_id: str, service: str, where: str) -> None:
    data = _read(account_id)
    # Local time, like the run files: compared with them and shown as HH:MM.
    data[service] = {"at": datetime.now().isoformat(timespec="seconds"), "where": where}
    _write(account_id, data)


def mark_ok(account_id: str, service: str) -> None:
    data = _read(account_id)
    if data.pop(service, None) is not None:
        _write(account_id, data)


def mark_fresh(account_id: str) -> None:
    """A new sign-in arrived (the Edge bridge, or `login`): forget what runs found."""
    _write(account_id, {})


def signed_out(account_id: str) -> dict[str, dict]:
    """service -> {"at": iso time, "where": the app that hit the sign-in page}."""
    return {s: v for s, v in _read(account_id).items() if s in SERVICES and isinstance(v, dict)}


def note_report(account_id: str, source: str, errors: list[str], read_any: bool) -> bool:
    """Record what one app's run says about the sign-in. True when it was signed out."""
    service = service_of(source)
    if any(str(e).startswith(_SIGNED_OUT[service]) for e in errors or []):
        mark_signed_out(account_id, service, source)
        return True
    if read_any:
        mark_ok(account_id, service)
    return False
