"""Paths and constants. One root, one layout, per-account partitioning.

Playwright-only: no Graph client, no MSAL, no OAuth scopes. Each company signs
in once through the Playwright browser and the session state is reused on
subsequent scrapes.
"""
from __future__ import annotations

import os
from dataclasses import dataclass
from pathlib import Path

INGEST_HOST = "127.0.0.1"
INGEST_PORT = 8765
INGEST_URL = f"http://{INGEST_HOST}:{INGEST_PORT}"

# Account types: "work" = Entra ID (M365 Business/Enterprise, @company.com),
# "personal" = consumer Microsoft Account (@outlook.com, @hotmail.com, @live.com).
# Personal accounts have no SharePoint and no Teams channels; those scrapers
# are skipped.
ACCOUNT_TYPES = ("work", "personal")
DEFAULT_ACCOUNT_TYPE = "work"

URLS = {
    "work": {
        "login":      "https://www.microsoft365.com/?auth=2",
        "outlook":    "https://outlook.office.com/mail/",
        "people":     "https://outlook.office.com/people/",
        "onedrive":   "https://www.office.com/launch/onedrive?auth=2",
        "teams":      "https://teams.microsoft.com/",
        "sharepoint": "https://www.office.com/launch/sharepoint?auth=2",
        "calendar":   "https://outlook.office.com/calendar/view/week",
        "lists":      "https://www.office.com/launch/lists?auth=2",
        "todo":       "https://to-do.office.com/tasks/",
        "copilot":    "https://m365.cloud.microsoft/chat/",
        "onenote":    "https://www.onenote.com/notebooks",
        # work-only surfaces (unverified routing, like sharepoint)
        "forms":      "https://forms.office.com/",
        "bookings":   "https://outlook.office.com/bookings/",
        "planner":    "https://planner.cloud.microsoft/ui/web",
    },
    "personal": {
        "login":      "https://account.microsoft.com/",
        "outlook":    "https://outlook.live.com/mail/",
        "people":     "https://outlook.live.com/people/",
        # ?v=browse forces the file-browser app; without it, onedrive.live.com's
        # JS redirect sends anyone without host-specific cookies to the marketing
        # page at www.microsoft.com/onedrive/online-cloud-storage.
        "onedrive":   "https://onedrive.live.com/?v=browse",
        "teams":      "https://teams.live.com/",
        "sharepoint": None,  # not available for personal MSA
        "calendar":   "https://outlook.live.com/calendar/view/week",
        "lists":      "https://lists.live.com/",
        # Consumer To Do lives at to-do.LIVE.com (rides the live.com session);
        # to-do.OFFICE.com is the work surface and shows a marketing page for
        # personal accounts.
        "todo":       "https://to-do.live.com/tasks/",
        "copilot":    "https://copilot.microsoft.com/",
        # Consumer OneNote: www.onenote.com/notebooks redirects to
        # onenote.cloud.microsoft/notebooks and rides the live.com session.
        "onenote":    "https://www.onenote.com/notebooks",
        # not available for personal MSA (Entra/work-school only)
        "forms":      None,
        "bookings":   None,
        "planner":    None,
    },
}

# Scrapers that only exist for work accounts (auto-skipped for personal MSA).
WORK_ONLY_SOURCES = {"sharepoint", "teams_channels", "forms", "bookings", "planner"}

# Work-only stub surfaces whose DOM selectors are not yet pinned; skipped on
# `--source all` so full scrapes don't fail with stub errors, while still
# runnable explicitly via `--source <name>` to dump DOM for pinning.
UNPINNED_WORK_SOURCES = {"forms", "bookings", "planner"}

LOGIN_REDIRECT_HOSTS = (
    "login.microsoftonline.com",
    "login.live.com",
    "login.microsoft.com",  # also serves the FIDO/passkey (Windows Hello) prompt
)


def data_root() -> Path:
    env = os.environ.get("M365_LAKE_HOME")
    if env:
        return Path(env).expanduser().resolve()
    return (Path.home() / ".m365-lake").resolve()


@dataclass(frozen=True)
class Paths:
    root: Path

    @property
    def db(self) -> Path:
        return self.root / "lake.db"

    @property
    def profiles(self) -> Path:
        return self.root / "profiles"

    @property
    def blobs(self) -> Path:
        return self.root / "blobs"

    @property
    def logs(self) -> Path:
        return self.root / "logs"

    def profile(self, account_id: str) -> Path:
        return self.profiles / account_id

    def storage_state(self, account_id: str) -> Path:
        return self.profile(account_id) / "storage_state.json"

    def downloads(self, account_id: str) -> Path:
        return self.profile(account_id) / "downloads"

    def profile_json(self, account_id: str) -> Path:
        return self.profile(account_id) / "profile.json"

    def ensure(self) -> None:
        for p in (self.root, self.profiles, self.blobs, self.logs):
            p.mkdir(parents=True, exist_ok=True)


def paths() -> Paths:
    p = Paths(root=data_root())
    p.ensure()
    return p


def load_profile(account_id: str) -> dict:
    p = paths().profile_json(account_id)
    if not p.is_file():
        return {}
    try:
        import json
        return json.loads(p.read_text())
    except Exception:
        return {}


def save_profile(account_id: str, **fields) -> None:
    import json
    p = paths().profile_json(account_id)
    p.parent.mkdir(parents=True, exist_ok=True)
    data = load_profile(account_id)
    data.update(fields)
    data.setdefault("account_id", account_id)
    data.setdefault("account_type", DEFAULT_ACCOUNT_TYPE)
    p.write_text(json.dumps(data, indent=2))


def account_type(account_id: str) -> str:
    return load_profile(account_id).get("account_type") or DEFAULT_ACCOUNT_TYPE


def surface_url(account_id: str, surface: str) -> str | None:
    """Return the correct landing URL for one surface for this account type."""
    return URLS[account_type(account_id)].get(surface)
