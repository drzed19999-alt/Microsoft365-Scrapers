"""Shared types + HTTP client for pushing scraped items to the ingest server."""
from __future__ import annotations

import asyncio
import base64
import logging
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

import aiohttp

from m365_lake.config import INGEST_URL

log = logging.getLogger("m365_lake.scrapers")


@dataclass
class ScrapeReport:
    source: str
    items_new: int = 0
    items_updated: int = 0
    items_skipped: int = 0
    attachments: int = 0
    bytes_downloaded: int = 0
    errors: list[str] = field(default_factory=list)

    def merge(self, other: "ScrapeReport") -> None:
        self.items_new += other.items_new
        self.items_updated += other.items_updated
        self.items_skipped += other.items_skipped
        self.attachments += other.attachments
        self.bytes_downloaded += other.bytes_downloaded
        self.errors.extend(other.errors)


@dataclass
class ScrapeContext:
    """Passed to every scraper's `scrape(ctx)` entrypoint."""

    account_id: str
    display_name: str
    ingest: "IngestClient"
    browser: Any  # m365_lake.browser.BrowserSession, loose-typed to avoid cycles
    full: bool = False
    max_items: int | None = None
    # Open each record's own page for its full detail (Salesforce). Off by
    # default: it is an overnight pass, not something a daily update should do.
    deep: bool = False
    # Restrict the deep pass to these objects (Salesforce). Empty means all;
    # it matters because one object can dwarf the rest - 15,972 Cases against
    # 2,416 Accounts - and whole-org detail is a multi-day run.
    deep_objects: tuple[str, ...] = ()
    # Go straight to the record pass, skipping the list-view sweep. For
    # resuming a long deep run: the rows are already in the lake, and
    # re-walking 85 Case views first costs half an hour for nothing.
    deep_only: bool = False
    # Deepen only records whose name contains this (case-insensitive). For
    # spot-checking one record against Salesforce without a whole pass.
    deep_match: str = ""
    deep_follow: bool = True
    # Told of milestones a later run can build on ("lists_done": every list
    # view read in full), so a stopped run can be carried on without redoing
    # them. Called with the milestone's name; None when nobody is listening.
    on_progress: Any = None


class IngestClient:
    """Minimal async client for the local ingest server."""

    def __init__(self, base_url: str = INGEST_URL, *, session: aiohttp.ClientSession | None = None) -> None:
        self.base_url = base_url.rstrip("/")
        self._session = session
        self._owns = session is None

    async def __aenter__(self) -> "IngestClient":
        if self._session is None:
            self._session = aiohttp.ClientSession(
                timeout=aiohttp.ClientTimeout(total=None, sock_read=60, sock_connect=10),
            )
        return self

    async def __aexit__(self, *_: Any) -> None:
        if self._owns and self._session is not None:
            await self._session.close()

    async def _post(self, path: str, body: dict) -> dict:
        assert self._session is not None
        attempt = 0
        while True:
            attempt += 1
            try:
                async with self._session.post(self.base_url + path, json=body) as resp:
                    text = await resp.text()
                    if resp.status >= 500 and attempt < 5:
                        await asyncio.sleep(0.5 * attempt)
                        continue
                    if resp.status >= 400:
                        raise RuntimeError(f"ingest {path} -> {resp.status}: {text[:300]}")
                    return (await resp.json()) if text else {}
            except aiohttp.ClientError as e:
                if attempt < 5:
                    await asyncio.sleep(0.5 * attempt)
                    continue
                raise RuntimeError(f"ingest {path} connection failed: {e}") from e

    async def post_folder(self, body: dict) -> None:
        await self._post("/ingest/folder", body)

    async def post_item(self, body: dict) -> None:
        await self._post("/ingest/item", body)

    async def seen_ids(self, account_id: str, source: str) -> set[str]:
        data = await self._post("/ingest/seen-ids", {"account_id": account_id, "source": source})
        return set(data.get("ids", []))


def file_to_attachment(path: Path, filename: str | None = None) -> dict:
    """Read a downloaded file and encode it as an inline attachment payload."""
    raw = path.read_bytes()
    return {
        "filename": filename or path.name,
        "byte_size": len(raw),
        "data_b64": base64.b64encode(raw).decode("ascii"),
    }
