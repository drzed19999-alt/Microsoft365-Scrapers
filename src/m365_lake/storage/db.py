"""SQLite schema, migrations, and the thin query helpers the server uses."""
from __future__ import annotations

import json
import sqlite3
import threading
from contextlib import contextmanager
from pathlib import Path
from typing import Any, Iterable, Iterator

SCHEMA = """
CREATE TABLE IF NOT EXISTS accounts (
    account_id TEXT PRIMARY KEY,
    display_name TEXT NOT NULL,
    created_at TEXT NOT NULL,
    last_scraped_at TEXT
);

CREATE TABLE IF NOT EXISTS folders (
    account_id TEXT NOT NULL,
    source TEXT NOT NULL,
    folder_id TEXT NOT NULL,
    name TEXT NOT NULL,
    full_path TEXT NOT NULL,
    status TEXT NOT NULL DEFAULT 'active',
    item_count INTEGER NOT NULL DEFAULT 0,
    PRIMARY KEY (account_id, source, folder_id)
);

CREATE INDEX IF NOT EXISTS folders_by_account_source
    ON folders(account_id, source);

CREATE TABLE IF NOT EXISTS items (
    account_id TEXT NOT NULL,
    source TEXT NOT NULL,
    item_id TEXT NOT NULL,
    folder_id TEXT,
    item_type TEXT NOT NULL,
    subject TEXT,
    sender_name TEXT,
    sender_address TEXT,
    recipients_json TEXT,
    received_at TEXT,
    body_text TEXT,
    body_html_sha256 TEXT,
    has_attachments INTEGER NOT NULL DEFAULT 0,
    raw_meta_json TEXT,
    scraped_at TEXT NOT NULL,
    PRIMARY KEY (account_id, source, item_id)
);

CREATE INDEX IF NOT EXISTS items_by_folder
    ON items(account_id, source, folder_id, received_at DESC);

CREATE INDEX IF NOT EXISTS items_by_time
    ON items(account_id, source, received_at DESC);

CREATE VIRTUAL TABLE IF NOT EXISTS items_fts USING fts5(
    subject, sender_name, body_text,
    content='items',
    content_rowid='rowid',
    tokenize='porter unicode61'
);

CREATE TRIGGER IF NOT EXISTS items_fts_ai AFTER INSERT ON items BEGIN
    INSERT INTO items_fts(rowid, subject, sender_name, body_text)
    VALUES (new.rowid, new.subject, new.sender_name, new.body_text);
END;

CREATE TRIGGER IF NOT EXISTS items_fts_ad AFTER DELETE ON items BEGIN
    INSERT INTO items_fts(items_fts, rowid, subject, sender_name, body_text)
    VALUES ('delete', old.rowid, old.subject, old.sender_name, old.body_text);
END;

CREATE TRIGGER IF NOT EXISTS items_fts_au AFTER UPDATE ON items BEGIN
    INSERT INTO items_fts(items_fts, rowid, subject, sender_name, body_text)
    VALUES ('delete', old.rowid, old.subject, old.sender_name, old.body_text);
    INSERT INTO items_fts(rowid, subject, sender_name, body_text)
    VALUES (new.rowid, new.subject, new.sender_name, new.body_text);
END;

CREATE TABLE IF NOT EXISTS attachments (
    account_id TEXT NOT NULL,
    source TEXT NOT NULL,
    item_id TEXT NOT NULL,
    idx INTEGER NOT NULL,
    filename TEXT NOT NULL,
    content_type TEXT,
    byte_size INTEGER,
    blob_sha256 TEXT,
    source_url TEXT,
    PRIMARY KEY (account_id, source, item_id, idx)
);

CREATE INDEX IF NOT EXISTS attachments_by_item
    ON attachments(account_id, source, item_id);

CREATE TABLE IF NOT EXISTS seen_ids (
    account_id TEXT NOT NULL,
    source TEXT NOT NULL,
    item_id TEXT NOT NULL,
    seen_at TEXT NOT NULL,
    PRIMARY KEY (account_id, source, item_id)
);
"""


_lock = threading.Lock()


def connect(db_path: Path) -> sqlite3.Connection:
    db_path.parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(db_path, check_same_thread=False, isolation_level=None)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA journal_mode = WAL")
    conn.execute("PRAGMA synchronous = NORMAL")
    conn.execute("PRAGMA foreign_keys = ON")
    conn.execute("PRAGMA busy_timeout = 5000")
    return conn


def init_schema(conn: sqlite3.Connection) -> None:
    with _lock:
        conn.executescript(SCHEMA)


@contextmanager
def tx(conn: sqlite3.Connection) -> Iterator[sqlite3.Connection]:
    with _lock:
        conn.execute("BEGIN IMMEDIATE")
        try:
            yield conn
        except Exception:
            conn.execute("ROLLBACK")
            raise
        else:
            conn.execute("COMMIT")


def upsert_account(conn: sqlite3.Connection, account_id: str, display_name: str, now_iso: str) -> None:
    with tx(conn):
        conn.execute(
            """
            INSERT INTO accounts(account_id, display_name, created_at, last_scraped_at)
            VALUES (?, ?, ?, ?)
            ON CONFLICT(account_id) DO UPDATE SET
                display_name = excluded.display_name,
                last_scraped_at = excluded.last_scraped_at
            """,
            (account_id, display_name, now_iso, now_iso),
        )


def touch_account_scraped(conn: sqlite3.Connection, account_id: str, now_iso: str) -> None:
    with tx(conn):
        conn.execute(
            "UPDATE accounts SET last_scraped_at = ? WHERE account_id = ?",
            (now_iso, account_id),
        )


def upsert_folder(
    conn: sqlite3.Connection,
    account_id: str,
    source: str,
    folder_id: str,
    name: str,
    full_path: str,
    status: str = "active",
    item_count: int | None = None,
) -> None:
    with tx(conn):
        if item_count is None:
            conn.execute(
                """
                INSERT INTO folders(account_id, source, folder_id, name, full_path, status)
                VALUES (?, ?, ?, ?, ?, ?)
                ON CONFLICT(account_id, source, folder_id) DO UPDATE SET
                    name = excluded.name,
                    full_path = excluded.full_path,
                    status = excluded.status
                """,
                (account_id, source, folder_id, name, full_path, status),
            )
        else:
            conn.execute(
                """
                INSERT INTO folders(account_id, source, folder_id, name, full_path, status, item_count)
                VALUES (?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT(account_id, source, folder_id) DO UPDATE SET
                    name = excluded.name,
                    full_path = excluded.full_path,
                    status = excluded.status,
                    item_count = excluded.item_count
                """,
                (account_id, source, folder_id, name, full_path, status, item_count),
            )


def upsert_item(conn: sqlite3.Connection, row: dict) -> None:
    with tx(conn):
        conn.execute(
            """
            INSERT INTO items(
                account_id, source, item_id, folder_id, item_type,
                subject, sender_name, sender_address, recipients_json,
                received_at, body_text, body_html_sha256, has_attachments,
                raw_meta_json, scraped_at
            ) VALUES (
                :account_id, :source, :item_id, :folder_id, :item_type,
                :subject, :sender_name, :sender_address, :recipients_json,
                :received_at, :body_text, :body_html_sha256, :has_attachments,
                :raw_meta_json, :scraped_at
            )
            ON CONFLICT(account_id, source, item_id) DO UPDATE SET
                folder_id = excluded.folder_id,
                item_type = excluded.item_type,
                subject = excluded.subject,
                sender_name = excluded.sender_name,
                sender_address = excluded.sender_address,
                recipients_json = excluded.recipients_json,
                received_at = excluded.received_at,
                body_text = excluded.body_text,
                body_html_sha256 = excluded.body_html_sha256,
                has_attachments = excluded.has_attachments,
                raw_meta_json = excluded.raw_meta_json,
                scraped_at = excluded.scraped_at
            """,
            row,
        )
        conn.execute(
            """
            INSERT INTO seen_ids(account_id, source, item_id, seen_at)
            VALUES (:account_id, :source, :item_id, :scraped_at)
            ON CONFLICT(account_id, source, item_id) DO UPDATE SET seen_at = excluded.seen_at
            """,
            row,
        )


def upsert_attachment(conn: sqlite3.Connection, row: dict) -> None:
    with tx(conn):
        conn.execute(
            """
            INSERT INTO attachments(
                account_id, source, item_id, idx,
                filename, content_type, byte_size, blob_sha256, source_url
            ) VALUES (
                :account_id, :source, :item_id, :idx,
                :filename, :content_type, :byte_size, :blob_sha256, :source_url
            )
            ON CONFLICT(account_id, source, item_id, idx) DO UPDATE SET
                filename = excluded.filename,
                content_type = excluded.content_type,
                byte_size = excluded.byte_size,
                blob_sha256 = excluded.blob_sha256,
                source_url = excluded.source_url
            """,
            row,
        )


def get_seen_ids(conn: sqlite3.Connection, account_id: str, source: str) -> set[str]:
    rows = conn.execute(
        "SELECT item_id FROM seen_ids WHERE account_id = ? AND source = ?",
        (account_id, source),
    ).fetchall()
    return {r["item_id"] for r in rows}


def list_accounts(conn: sqlite3.Connection) -> list[dict]:
    rows = conn.execute(
        """
        SELECT a.account_id, a.display_name, a.created_at, a.last_scraped_at,
               COALESCE((SELECT COUNT(*) FROM items i WHERE i.account_id = a.account_id), 0) AS item_count
        FROM accounts a
        ORDER BY a.display_name COLLATE NOCASE
        """
    ).fetchall()
    return [dict(r) for r in rows]


def source_counts(conn: sqlite3.Connection, account_id: str) -> dict[str, int]:
    rows = conn.execute(
        """
        SELECT source, COUNT(*) AS n FROM items
        WHERE account_id = ? GROUP BY source
        """,
        (account_id,),
    ).fetchall()
    return {r["source"]: r["n"] for r in rows}


def list_folders(conn: sqlite3.Connection, account_id: str, source: str) -> list[dict]:
    rows = conn.execute(
        """
        SELECT folder_id, name, full_path, status,
               (SELECT COUNT(*) FROM items i
                WHERE i.account_id = f.account_id AND i.source = f.source AND i.folder_id = f.folder_id)
                AS item_count
        FROM folders f
        WHERE account_id = ? AND source = ?
        ORDER BY full_path COLLATE NOCASE
        """,
        (account_id, source),
    ).fetchall()
    return [dict(r) for r in rows]


def _fts_query(q: str) -> str:
    """Turn arbitrary user text into a safe FTS5 MATCH expression.

    Raw input like `foo:bar`, `(x`, or a stray `"` is valid FTS5 *syntax* that
    would raise and 500 the request. We split on whitespace and wrap each token
    as a quoted phrase (doubling embedded quotes), which makes every character
    literal; tokens are implicitly AND-ed. A trailing `*` is preserved as a
    prefix search.
    """
    tokens = q.split()
    parts: list[str] = []
    for tok in tokens:
        prefix = tok.endswith("*") and len(tok) > 1
        core = tok[:-1] if prefix else tok
        core = core.replace('"', '""')
        if not core:
            continue
        parts.append(f'"{core}"*' if prefix else f'"{core}"')
    return " ".join(parts)


def list_items(
    conn: sqlite3.Connection,
    account_id: str,
    source: str,
    *,
    folder_id: str | None = None,
    q: str | None = None,
    limit: int = 200,
    offset: int = 0,
) -> list[dict]:
    args: list[Any] = [account_id, source]
    where = "i.account_id = ? AND i.source = ?"
    if folder_id:
        where += " AND i.folder_id = ?"
        args.append(folder_id)
    if q:
        q = _fts_query(q)
    if q:
        sql = f"""
            SELECT i.account_id, i.source, i.item_id, i.folder_id, i.item_type,
                   i.subject, i.sender_name, i.sender_address, i.received_at,
                   i.has_attachments, i.raw_meta_json,
                   snippet(items_fts, 2, '<mark>', '</mark>', '…', 20) AS snippet
            FROM items i
            JOIN items_fts ON items_fts.rowid = i.rowid
            WHERE {where} AND items_fts MATCH ?
            ORDER BY i.received_at DESC
            LIMIT ? OFFSET ?
        """
        args.extend([q, limit, offset])
    else:
        sql = f"""
            SELECT i.account_id, i.source, i.item_id, i.folder_id, i.item_type,
                   i.subject, i.sender_name, i.sender_address, i.received_at,
                   i.has_attachments, i.raw_meta_json, NULL AS snippet
            FROM items i
            WHERE {where}
            ORDER BY i.received_at DESC
            LIMIT ? OFFSET ?
        """
        args.extend([limit, offset])
    rows = conn.execute(sql, args).fetchall()
    out = []
    for r in rows:
        d = dict(r)
        raw = d.pop("raw_meta_json", None)
        if raw:
            try:
                d["raw_meta"] = json.loads(raw)
            except Exception:
                pass
        out.append(d)
    return out


def known_ids(conn: sqlite3.Connection, account_id: str, source: str,
              ids: list[str]) -> list[str]:
    """Which of these item ids the lake holds - so a link can open locally."""
    want = [i for i in dict.fromkeys(ids) if i][:2000]
    found: list[str] = []
    for start in range(0, len(want), 500):           # stay under SQLite's variable cap
        chunk = want[start:start + 500]
        marks = ",".join("?" * len(chunk))
        found += [r[0] for r in conn.execute(
            f"SELECT item_id FROM items WHERE account_id = ? AND source = ? "
            f"AND item_id IN ({marks})", [account_id, source, *chunk])]
    return found


def get_item(conn: sqlite3.Connection, account_id: str, source: str, item_id: str) -> dict | None:
    row = conn.execute(
        """
        SELECT * FROM items
        WHERE account_id = ? AND source = ? AND item_id = ?
        """,
        (account_id, source, item_id),
    ).fetchone()
    if not row:
        return None
    item = dict(row)
    atts = conn.execute(
        """
        SELECT idx, filename, content_type, byte_size, blob_sha256, source_url
        FROM attachments
        WHERE account_id = ? AND source = ? AND item_id = ?
        ORDER BY idx
        """,
        (account_id, source, item_id),
    ).fetchall()
    item["attachments"] = [dict(a) for a in atts]
    for k in ("recipients_json", "raw_meta_json"):
        if item.get(k):
            try:
                item[k[:-5]] = json.loads(item[k])
            except Exception:
                pass
    return item


def compact(conn: sqlite3.Connection) -> None:
    conn.execute("INSERT INTO items_fts(items_fts) VALUES ('optimize')")
    conn.execute("VACUUM")


def reset_account(conn: sqlite3.Connection, account_id: str) -> None:
    with tx(conn):
        for table in ("items", "attachments", "folders", "seen_ids"):
            conn.execute(f"DELETE FROM {table} WHERE account_id = ?", (account_id,))
        conn.execute("DELETE FROM accounts WHERE account_id = ?", (account_id,))
