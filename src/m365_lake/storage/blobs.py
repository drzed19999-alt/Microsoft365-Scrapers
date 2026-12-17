"""Content-addressed blob store. blobs/<sha[0:2]>/<sha>.bin, dedup by SHA-256."""
from __future__ import annotations

import hashlib
import os
import tempfile
from pathlib import Path
from typing import BinaryIO, Iterable


def blob_path(root: Path, sha: str) -> Path:
    return root / sha[:2] / f"{sha}.bin"


def has_blob(root: Path, sha: str) -> bool:
    return blob_path(root, sha).is_file()


def write_blob_bytes(root: Path, data: bytes) -> str:
    sha = hashlib.sha256(data).hexdigest()
    dest = blob_path(root, sha)
    if dest.is_file():
        return sha
    dest.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp = tempfile.mkstemp(dir=dest.parent, prefix=".tmp-")
    try:
        with os.fdopen(fd, "wb") as f:
            f.write(data)
        os.replace(tmp, dest)
    except Exception:
        try:
            os.unlink(tmp)
        except OSError:
            pass
        raise
    return sha


def write_blob_stream(root: Path, chunks: Iterable[bytes]) -> tuple[str, int]:
    """Write a stream, return (sha256_hex, byte_size). Atomic via tempfile+rename."""
    h = hashlib.sha256()
    size = 0
    staging = root / ".staging"
    staging.mkdir(parents=True, exist_ok=True)
    fd, tmp = tempfile.mkstemp(dir=staging, prefix=".tmp-")
    try:
        with os.fdopen(fd, "wb") as f:
            for chunk in chunks:
                if not chunk:
                    continue
                h.update(chunk)
                size += len(chunk)
                f.write(chunk)
        sha = h.hexdigest()
        dest = blob_path(root, sha)
        if dest.is_file():
            os.unlink(tmp)
            return sha, size
        dest.parent.mkdir(parents=True, exist_ok=True)
        os.replace(tmp, dest)
        return sha, size
    except Exception:
        try:
            os.unlink(tmp)
        except OSError:
            pass
        raise


def read_blob(root: Path, sha: str) -> bytes:
    return blob_path(root, sha).read_bytes()


def open_blob(root: Path, sha: str) -> BinaryIO:
    return open(blob_path(root, sha), "rb")
