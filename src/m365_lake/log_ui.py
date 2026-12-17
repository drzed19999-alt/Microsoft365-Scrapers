"""Colored terminal narration for scrapes.

We deliberately avoid colorama/rich to keep deps tiny. Modern Windows Terminal,
Windows Terminal inside PowerShell, VS Code terminal and Unix shells all render
ANSI, so this is "good enough" without a dependency. Fall back to plain text if
NO_COLOR is set or stdout is not a tty.
"""
from __future__ import annotations

import io
import os
import sys
import time
from contextlib import contextmanager

# Windows' default console encoding is cp1252, which can't encode the box-drawing
# and check-mark glyphs we use. Reconfigure stdout/stderr to UTF-8 once at import
# time, falling back silently if we can't.
for _stream_name in ("stdout", "stderr"):
    _stream = getattr(sys, _stream_name, None)
    if isinstance(_stream, io.TextIOWrapper):
        try:
            _stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass

RESET  = "\x1b[0m"
BOLD   = "\x1b[1m"
DIM    = "\x1b[2m"

FG = {
    "gray":    "\x1b[90m",
    "red":     "\x1b[91m",
    "green":   "\x1b[92m",
    "yellow":  "\x1b[93m",
    "blue":    "\x1b[94m",
    "magenta": "\x1b[95m",
    "cyan":    "\x1b[96m",
    "white":   "\x1b[97m",
}

SOURCE_COLORS = {
    "outlook":        "cyan",
    "onedrive":       "blue",
    "teams_chat":     "magenta",
    "teams-chat":     "magenta",
    "contacts":       "yellow",
    "sharepoint":     "green",
    "teams_channels": "magenta",
    "teams-channels": "magenta",
    "ingest":         "gray",
    "login":          "white",
    "browser":        "gray",
}


def _enabled() -> bool:
    if os.environ.get("NO_COLOR"):
        return False
    if os.environ.get("M365_LAKE_NO_COLOR"):
        return False
    # Windows Terminal, VS Code, modern conhost all set these; otherwise honor tty check.
    return sys.stdout.isatty() or bool(os.environ.get("WT_SESSION") or os.environ.get("TERM_PROGRAM"))


_COLOR = _enabled()


def _wrap(s: str, *codes: str) -> str:
    if not _COLOR or not codes:
        return s
    return "".join(codes) + s + RESET


def _tag(source: str) -> str:
    color = FG[SOURCE_COLORS.get(source, "white")]
    label = f" {source:^14s} "
    return _wrap(label, color, BOLD) if _COLOR else f"[{source}]"


def _emit(source: str, mark: str, mark_color: str, msg: str) -> None:
    now = time.strftime("%H:%M:%S")
    ts = _wrap(now, DIM)
    marker = _wrap(mark, FG[mark_color], BOLD)
    print(f"{ts} {_tag(source)} {marker} {msg}", flush=True)


def step(source: str, msg: str) -> None:
    _emit(source, "→", "cyan", msg)


def info(source: str, msg: str) -> None:
    _emit(source, "·", "gray", msg)


def ok(source: str, msg: str) -> None:
    _emit(source, "✓", "green", msg)


def warn(source: str, msg: str) -> None:
    _emit(source, "!", "yellow", msg)


def err(source: str, msg: str) -> None:
    _emit(source, "✗", "red", msg)


def banner(text: str) -> None:
    bar = "─" * max(8, len(text) + 4)
    print(_wrap(bar, FG["gray"]))
    print("  " + _wrap(text, BOLD))
    print(_wrap(bar, FG["gray"]), flush=True)


def report_line(source: str, *, new: int, skipped: int, attachments: int, bytes_: int, errors: int) -> None:
    parts = [
        _wrap(f"new={new}",             FG["green"], BOLD) if new else f"new={new}",
        _wrap(f"skipped={skipped}",     FG["gray"]),
        _wrap(f"attachments={attachments}", FG["blue"]) if attachments else f"attachments={attachments}",
        _wrap(f"bytes={_human(bytes_)}", FG["blue"]) if bytes_ else f"bytes=0",
        _wrap(f"errors={errors}",       FG["red"], BOLD) if errors else _wrap("errors=0", FG["gray"]),
    ]
    mark = "✓" if errors == 0 else "!"
    color = "green" if errors == 0 else "yellow"
    _emit(source, mark, color, "  ".join(parts))


def _human(n: int) -> str:
    units = ["B", "KB", "MB", "GB"]
    i = 0
    x = float(n)
    while x >= 1024 and i < len(units) - 1:
        x /= 1024
        i += 1
    return f"{x:.1f}{units[i]}" if i else f"{int(x)}{units[i]}"


@contextmanager
def timed(source: str, label: str):
    step(source, label)
    t0 = time.monotonic()
    try:
        yield
    finally:
        dt = time.monotonic() - t0
        info(source, f"{label} — {dt:.1f}s")
