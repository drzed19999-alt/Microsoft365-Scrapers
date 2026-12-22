"""Best-effort normalization of scraped date strings to sortable ISO-8601 (UTC).

Scrapers read whatever the Microsoft UI shows — relative ("2 hours ago"),
locale-absolute ("12/17/2026 11:11:10 AM Pacific Standard Time"), weekday-prefixed
("Fri 11/12"), or time-only ("3:04 PM"). The warehouse orders items by
`received_at`, so those strings must become comparable ISO timestamps or the
"newest first" view is meaningless.

Because every browser context is pinned to en-US (config.BROWSER_LOCALE), we only
need to understand English formats. Anything we can't parse returns None (sorts
last) and the raw string is kept in raw_meta for display/traceability.
"""
from __future__ import annotations

import re
from datetime import datetime, timedelta, timezone

_ISO_RE = re.compile(r"^\d{4}-\d{2}-\d{2}[T ]\d{2}:\d{2}")
_REL_RE = re.compile(
    r"^(?:about\s+|over\s+|almost\s+)?(\d+)\s+"
    r"(second|minute|min|hour|hr|day|week|month|year)s?\s+ago\b",
    re.I,
)
_A_FEW_RE = re.compile(r"^(?:a|an)\s+(second|minute|hour|day|week|month|year)\s+ago\b", re.I)
_UNIT_SECONDS = {
    "second": 1, "minute": 60, "min": 60, "hour": 3600, "hr": 3600,
    "day": 86400, "week": 604800, "month": 2_592_000, "year": 31_536_000,
}
_WEEKDAY_PREFIX = re.compile(
    r"^(?:mon|tue|tues|wed|thu|thur|thurs|fri|sat|sun)[a-z]*\.?,?\s+", re.I
)
_WEEKDAYS = {"mon": 0, "tue": 1, "wed": 2, "thu": 3, "fri": 4, "sat": 5, "sun": 6}
_TIME_RE = re.compile(r"\b(\d{1,2}):(\d{2})(?::\d{2})?\s*([AaPp][Mm])?\b")

# strptime patterns tried against the leading date-ish slice, best/most-specific first.
_ABS_FORMATS = (
    "%m/%d/%Y %I:%M:%S %p",
    "%m/%d/%Y %I:%M %p",
    "%m/%d/%Y %H:%M:%S",
    "%m/%d/%Y %H:%M",
    "%m/%d/%Y",
    "%m/%d/%y %I:%M %p",
    "%m/%d/%y",
    "%Y-%m-%d %H:%M:%S",
    "%Y-%m-%d %H:%M",
    "%Y-%m-%d",
    "%B %d, %Y %I:%M %p",
    "%B %d, %Y",
    "%b %d, %Y %I:%M %p",
    "%b %d, %Y",
    "%b %d %Y",
    "%d %B %Y",
    "%d %b %Y",
)
# Formats with no year — the current year is assumed, then rolled back if the
# result lands in the future (mail/files are in the past).
_NOYEAR_FORMATS = (
    "%b %d",
    "%B %d",
    "%m/%d",
)


def _utcnow(now: datetime | None) -> datetime:
    if now is None:
        return datetime.now(timezone.utc)
    return now if now.tzinfo else now.replace(tzinfo=timezone.utc)


def _fmt(dt: datetime) -> str:
    return dt.astimezone(timezone.utc).isoformat(timespec="seconds").replace("+00:00", "Z")


def _parse_time(s: str):
    """Return (hour, minute) if the string carries a clock time, else None."""
    m = _TIME_RE.search(s)
    if not m:
        return None
    hour = int(m.group(1)) % 24
    minute = int(m.group(2))
    ampm = (m.group(3) or "").lower()
    if ampm == "pm" and hour != 12:
        hour += 12
    elif ampm == "am" and hour == 12:
        hour = 0
    if 0 <= hour <= 23 and 0 <= minute <= 59:
        return hour, minute
    return None


def _combine(base: datetime, hm) -> datetime:
    if hm is None:
        return base.replace(hour=0, minute=0, second=0, microsecond=0)
    return base.replace(hour=hm[0], minute=hm[1], second=0, microsecond=0)


def _try_absolute(s: str, now: datetime) -> datetime | None:
    s = s.strip().strip(",")
    for fmt in _ABS_FORMATS:
        try:
            dt = datetime.strptime(s, fmt)
            return dt.replace(tzinfo=timezone.utc)
        except ValueError:
            continue
    for fmt in _NOYEAR_FORMATS:
        try:
            dt = datetime.strptime(s, fmt).replace(year=now.year, tzinfo=timezone.utc)
            # No-year dates are in the past; if we overshoot into the future, it
            # was last year.
            if dt > now + timedelta(days=1):
                dt = dt.replace(year=now.year - 1)
            return dt
        except ValueError:
            continue
    return None


def to_iso(raw, *, now: datetime | None = None) -> str | None:
    """Normalize one scraped date string to ISO-8601 UTC, or None if unparseable."""
    if raw is None:
        return None
    s = str(raw).strip()
    if not s:
        return None
    now = _utcnow(now)

    if _ISO_RE.match(s):
        try:
            dt = datetime.fromisoformat(s.replace("Z", "+00:00"))
            if dt.tzinfo is None:
                dt = dt.replace(tzinfo=timezone.utc)
            return _fmt(dt)
        except ValueError:
            pass

    low = s.lower()
    if low in ("just now", "now", "a moment ago", "moments ago", "seconds ago"):
        return _fmt(now)
    if low.startswith("today"):
        return _fmt(_combine(now, _parse_time(s)))
    if low.startswith("yesterday"):
        return _fmt(_combine(now - timedelta(days=1), _parse_time(s)))

    m = _REL_RE.match(low)
    if m:
        return _fmt(now - timedelta(seconds=int(m.group(1)) * _UNIT_SECONDS[m.group(2).lower()]))
    m = _A_FEW_RE.match(low)
    if m:
        return _fmt(now - timedelta(seconds=_UNIT_SECONDS[m.group(1).lower()]))

    # Strip a leading weekday word ("Fri 11/12", "Mon, Dec 8") before absolute parse.
    stripped = _WEEKDAY_PREFIX.sub("", s).strip()

    # A weekday with no date ("Mon", "Mon 3:04 PM"), as mail lists show this
    # week's items: the most recent such day, today included.
    wd = re.match(r"^(mon|tue|wed|thu|fri|sat|sun)[a-z]*\.?,?(?:\s|$)", s, re.I)
    after = s[wd.end():].strip() if wd else ""
    if wd and (not after or re.fullmatch(r"\d{1,2}:\d{2}(?::\d{2})?\s*(?:[AaPp][Mm])?", after)):
        back = (now.weekday() - _WEEKDAYS[wd.group(1).lower()]) % 7
        return _fmt(_combine(now - timedelta(days=back), _parse_time(after) if after else None))

    # Time-only ("3:04 PM") → today at that time.
    if re.fullmatch(r"\d{1,2}:\d{2}(?::\d{2})?\s*[AaPp]?[Mm]?", stripped):
        hm = _parse_time(stripped)
        if hm is not None:
            return _fmt(_combine(now, hm))

    # Try the whole (weekday-stripped) string, then progressively shorter leading
    # slices so trailing timezone names ("... AM Pacific Standard Time") drop off.
    candidates = [stripped]
    tm = _TIME_RE.search(stripped)
    if tm:
        candidates.append(stripped[: tm.end()].strip())  # date + time, no tz tail
    candidates.append(stripped.split("  ")[0].strip())
    # date-only leading token group (e.g. "12/17/2026")
    dm = re.match(r"^([A-Za-z]+\s+\d{1,2},?\s*\d{0,4}|\d{1,4}[/-]\d{1,2}[/-]?\d{0,4})", stripped)
    if dm:
        candidates.append(dm.group(1).strip())

    for cand in candidates:
        if not cand:
            continue
        dt = _try_absolute(cand, now)
        if dt is not None:
            return _fmt(dt)
    return None
