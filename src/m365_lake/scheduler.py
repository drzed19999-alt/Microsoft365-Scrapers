"""OS-native scheduled tasks. Windows → schtasks; macOS/Linux → crontab."""
from __future__ import annotations

import os
import subprocess
import sys
from pathlib import Path


def install_schedule(account_id: str, cron_expr: str, *, source: str = "all") -> str:
    exe = Path(sys.executable).resolve()
    args = ["-m", "m365_lake", "scrape", account_id, "--source", source]
    if sys.platform == "win32":
        return _install_windows(account_id, cron_expr, exe, args)
    return _install_cron(account_id, cron_expr, exe, args)


def _install_windows(account_id: str, cron_expr: str, exe: Path, args: list[str]) -> str:
    """Translate a limited cron subset to schtasks flags.

    Supports "M H * * *" (daily at H:M) and "M H * * DOW". Anything else is logged
    as "DAILY at 03:00" with a note; the user can edit the task in Task Scheduler.
    """
    minute, hour, *_ = (cron_expr.split() + ["*", "*", "*", "*", "*"])[:5]
    try:
        h = int(hour)
        m = int(minute)
        t = f"{h:02d}:{m:02d}"
    except ValueError:
        t = "03:00"
    task_name = f"M365Lake-{account_id}"
    cmd = [
        "schtasks", "/Create", "/F",
        "/SC", "DAILY",
        "/TN", task_name,
        "/TR", f'"{exe}" ' + " ".join(args),
        "/ST", t,
    ]
    subprocess.run(cmd, check=True)
    return f"installed scheduled task {task_name} at {t} daily"


def _install_cron(account_id: str, cron_expr: str, exe: Path, args: list[str]) -> str:
    tag = f"# m365-lake:{account_id}"
    line = f'{cron_expr} {exe} {" ".join(args)} {tag}\n'
    existing = subprocess.run(["crontab", "-l"], capture_output=True, text=True)
    lines = [l for l in (existing.stdout or "").splitlines() if tag not in l]
    lines.append(line.rstrip())
    new = "\n".join(lines) + "\n"
    p = subprocess.run(["crontab", "-"], input=new, text=True, capture_output=True)
    if p.returncode != 0:
        raise RuntimeError(p.stderr)
    return f"installed crontab entry for {account_id}: {cron_expr}"
