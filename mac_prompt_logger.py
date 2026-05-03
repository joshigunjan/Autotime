#!/usr/bin/env python3
"""macOS popup logger for SAP time reconstruction.

Each saved popup is treated as one time block, e.g. 30 minutes.
The output CSV is intentionally simple and can be converted by
make_schedule_from_log.py.
"""
from __future__ import annotations

import argparse
import csv
import subprocess
from datetime import datetime
from pathlib import Path

FIELDNAMES = ["timestamp", "entry", "active_app", "window_title", "interval_minutes"]


def run_osascript(script: str) -> str:
    result = subprocess.run(
        ["osascript", "-e", script],
        text=True,
        stdout=subprocess.PIPE,
        stderr=subprocess.DEVNULL,
        check=False,
    )
    return result.stdout.strip()


def get_active_app() -> str:
    return run_osascript(
        'tell application "System Events" to get name of first application process whose frontmost is true'
    )


def get_window_title(active_app: str) -> str:
    if not active_app:
        return ""
    # AppleScript string escaping for app names with quotes/backslashes.
    app = active_app.replace('\\', '\\\\').replace('"', '\\"')
    return run_osascript(
        f'tell application "System Events" to tell process "{app}" to get name of front window'
    )


def ask_user() -> str:
    # Return empty string on Skip, Cancel, or empty save.
    script = r'''
try
  set answer to text returned of (display dialog "What are you working on?" default answer "" buttons {"Skip", "Save"} default button "Save" with title "AutoTime")
  return answer
on error
  return ""
end try
'''
    return run_osascript(script).strip()


def append_row(log_path: Path, row: dict[str, str]) -> None:
    log_path.parent.mkdir(parents=True, exist_ok=True)
    exists = log_path.exists()
    with log_path.open("a", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=FIELDNAMES)
        if not exists:
            writer.writeheader()
        writer.writerow(row)


def main() -> int:
    parser = argparse.ArgumentParser(description="Ask what you are doing and save one time block.")
    parser.add_argument("--interval-minutes", type=int, default=30)
    parser.add_argument(
        "--log",
        type=Path,
        default=Path.home() / "Documents" / "autotime_sap" / "autotime_log.csv",
    )
    args = parser.parse_args()

    active_app = get_active_app()
    window_title = get_window_title(active_app)
    entry = ask_user()

    if not entry:
        return 0

    append_row(
        args.log,
        {
            "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "entry": entry,
            "active_app": active_app,
            "window_title": window_title,
            "interval_minutes": str(args.interval_minutes),
        },
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
