#!/usr/bin/env python3
"""Fill SAP Fiori Time Entry from redistributed_schedule.xlsx.

This is intentionally conservative:
- always run --dry-run first
- it opens a real Chromium browser
- you log in and complete 2FA manually
- selectors may need adjustment for your SAP page
"""
from __future__ import annotations

import argparse
import re
from dataclasses import dataclass
from datetime import datetime, date
from pathlib import Path

from openpyxl import load_workbook
from playwright.sync_api import sync_playwright, TimeoutError as PlaywrightTimeoutError

DATE_INPUT = "input[id$='--datePicker-inner']"
TIME_INPUT = "input[id$='--timePicker-inner']"


@dataclass
class Entry:
    day: date
    start: str
    end: str
    work_time: str

    @property
    def sap_date(self) -> str:
        return self.day.strftime("%d.%m.%Y")


def parse_date_cell(value) -> date | None:
    if value is None:
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    s = str(value).strip()
    for fmt in ("%d.%m.%Y", "%Y-%m-%d"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    return None


def read_schedule(path: Path, start_filter: date | None, end_filter: date | None) -> list[Entry]:
    wb = load_workbook(path, data_only=True)
    if "Schedule" not in wb.sheetnames:
        raise ValueError("Workbook must contain a sheet named 'Schedule'")
    ws = wb["Schedule"]
    headers = {str(cell.value).strip(): i for i, cell in enumerate(ws[1], start=1) if cell.value}
    required = ["Date", "Start", "End", "Work time"]
    missing = [h for h in required if h not in headers]
    if missing:
        raise ValueError(f"Missing columns in Schedule sheet: {missing}")

    rows: list[Entry] = []
    for r in range(2, ws.max_row + 1):
        day = parse_date_cell(ws.cell(r, headers["Date"]).value)
        start = str(ws.cell(r, headers["Start"]).value or "").strip()
        end = str(ws.cell(r, headers["End"]).value or "").strip()
        work_time = str(ws.cell(r, headers["Work time"]).value or "").strip()
        if not day or not start or not end:
            continue
        if start_filter and day < start_filter:
            continue
        if end_filter and day > end_filter:
            continue
        rows.append(Entry(day=day, start=start, end=end, work_time=work_time))
    return rows


def parse_iso_date(value: str | None) -> date | None:
    if not value:
        return None
    return datetime.strptime(value, "%Y-%m-%d").date()


def maybe_click_text(page, pattern: str, timeout: int = 2000) -> bool:
    try:
        page.get_by_text(re.compile(pattern, re.I)).first.click(timeout=timeout)
        return True
    except Exception:
        return False


def maybe_click_role_button(page, pattern: str, timeout: int = 3000) -> bool:
    try:
        page.get_by_role("button", name=re.compile(pattern, re.I)).first.click(timeout=timeout)
        return True
    except Exception:
        return False


def ui5_fill(locator, value: str) -> None:
    locator.click()
    locator.press("Meta+A")
    locator.press("Backspace")
    locator.type(value, delay=15)
    locator.press("Enter")
    locator.evaluate("el => { el.dispatchEvent(new Event('change', {bubbles: true})); }")
    locator.press("Tab")


def fill_type(page, label: str, slow_ms: int) -> None:
    # Try common UI patterns. SAP pages differ, so this is the most likely place to adjust.
    candidates = [
        page.get_by_label(re.compile("Type", re.I)),
        page.get_by_role("combobox", name=re.compile("Type", re.I)),
        page.locator("input[aria-label*='Type' i]"),
    ]
    last_error: Exception | None = None
    for loc in candidates:
        try:
            loc.first.click(timeout=2500)
            page.keyboard.press("Meta+A")
            page.keyboard.press("Backspace")
            page.keyboard.type(label, delay=15)
            page.keyboard.press("Enter")
            page.wait_for_timeout(slow_ms)
            return
        except Exception as exc:
            last_error = exc
    raise RuntimeError(f"Could not fill Type field with '{label}'. Adjust fill_type() in fill_sap.py. Last error: {last_error}")


def open_new_entry(page, slow_ms: int) -> None:
    patterns = r"Add|Create|New|Neu|Anlegen|Hinzufügen|Zeile|Entry"
    if maybe_click_role_button(page, patterns, timeout=3000):
        page.wait_for_timeout(slow_ms)
        return
    # Some SAP UI5 apps use icon-only add buttons.
    for selector in ["button[title*='Add' i]", "button[aria-label*='Add' i]", "button[title*='Create' i]", "button[aria-label*='Create' i]"]:
        try:
            page.locator(selector).first.click(timeout=2000)
            page.wait_for_timeout(slow_ms)
            return
        except Exception:
            pass
    raise RuntimeError("Could not find Add/Create/New button. Run with --slow 1000 and adjust open_new_entry().")


def save_entry(page, dry_run: bool, slow_ms: int) -> None:
    if dry_run:
        print("    dry-run: skipping Save")
        return
    if not maybe_click_role_button(page, r"Save|Submit|OK|Sichern|Speichern", timeout=5000):
        raise RuntimeError("Could not find Save/Submit button")
    page.wait_for_timeout(slow_ms)
    # Confirm dialog if present.
    maybe_click_role_button(page, r"OK|Yes|Ja|Confirm", timeout=2500)
    page.wait_for_timeout(slow_ms)


def submit_one(page, entry: Entry, kind_label: str, clock_time: str, dry_run: bool, slow_ms: int) -> None:
    open_new_entry(page, slow_ms)
    fill_type(page, kind_label, slow_ms)

    date_input = page.locator(DATE_INPUT).first
    time_input = page.locator(TIME_INPUT).first
    try:
        ui5_fill(date_input, entry.sap_date)
        ui5_fill(time_input, clock_time)
    except PlaywrightTimeoutError as exc:
        raise RuntimeError(
            "Could not find SAP Date/Time inputs. Adjust DATE_INPUT/TIME_INPUT constants in fill_sap.py."
        ) from exc

    save_entry(page, dry_run, slow_ms)


def main() -> int:
    parser = argparse.ArgumentParser(description="Fill SAP Fiori Time Entry from redistributed_schedule.xlsx")
    parser.add_argument("--url", required=True, help="Full SAP Fiori Time Entry URL")
    parser.add_argument("--xlsx", type=Path, default=Path("redistributed_schedule.xlsx"))
    parser.add_argument("--from", dest="from_date", help="Only submit on/after YYYY-MM-DD")
    parser.add_argument("--to", dest="to_date", help="Only submit on/before YYYY-MM-DD")
    parser.add_argument("--dry-run", action="store_true", help="Fill forms but skip Save")
    parser.add_argument("--slow", type=int, default=100, help="Delay between actions in ms")
    parser.add_argument("--stop-on-error", action="store_true")
    parser.add_argument("--keep-open", action="store_true")
    parser.add_argument("--clock-in-label", default="Clock-in")
    parser.add_argument("--clock-out-label", default="Clock-out")
    args = parser.parse_args()

    entries = read_schedule(args.xlsx, parse_iso_date(args.from_date), parse_iso_date(args.to_date))
    if not entries:
        print("No working-day entries found in workbook/date range.")
        return 0

    print(f"Loaded {len(entries)} working days from {args.xlsx}")
    if args.dry_run:
        print("DRY RUN: the script will not click Save.")

    submitted = 0
    failed = 0
    profile_dir = Path(".sap-profile")

    with sync_playwright() as p:
        browser = p.chromium.launch_persistent_context(str(profile_dir), headless=False, slow_mo=args.slow)
        page = browser.pages[0] if browser.pages else browser.new_page()
        page.goto(args.url)
        print("Log in to SAP and complete 2FA if needed.")
        input("When the SAP Time Entry page is visible, press Enter here to continue...")

        maybe_click_text(page, r"Detailed Entry|Detailed|Detail|Detaillierte", timeout=3000)
        page.wait_for_timeout(args.slow)

        for e in entries:
            print(f"{e.sap_date}: {e.start} -> {e.end} ({e.work_time})")
            try:
                print(f"  Clock-in {e.start}")
                submit_one(page, e, args.clock_in_label, e.start, args.dry_run, args.slow)
                print(f"  Clock-out {e.end}")
                submit_one(page, e, args.clock_out_label, e.end, args.dry_run, args.slow)
                submitted += 1
            except Exception as exc:
                failed += 1
                print(f"  FAILED: {exc}")
                if args.stop_on_error:
                    break

        print(f"Done. Submitted days: {submitted}, failed days: {failed}")
        if args.keep_open:
            input("Press Enter to close Chromium...")
        browser.close()
    return 0 if failed == 0 else 2


if __name__ == "__main__":
    raise SystemExit(main())
