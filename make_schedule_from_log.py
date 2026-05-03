#!/usr/bin/env python3
"""Convert AutoTime popup log to an SAP-ready redistributed_schedule.xlsx.

The logic mirrors the README workflow from skalarproduktraum/autotime, but it
uses our own popup log instead of Daily exports.
"""
from __future__ import annotations

import argparse
import calendar
import csv
import hashlib
import math
import re
from dataclasses import dataclass, field
from datetime import date, datetime, time, timedelta
from pathlib import Path
from typing import Iterable

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

MAX_WORK_HOURS = 9.0


@dataclass
class DayRecord:
    day: date
    original_hours: float = 0.0
    work_hours: float = 0.0
    first_seen: datetime | None = None
    entries: list[str] = field(default_factory=list)
    is_weekend: bool = False
    is_manual_off: bool = False
    defaulted_start: bool = False
    sent: dict[date, float] = field(default_factory=dict)
    received: dict[date, float] = field(default_factory=dict)
    notes: list[str] = field(default_factory=list)

    @property
    def eligible_receiver(self) -> bool:
        return (
            not self.is_weekend
            and not self.is_manual_off
            and self.original_hours > 0
            and self.work_hours < MAX_WORK_HOURS - 1e-9
        )


def parse_month(value: str) -> tuple[int, int]:
    m = re.fullmatch(r"(\d{4})-(\d{2})", value)
    if not m:
        raise argparse.ArgumentTypeError("month must be YYYY-MM")
    year, month = int(m.group(1)), int(m.group(2))
    if month < 1 or month > 12:
        raise argparse.ArgumentTypeError("month must be between 01 and 12")
    return year, month


def parse_ddmmyyyy(value: str) -> date:
    try:
        return datetime.strptime(value, "%d.%m.%Y").date()
    except ValueError as exc:
        raise argparse.ArgumentTypeError(f"invalid date '{value}', expected DD.MM.YYYY") from exc


def expand_off_ranges(values: Iterable[str]) -> set[date]:
    days: set[date] = set()
    for value in values:
        if "-" in value:
            start_s, end_s = value.split("-", 1)
            start = parse_ddmmyyyy(start_s.strip())
            end = parse_ddmmyyyy(end_s.strip())
            if end < start:
                raise argparse.ArgumentTypeError(f"off range end before start: {value}")
            cur = start
            while cur <= end:
                days.add(cur)
                cur += timedelta(days=1)
        else:
            days.add(parse_ddmmyyyy(value.strip()))
    return days


def month_dates(year: int, month: int) -> list[date]:
    return [date(year, month, d) for d in range(1, calendar.monthrange(year, month)[1] + 1)]


def read_log(path: Path, year: int, month: int, ignore_terms: list[str], default_interval: int) -> dict[date, list[tuple[datetime, str, float]]]:
    grouped: dict[date, list[tuple[datetime, str, float]]] = {}
    if not path.exists():
        raise FileNotFoundError(f"Log file not found: {path}")

    ignore_lc = [x.lower() for x in ignore_terms]
    with path.open(newline="", encoding="utf-8") as f:
        reader = csv.DictReader(f)
        for row in reader:
            raw_ts = (row.get("timestamp") or "").strip()
            entry = (row.get("entry") or "").strip()
            if not raw_ts or not entry:
                continue
            if any(term in entry.lower() for term in ignore_lc):
                continue
            try:
                ts = datetime.strptime(raw_ts, "%Y-%m-%d %H:%M:%S")
            except ValueError:
                continue
            if ts.year != year or ts.month != month:
                continue
            try:
                interval = float(row.get("interval_minutes") or default_interval)
            except ValueError:
                interval = float(default_interval)
            grouped.setdefault(ts.date(), []).append((ts, entry, interval / 60.0))
    return grouped


def nearest_receivers(records: dict[date, DayRecord], source_day: date) -> list[DayRecord]:
    candidates = [r for r in records.values() if r.day != source_day and r.eligible_receiver]
    candidates.sort(key=lambda r: (abs((r.day - source_day).days), r.day))
    return candidates


def add_transfer(src: DayRecord, dst: DayRecord, hours: float, log: list[tuple[date, date, float]]) -> None:
    if hours <= 1e-9:
        return
    src.work_hours -= hours
    dst.work_hours += hours
    src.sent[dst.day] = src.sent.get(dst.day, 0.0) + hours
    dst.received[src.day] = dst.received.get(src.day, 0.0) + hours
    log.append((src.day, dst.day, hours))


def redistribute(records: dict[date, DayRecord]) -> list[tuple[date, date, float]]:
    log: list[tuple[date, date, float]] = []

    # First push hours out of weekends/manual off days entirely.
    forced_sources = [r for r in records.values() if (r.is_weekend or r.is_manual_off) and r.work_hours > 1e-9]
    for src in forced_sources:
        amount = src.work_hours
        for dst in nearest_receivers(records, src.day):
            capacity = MAX_WORK_HOURS - dst.work_hours
            moved = min(amount, capacity)
            add_transfer(src, dst, moved, log)
            amount -= moved
            if amount <= 1e-9:
                break
        if src.work_hours > 1e-9:
            src.notes.append(f"Residual {src.work_hours:.2f} h could not be redistributed")
            # Keep as zero for SAP safety, but report the loss in verification.
            src.work_hours = 0.0
        else:
            src.notes.append("Off/weekend hours redistributed out")

    # Then cap all eligible workdays at 9 h and move excess.
    over_sources = [r for r in records.values() if not r.is_weekend and not r.is_manual_off and r.work_hours > MAX_WORK_HOURS + 1e-9]
    for src in over_sources:
        amount = src.work_hours - MAX_WORK_HOURS
        src.work_hours = MAX_WORK_HOURS
        for dst in nearest_receivers(records, src.day):
            capacity = MAX_WORK_HOURS - dst.work_hours
            moved = min(amount, capacity)
            if moved <= 1e-9:
                continue
            # src is already capped, so record transfer without subtracting again from work_hours.
            dst.work_hours += moved
            src.sent[dst.day] = src.sent.get(dst.day, 0.0) + moved
            dst.received[src.day] = dst.received.get(src.day, 0.0) + moved
            log.append((src.day, dst.day, moved))
            amount -= moved
            if amount <= 1e-9:
                break
        if amount > 1e-9:
            src.notes.append(f"Residual over-cap {amount:.2f} h could not be redistributed")
        else:
            src.notes.append("Capped at 9 h; excess redistributed")

    # Notes for skipped days.
    for r in records.values():
        if r.is_weekend:
            r.notes.append("Weekend skipped")
            r.work_hours = 0.0
        elif r.is_manual_off:
            r.notes.append("Manual off skipped")
            r.work_hours = 0.0
        elif r.original_hours == 0:
            r.notes.append("Zero weekday skipped")

    return log


def deterministic_default_start(day: date) -> time:
    digest = hashlib.sha1(day.isoformat().encode()).digest()[0]
    offset_minutes = (digest % 9) - 4  # -4..+4
    dt = datetime.combine(day, time(9, 30)) + timedelta(minutes=offset_minutes)
    return dt.time().replace(second=0, microsecond=0)


def round_time(t: time, round_to_minutes: int) -> time:
    if round_to_minutes <= 1:
        return t.replace(second=0, microsecond=0)
    base = datetime.combine(date(2000, 1, 1), t.replace(second=0, microsecond=0))
    minutes = base.hour * 60 + base.minute
    rounded = int(round(minutes / round_to_minutes) * round_to_minutes)
    rounded %= 24 * 60
    return time(rounded // 60, rounded % 60)


def break_hours(work_hours: float) -> float:
    if work_hours > 9.0:
        return 1.25
    if work_hours > 6.0:
        return 0.5
    return 0.0


def fmt_hours(hours: float) -> str:
    total_minutes = int(round(hours * 60))
    return f"{total_minutes // 60:02d}:{total_minutes % 60:02d}"


def fmt_transfer_map(values: dict[date, float]) -> str:
    if not values:
        return ""
    return "; ".join(f"{d.strftime('%d.%m.%Y')} {h:.2f}h" for d, h in sorted(values.items()))


def build_workbook(records: dict[date, DayRecord], transfers: list[tuple[date, date, float]], output: Path, round_to: int) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Schedule"
    summary = wb.create_sheet("Summary")
    redist = wb.create_sheet("Redistribution log")

    header = [
        "Date", "Weekday", "Start", "End", "Work time", "Break", "Elapsed",
        "Original Recorded", "Delta", "Sent-to list", "Received-from list", "Notes"
    ]
    ws.append(header)

    fills = {
        "header": PatternFill("solid", fgColor="1F4E78"),
        "weekend": PatternFill("solid", fgColor="FFC7CE"),
        "off": PatternFill("solid", fgColor="D9EAD3"),
        "zero": PatternFill("solid", fgColor="E7E6E6"),
        "sent": PatternFill("solid", fgColor="FCE4D6"),
        "received": PatternFill("solid", fgColor="E2F0D9"),
        "defaulted": PatternFill("solid", fgColor="DDEBF7"),
    }
    thin = Side(style="thin", color="D9D9D9")

    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = fills["header"]
        c.alignment = Alignment(horizontal="center")

    for r in records.values():
        start_str = ""
        end_str = ""
        break_str = ""
        elapsed_str = ""
        work_str = ""
        if r.work_hours > 1e-9 and not r.is_weekend and not r.is_manual_off:
            if r.first_seen:
                # A popup at 09:30 means the block likely began at 09:00 if interval is 30 min.
                interval_hours = r.original_hours / max(1, len(r.entries)) if r.entries else 0.5
                start_dt = r.first_seen - timedelta(hours=interval_hours)
                start_t = round_time(start_dt.time(), round_to)
            else:
                start_t = deterministic_default_start(r.day)
                r.defaulted_start = True
                r.notes.append("Defaulted start")
            b = break_hours(r.work_hours)
            start_dt2 = datetime.combine(r.day, start_t)
            end_dt = start_dt2 + timedelta(hours=r.work_hours + b)
            start_str = start_t.strftime("%H:%M:%S")
            end_str = end_dt.time().replace(microsecond=0).strftime("%H:%M:%S")
            break_str = fmt_hours(b)
            elapsed_str = fmt_hours(r.work_hours + b)
            work_str = fmt_hours(r.work_hours)

        row = [
            r.day.strftime("%d.%m.%Y"),
            r.day.strftime("%A"),
            start_str,
            end_str,
            work_str,
            break_str,
            elapsed_str,
            fmt_hours(r.original_hours),
            fmt_hours(r.work_hours - r.original_hours),
            fmt_transfer_map(r.sent),
            fmt_transfer_map(r.received),
            "; ".join(dict.fromkeys(r.notes)),
        ]
        ws.append(row)
        excel_row = ws.max_row
        fill = None
        if r.is_weekend:
            fill = fills["weekend"]
        elif r.is_manual_off:
            fill = fills["off"]
        elif r.original_hours == 0:
            fill = fills["zero"]
        elif r.defaulted_start:
            fill = fills["defaulted"]
        elif r.received:
            fill = fills["received"]
        elif r.sent:
            fill = fills["sent"]
        if fill:
            for cell in ws[excel_row]:
                cell.fill = fill

    for row in ws.iter_rows():
        for cell in row:
            cell.border = Border(top=thin, bottom=thin, left=thin, right=thin)
            cell.alignment = Alignment(vertical="top", wrap_text=True)

    widths = [13, 13, 11, 11, 11, 10, 10, 18, 10, 28, 28, 40]
    for i, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = width
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    redist.append(["From date", "From weekday", "To date", "To weekday", "Hours", "Time"])
    for c in redist[1]:
        c.font = Font(bold=True)
    for src, dst, hours in transfers:
        redist.append([
            src.strftime("%d.%m.%Y"), src.strftime("%A"),
            dst.strftime("%d.%m.%Y"), dst.strftime("%A"),
            round(hours, 4), fmt_hours(hours),
        ])
    for col in range(1, 7):
        redist.column_dimensions[get_column_letter(col)].width = 18

    total_original = sum(r.original_hours for r in records.values())
    total_final = sum(r.work_hours for r in records.values())
    off_final = sum(r.work_hours for r in records.values() if r.is_weekend or r.is_manual_off)
    over_9_count = sum(1 for r in records.values() if r.work_hours > MAX_WORK_HOURS + 1e-9)
    workdays = sum(1 for r in records.values() if r.work_hours > 1e-9)

    summary_rows = [
        ["Parameter", "Value"],
        ["Total original recorded", fmt_hours(total_original)],
        ["Total final scheduled", fmt_hours(total_final)],
        ["Difference", fmt_hours(total_final - total_original)],
        ["Working days submitted", workdays],
        ["Manual/weekend final hours", fmt_hours(off_final)],
        ["Days still above 9h", over_9_count],
        ["Max work hours per day", MAX_WORK_HOURS],
        ["Verification", "OK" if abs(total_final - total_original) < 1e-6 and off_final < 1e-6 and over_9_count == 0 else "CHECK"],
        [],
        ["Color", "Meaning"],
        ["Red", "Weekend"],
        ["Green", "Manual off"],
        ["Grey", "Zero weekday"],
        ["Orange", "Sent hours away"],
        ["Light green", "Received redistributed hours"],
        ["Blue", "Defaulted start"],
    ]
    for row in summary_rows:
        summary.append(row)
    summary[1][0].font = Font(bold=True)
    summary[1][1].font = Font(bold=True)
    summary.column_dimensions["A"].width = 30
    summary.column_dimensions["B"].width = 50

    output.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output)


def main() -> int:
    parser = argparse.ArgumentParser(description="Create redistributed_schedule.xlsx from AutoTime popup log.")
    parser.add_argument("--month", required=True, type=parse_month, help="Month to export, YYYY-MM")
    parser.add_argument("--log", type=Path, default=Path.home() / "Documents" / "autotime_sap" / "autotime_log.csv")
    parser.add_argument("--output", type=Path, default=Path("redistributed_schedule.xlsx"))
    parser.add_argument("--interval-minutes", type=int, default=30, help="Fallback interval if old log rows lack interval_minutes")
    parser.add_argument("--round-to-minutes", type=int, default=5, help="Round start times to nearest N minutes")
    parser.add_argument("--ignore", "-i", action="append", default=[], help="Ignore entries containing this text, repeatable")
    parser.add_argument("--off", "-o", action="append", default=[], help="Manual off day/range DD.MM.YYYY or DD.MM.YYYY-DD.MM.YYYY, repeatable")
    args = parser.parse_args()

    year, month = args.month
    off_days = expand_off_ranges(args.off)
    grouped = read_log(args.log, year, month, args.ignore, args.interval_minutes)

    records: dict[date, DayRecord] = {}
    for d in month_dates(year, month):
        entries = sorted(grouped.get(d, []), key=lambda x: x[0])
        total = sum(hours for _, _, hours in entries)
        rec = DayRecord(
            day=d,
            original_hours=total,
            work_hours=total,
            first_seen=entries[0][0] if entries else None,
            entries=[entry for _, entry, _ in entries],
            is_weekend=d.weekday() >= 5,
            is_manual_off=d in off_days,
        )
        records[d] = rec

    transfers = redistribute(records)
    build_workbook(records, transfers, args.output, args.round_to_minutes)
    print(f"Wrote {args.output}")
    print(f"Open with: open {args.output}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
