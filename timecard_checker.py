"""Timecard Checker.

Reads a weekly time-punch export (one row per worker per day, with columns
Punch In 1 / Punch Out 1 / Punch In 2 / ...) and creates "<file> - Checked.xlsx"
with two new sheets:

    Checked        all original data + lunch columns + stitched shift columns
                   + Priority / Issue / Suggested Action
    Issue Summary  count per issue + how the rules work

Main ideas:
* Punches of the same worker are sorted by time and stitched into real shifts
  (a gap shorter than 3 hours = same shift), so an overnight shift that the
  system splits across two rows is checked as one shift.
* California meal-period rules are applied per shift (lunch 1 and lunch 2,
  waivers, premiums). Other states only get long-shift checks.
* Row-level checks catch data problems: missing or stray punches, AM/PM typos,
  out-of-order punches, mis-taps, hours without punches, manual edits and
  weekly totals that do not match the punches.

Usage:
    python timecard_checker.py sample_timepunches.xlsx
    python timecard_checker.py timepunches.csv --out checked.xlsx --settings settings.json
"""

from __future__ import annotations

import argparse
import csv
import json
import math
import sys
from dataclasses import dataclass, field, fields
from datetime import date, datetime, time, timedelta
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

OUT_SUFFIX = " - Checked"
HIGH, MEDIUM, REVIEW, INFO = "High", "Medium", "Review", "Info"
PRIORITIES = [HIGH, MEDIUM, REVIEW, INFO]
EXCEL_EPOCH = date(1899, 12, 30)


# =============================================================================
# Settings
# =============================================================================
@dataclass
class Settings:
    """Thresholds. Hours and minutes are converted to minutes internally."""

    source_sheet: str = "TimePunches - Agency"
    ca_location_text: str = "-US-CA-"
    meal1_required_over_hours: float = 5
    meal1_waivable_up_to_hours: float = 6
    max_work_before_first_lunch_hours: float = 5
    min_lunch_minutes: int = 30
    meal2_required_over_hours: float = 10
    meal2_waivable_up_to_hours: float = 12
    min_break_minutes: int = 10          # Out -> In shorter than this is not a lunch
    micro_punch_minutes: int = 5         # In -> Out shorter than this is a mis-tap
    short_segment_hours: float = 1
    long_segment_hours: float = 10       # one In -> Out longer than this = AM/PM typo?
    new_shift_gap_hours: float = 3       # gap of at least this starts a new shift
    weekly_amount_tolerance_minutes: int = 15

    @classmethod
    def from_json(cls, path: str | Path) -> "Settings":
        raw = json.loads(Path(path).read_text())
        known = {f.name for f in fields(cls)}
        unknown = set(raw) - known
        if unknown:
            raise ValueError(f"Unknown settings: {', '.join(sorted(unknown))}")
        return cls(**raw)

    # thresholds in minutes
    def minutes(self, hours: float) -> int:
        return int(round(hours * 60))

    @property
    def meal1_req(self) -> int: return self.minutes(self.meal1_required_over_hours)
    @property
    def meal1_waive(self) -> int: return self.minutes(self.meal1_waivable_up_to_hours)
    @property
    def max_before(self) -> int: return self.minutes(self.max_work_before_first_lunch_hours)
    @property
    def meal2_req(self) -> int: return self.minutes(self.meal2_required_over_hours)
    @property
    def meal2_waive(self) -> int: return self.minutes(self.meal2_waivable_up_to_hours)
    @property
    def short_seg(self) -> int: return self.minutes(self.short_segment_hours)
    @property
    def long_seg(self) -> int: return self.minutes(self.long_segment_hours)
    @property
    def new_shift_gap(self) -> int: return self.minutes(self.new_shift_gap_hours)


def _h(minutes: int) -> str:
    """Format a minute threshold as hours for messages: 300 -> '5h', 90 -> '1.5h'."""
    hours = minutes / 60
    return f"{hours:g}h"


# =============================================================================
# Issue catalogue (order inside a priority = display order)
# =============================================================================
@dataclass
class IssueType:
    key: str
    label: str
    priority: str
    meaning: str
    action: str


def build_catalogue(s: Settings) -> list[IssueType]:
    premium = "Confirm with the manager; if correct, pay a 1-hour meal premium."
    return [
        IssueType("LATE", f"PENALTY - Lunch after {_h(s.max_before)}", HIGH,
                  f"CA: worked more than {_h(s.max_before)} before the 1st lunch "
                  f"(shift over {_h(s.meal1_waive)}).", premium),
        IssueType("SHORTL", f"PENALTY - Lunch < {s.min_lunch_minutes} min", HIGH,
                  f"CA: 1st lunch (Out -> In) shorter than {s.min_lunch_minutes} min "
                  f"(shift over {_h(s.meal1_waive)}).", premium),
        IssueType("NOL6", f"PENALTY - No lunch, worked > {_h(s.meal1_waive)}", HIGH,
                  f"CA: no lunch on a shift over {_h(s.meal1_waive)} (cannot be waived).", premium),
        IssueType("NO2ND", f"PENALTY - No 2nd lunch, worked > {_h(s.meal2_waive)}", HIGH,
                  f"CA: a shift over {_h(s.meal2_waive)} needs a 2nd lunch (cannot be waived) "
                  "but has only one.", premium + " Also check double time."),
        IssueType("WAIVER", f"WAIVER NEEDED - Lunch 1 (shift {s.meal1_req // 60}-{_h(s.meal1_waive)})", MEDIUM,
                  f"CA: shift over {_h(s.meal1_req)} and up to {_h(s.meal1_waive)} with no lunch "
                  "(or a late/short lunch). Valid if a signed meal waiver exists.",
                  "Request the meal waiver; without it, pay a 1-hour premium."),
        IssueType("WAIVER2", f"WAIVER NEEDED - 2nd lunch (shift {s.meal2_req // 60}-{_h(s.meal2_waive)})", MEDIUM,
                  f"CA: shift over {_h(s.meal2_req)} and up to {_h(s.meal2_waive)} with only one lunch. "
                  "Valid if a 2nd-meal waiver exists (the 1st lunch was not waived).",
                  "Request the 2nd meal waiver; without it, pay a 1-hour premium."),
        IssueType("GT12", f"LONG SHIFT - Over {_h(s.meal2_waive)}", MEDIUM,
                  f"Shift over {_h(s.meal2_waive)} (has 2 lunches, or outside CA). "
                  f"CA: hours over {_h(s.meal2_waive)} are double time.",
                  "Check overtime / double time."),
        IssueType("GT10", f"LONG SHIFT - {s.meal2_req // 60} to {_h(s.meal2_waive)}", REVIEW,
                  f"Shift over {_h(s.meal2_req)} and up to {_h(s.meal2_waive)} "
                  "(has 2 lunches, or outside CA).", "Check overtime."),
        IssueType("ORPHAN", "MISSED PUNCH? - Missing or stray punch", MEDIUM,
                  "Missing Punch Out (odd number of punches), or an In/Out pair only "
                  "seconds long, hours away from the main shift.",
                  "Ask the manager for the actual In/Out times."),
        IssueType("LONGSEG", f"TYPO? - One In/Out over {_h(s.long_seg)} (check AM/PM)", MEDIUM,
                  f"One continuous In -> Out longer than {_h(s.long_seg)}, usually an AM/PM "
                  "typo or a forgotten punch.",
                  "Get the correct time from the manager and fix it before payroll."),
        IssueType("NOPUNCH", "NO PUNCHES - Amount > 0", MEDIUM,
                  "The row has no punches but the Amount column has hours.",
                  "Match this Amount with the adjacent shift row (often part of an overnight shift)."),
        IssueType("OVERLAP", "OUT OF ORDER - Punch earlier than previous punch", REVIEW,
                  "A later punch is earlier than the previous punch (duplicate or overlapping time).",
                  "Delete the duplicate punch in the time system."),
        IssueType("BADROW", "DATA ERROR - Cannot read date, time or Amount", REVIEW,
                  "A date, time or Amount on this row could not be read. The row was skipped, "
                  "so its hours are not in any shift total.",
                  "Fix the date, time or Amount in the time system and re-run the check."),
        IssueType("NOID", "MISSING ID - Employee ID is blank", REVIEW,
                  "The row has no Employee ID, so it cannot be grouped with other rows "
                  "for the same worker. It was checked on its own.",
                  "Add the Employee ID in the time system and re-run the check."),
        IssueType("EXTRA", "EXTRA PUNCHES - 3+ In/Out pairs", REVIEW,
                  "The row has Punch In 3 / Punch Out 3 or more.",
                  "Check whether the extra punches are mis-taps."),
        IssueType("MICROSEG", f"MICRO PUNCH - In to Out < {s.micro_punch_minutes} min", REVIEW,
                  "Punch In and Punch Out only seconds or minutes apart (usually a mis-tap).",
                  "Confirm it was a mis-tap; it does not count as a lunch."),
        IssueType("MICROGAP", f"MICRO BREAK - Out to In < {s.min_break_minutes} min", REVIEW,
                  f"Punched Out and back In after less than {s.min_break_minutes} min (not a real lunch).",
                  "Confirm; this gap does not count as a lunch."),
        IssueType("SHORTSEG", f"SHORT SEGMENT - In to Out under {_h(s.short_seg)}", REVIEW,
                  f"A work segment (In -> Out) from {s.micro_punch_minutes} min to under {_h(s.short_seg)}.",
                  "Check that the short segment is correct."),
        IssueType("WEEKDIFF", "AMOUNT MISMATCH - Weekly Amount differs from punches", REVIEW,
                  f"The worker's weekly Amount differs from the punch hours by more than "
                  f"{s.weekly_amount_tolerance_minutes} min. This is a worker-level check, "
                  "so it appears on every row for that worker.",
                  "Reconcile paid hours with the punches."),
        IssueType("MANUAL", "MANUAL EDIT - Has comment", REVIEW,
                  "The row has a comment (new hire, missed punch, error, ...), so hours were "
                  "entered or edited by hand.",
                  "Read the comment; confirm the hours with the manager if needed."),
        IssueType("SPLIT", "OVERNIGHT - Shift split across rows", INFO,
                  "An overnight shift split into 2 rows by the system. The real lunch sits between "
                  "the rows; Amount is usually on one row and 0 on the other.",
                  "Read by Shift ID and use the Shift ... columns."),
        IssueType("NONCA", "NON-CA LOCATION - CA meal rules skipped", INFO,
                  "The location is not in California, so CA meal-period rules are not applied.",
                  "Check that state's rules if needed."),
    ]


# =============================================================================
# Parsing
# =============================================================================
def is_blank(v) -> bool:
    return v is None or (isinstance(v, str) and v.strip() == "")


def parse_day(v) -> int:
    """Date cell -> day number (date ordinal). Accepts dates, Excel serials, m/d/yyyy, yyyy-mm-dd."""
    if isinstance(v, datetime):
        return v.date().toordinal()
    if isinstance(v, date):
        return v.toordinal()
    if is_blank(v):
        raise ValueError("Date is blank")
    if isinstance(v, (int, float)):
        return (EXCEL_EPOCH + timedelta(days=int(math.floor(v)))).toordinal()
    text = str(v).strip()
    parts = text.split("/")
    if len(parts) == 3:
        m, d, y = int(parts[0]), int(parts[1]), int(parts[2][:4])
        if y < 100:
            y += 2000
        return date(y, m, d).toordinal()
    parts = text.split("-")
    if len(parts) == 3:
        return date(int(parts[0]), int(parts[1]), int(parts[2][:2])).toordinal()
    raise ValueError(f"Cannot read date: {v!r}")


def parse_minute(v) -> int:
    """Punch cell -> minute of day (0..1439); seconds are dropped.

    Accepts "03:41:52 PM", "03:41 PM", "15:41", Excel times, datetimes and day fractions.
    """
    if isinstance(v, datetime):
        v = v.time()
    if isinstance(v, time):
        secs = v.hour * 3600 + v.minute * 60 + v.second + (1 if v.microsecond >= 500000 else 0)
        return (secs // 60) % 1440
    if isinstance(v, (int, float)):
        frac = v - math.floor(v)
        return (int(round(frac * 86400)) // 60) % 1440
    text = str(v).strip().upper()
    ampm = ""
    if text.endswith(("AM", "PM")):
        ampm, text = text[-2:], text[:-2].strip()
    parts = text.split(":")
    if len(parts) < 2:
        raise ValueError(f"Cannot read time: {v!r}")
    h, m = int(parts[0]), int(parts[1])
    if ampm:
        if not 1 <= h <= 12 or not 0 <= m <= 59:
            raise ValueError(f"Cannot read time: {v!r}")
    elif not 0 <= h <= 23 or not 0 <= m <= 59:
        raise ValueError(f"Cannot read time: {v!r}")
    if ampm == "AM" and h == 12:
        h = 0
    if ampm == "PM" and h < 12:
        h += 12
    return h * 60 + m


def to_number(v) -> float:
    if is_blank(v):
        return 0.0
    try:
        return float(v)
    except (TypeError, ValueError):
        return 0.0


# =============================================================================
# Reading
# =============================================================================
@dataclass
class Table:
    sheet_name: str
    header: list[str]
    rows: list[tuple[int, list]]   # (spreadsheet row number, values)


def read_table(path: str | Path, sheet_name: str) -> Table:
    """Read the raw export (.xlsx/.xlsm or .csv). Blank rows are skipped."""
    path = Path(path)
    if path.suffix.lower() == ".csv":
        with path.open(newline="", encoding="utf-8-sig") as f:
            data = list(csv.reader(f))
        name = sheet_name
    else:
        wb = load_workbook(path, data_only=True, read_only=True)
        if sheet_name not in wb.sheetnames:
            names = ", ".join(wb.sheetnames)
            wb.close()
            raise ValueError(f"Sheet '{sheet_name}' not found in {path.name}; "
                             f"found sheets: {names}")
        ws = wb[sheet_name]
        data = [list(r) for r in ws.iter_rows(values_only=True)]
        name = ws.title
        wb.close()
    if len(data) < 2:
        raise ValueError(f"Sheet '{name}' has no data.")

    header_raw = data[0]
    last_col = max((i + 1 for i, h in enumerate(header_raw) if not is_blank(h)), default=0)
    header = ["" if is_blank(h) else str(h).strip() for h in header_raw[:last_col]]
    rows = []
    for idx, values in enumerate(data[1:], start=2):
        values = list(values[:last_col]) + [None] * (last_col - len(values))
        if any(not is_blank(v) for v in values):
            rows.append((idx, values))
    if not rows:
        raise ValueError("No data rows found.")
    return Table(name, header, rows)


# =============================================================================
# Model
# =============================================================================
@dataclass
class Record:
    src_row: int
    values: list
    emp_idx: int
    employee_id: str
    name: str
    day: int
    n_punches: int = 0
    out_of_order: bool = False
    odd: bool = False
    segments: list[tuple[int, int]] = field(default_factory=list)  # absolute minutes
    minutes: int = 0
    amount: float = 0.0
    is_ca: bool = False
    has_comment: bool = False
    shift_ids: list[int] = field(default_factory=list)   # shifts touching this row
    start_ids: list[int] = field(default_factory=list)   # shifts starting on this row
    display_shift: int = 0
    tags: list[str] = field(default_factory=list)        # ordered by priority
    error: str = ""       # human-readable read error, e.g. "Row 12 (Dakota Lane): cannot read Date ..."


@dataclass
class Shift:
    id: int
    emp_idx: int
    start: int
    end: int
    total: int
    first_block: int
    first_break: int
    n_breaks: int
    is_ca: bool
    n_rows: int
    first_row: int
    tags: list[str]

    @property
    def is_overnight(self) -> bool:
        return self.start // 1440 != self.end // 1440


@dataclass
class CheckResult:
    table: Table
    settings: Settings
    catalogue: list[IssueType]
    records: list[Record]
    shifts: list[Shift]
    columns: dict          # name -> column index (0-based)
    pairs: list[tuple[int, int]]

    def issue(self, key: str) -> IssueType:
        return next(t for t in self.catalogue if t.key == key)

    def record_priority(self, rec: Record) -> str:
        return self.issue(rec.tags[0]).priority if rec.tags else "OK"


# =============================================================================
# Rules
# =============================================================================
def shift_tags(total: int, n_breaks: int, first_block: int, first_break: int,
               is_ca: bool, n_rows: int, s: Settings) -> list[str]:
    """Meal-period and long-shift checks for one stitched shift."""
    if total < s.micro_punch_minutes:
        return ["ORPHAN"]
    tags: list[str] = []
    if is_ca:
        if total > s.meal1_req:
            if n_breaks == 0:
                tags.append("NOL6" if total > s.meal1_waive else "WAIVER")
            else:
                bad = []
                if first_block > s.max_before:
                    bad.append("LATE")
                if first_break < s.min_lunch_minutes:
                    bad.append("SHORTL")
                if bad:
                    tags.extend(["WAIVER"] if total <= s.meal1_waive else bad)
        if total > s.meal2_waive:
            tags.append("NO2ND" if n_breaks < 2 else "GT12")
        elif total > s.meal2_req:
            tags.append("WAIVER2" if n_breaks < 2 else "GT10")
    else:
        if total > s.meal2_waive:
            tags.append("GT12")
        elif total > s.meal2_req:
            tags.append("GT10")
    if n_rows > 1:
        tags.append("SPLIT")
    return tags


def order_tags(keys: set[str], catalogue: list[IssueType]) -> list[str]:
    """Sort tags by priority, then by catalogue order."""
    return [t.key for p in PRIORITIES for t in catalogue if t.key in keys and t.priority == p]


def check(table: Table, settings: Settings | None = None) -> CheckResult:
    """Run every check on a raw table and return the full result."""
    s = settings or Settings()
    catalogue = build_catalogue(s)
    lower = [h.lower() for h in table.header]

    def col(name: str) -> int:
        try:
            return lower.index(name.lower())
        except ValueError:
            return -1

    required = ["Employee ID", "Full Name", "Date", "Amount", "Location Name", "Punch In 1", "Punch Out 1"]
    missing = [c for c in required if col(c) < 0]
    if missing:
        raise ValueError(f"Sheet '{table.sheet_name}' is missing columns: {', '.join(missing)}")
    columns = {c: col(c) for c in ["Employee ID", "Full Name", "Date", "Amount", "Location Name"]}

    pairs = []
    while col(f"Punch In {len(pairs) + 1}") >= 0 and col(f"Punch Out {len(pairs) + 1}") >= 0:
        n = len(pairs) + 1
        pairs.append((col(f"Punch In {n}"), col(f"Punch Out {n}")))
    comment_cols = [i for i, h in enumerate(lower) if h.startswith("comment")]

    # ---- records ----
    # One bad cell must not abort the whole weekly run: a row whose date or
    # time cannot be read is skipped and flagged (see BADROW) instead of
    # raising. Its hours are not in any shift total.
    emp_index: dict[str, int] = {}
    blank_workers = 0
    records: list[Record] = []
    for src_row, v in table.rows:
        emp_id = "" if v[columns["Employee ID"]] is None else str(v[columns["Employee ID"]])
        name = "" if v[columns["Full Name"]] is None else str(v[columns["Full Name"]])
        who = name or emp_id or f"row {src_row}"
        if emp_id.strip():
            emp_idx = emp_index.setdefault(emp_id, len(emp_index) + 1)
        else:
            # A blank Employee ID must not merge different workers into one
            # phantom shift: every ID-less row is its own worker.
            blank_workers += 1
            emp_idx = 1_000_000 + blank_workers
        location = "" if v[columns["Location Name"]] is None else str(v[columns["Location Name"]])
        has_comment = any(not is_blank(v[c]) for c in comment_cols)

        try:
            day = parse_day(v[columns["Date"]])
        except ValueError as exc:
            rec = Record(src_row, v, emp_idx, emp_id, name, 0, is_ca=False,
                         has_comment=has_comment,
                         error=f"Row {src_row} ({who}): cannot read Date "
                               f"{v[columns['Date']]!r} - {exc}")
            rec.is_ca = s.ca_location_text.lower() in location.lower()
            records.append(rec)
            continue

        rec = Record(src_row, v, emp_idx, emp_id, name, day)
        rec.is_ca = s.ca_location_text.lower() in location.lower()
        rec.has_comment = has_comment

        try:
            points: list[int] = []
            cur = 0
            for c_in, c_out in pairs:
                for c in (c_in, c_out):
                    if is_blank(v[c]):
                        continue
                    try:
                        minute = parse_minute(v[c])
                    except ValueError as exc:
                        raise ValueError(
                            f"Row {src_row} ({who}): cannot read "
                            f"{table.header[c]} {v[c]!r} - {exc}") from exc
                    x = rec.day * 1440 + minute
                    if points and x < cur:
                        # Roll over to the next day only when the earlier punch
                        # is plausibly after midnight: an AM punch after a
                        # late-evening punch. Anything else is out of order
                        # (usually an AM/PM typo), not a next-day punch.
                        prev_clock, new_clock = cur % 1440, x % 1440
                        if new_clock < 12 * 60 and prev_clock >= 17 * 60:
                            while x < cur:
                                x += 1440
                        else:
                            rec.out_of_order = True
                    points.append(x)
                    if len(points) == 1 or x > cur:
                        cur = x
        except ValueError as exc:
            rec.day = 0
            rec.error = str(exc)
            records.append(rec)
            continue

        rec.n_punches = len(points)
        rec.odd = len(points) % 2 == 1
        # A reversed In/Out pair (Out earlier than In) is corrupt data, not a
        # negative shift: exclude it from totals and flag it out of order.
        # A zero-length pair is kept, so it is still flagged as a micro punch.
        rec.segments = [(points[2 * k], points[2 * k + 1])
                        for k in range(len(points) // 2)
                        if points[2 * k + 1] >= points[2 * k]]
        if len(rec.segments) < len(points) // 2:
            rec.out_of_order = True
        rec.minutes = sum(e - b for b, e in rec.segments)
        amount_cell = v[columns["Amount"]]
        if is_blank(amount_cell):
            rec.amount = 0.0
        else:
            try:
                rec.amount = float(amount_cell)
            except (TypeError, ValueError):
                rec.amount = 0.0
                rec.error = (f"Row {src_row} ({who}): cannot read Amount "
                             f"{amount_cell!r} - not a number")
        records.append(rec)

    # ---- stitch segments into shifts ----
    segs = [(r.emp_idx, b, e, i) for i, r in enumerate(records) for b, e in r.segments]
    segs.sort(key=lambda t: (t[0], t[1], t[2]))
    groups: list[list[tuple]] = []
    for k, seg in enumerate(segs):
        if k == 0 or seg[0] != segs[k - 1][0] or seg[1] - segs[k - 1][2] >= s.new_shift_gap:
            groups.append([])
        groups[-1].append(seg)

    shifts: list[Shift] = []
    for sid, grp in enumerate(groups, start=1):
        work = grp[0][2] - grp[0][1]
        block_end = grp[0][2]
        total = n_breaks = 0
        first_block = first_break = -1
        for _, a, b, _ in grp[1:]:
            if a - block_end < s.min_break_minutes:      # mis-tap: same work block
                a = max(a, block_end)
                if b > a:
                    work += b - a
                    block_end = b
            else:                                         # real break
                total += work
                if n_breaks == 0:
                    first_block, first_break = work, a - block_end
                n_breaks += 1
                work, block_end = b - a, b
        total += work
        if n_breaks == 0:
            first_block = work

        rows_in_shift: list[int] = []
        for *_, i in grp:
            if i not in rows_in_shift:
                rows_in_shift.append(i)
                records[i].shift_ids.append(sid)
        first_row = grp[0][3]
        records[first_row].start_ids.append(sid)
        is_ca = records[min(rows_in_shift)].is_ca
        shifts.append(Shift(sid, grp[0][0], grp[0][1], grp[-1][2], total, first_block, first_break,
                            n_breaks, is_ca, len(rows_in_shift), first_row,
                            shift_tags(total, n_breaks, first_block, first_break, is_ca,
                                       len(rows_in_shift), s)))

    # ---- weekly totals per worker ----
    week_amount: dict[int, float] = {}
    week_minutes: dict[int, int] = {}
    for r in records:
        if r.error and r.day == 0:
            continue  # a skipped row's Amount is not in any shift total either
        week_amount[r.emp_idx] = week_amount.get(r.emp_idx, 0.0) + r.amount
        week_minutes[r.emp_idx] = week_minutes.get(r.emp_idx, 0) + r.minutes

    # ---- row tags ----
    for r in records:
        if r.error and r.day == 0:
            # Skipped row: its date or time could not be read. Flag it and
            # move on; it has no shift, so no other tag applies.
            keys: set[str] = {"BADROW"}
            if not r.employee_id.strip():
                keys.add("NOID")
            r.tags = order_tags(keys, catalogue)
            continue
        keys = set()
        if not r.employee_id.strip():
            keys.add("NOID")
        if r.error:
            keys.add("BADROW")
        if r.start_ids:
            r.display_shift = r.start_ids[-1]
            for sid in r.start_ids:
                keys.update(shifts[sid - 1].tags)
        elif r.shift_ids:
            r.display_shift = r.shift_ids[-1]
            keys.update(shifts[r.display_shift - 1].tags)
        if r.out_of_order:
            keys.add("OVERLAP")
        if r.odd:
            keys.add("ORPHAN")
        if r.n_punches == 0 and r.amount > 0:
            keys.add("NOPUNCH")
        if r.n_punches > 4:
            keys.add("EXTRA")
        for k, (b, e) in enumerate(r.segments):
            length = e - b
            if length > s.long_seg:
                keys.add("LONGSEG")
            if length < s.micro_punch_minutes:
                keys.add("MICROSEG")
            elif length < s.short_seg:
                keys.add("SHORTSEG")
            if k + 1 < len(r.segments) and 0 <= r.segments[k + 1][0] - e < s.min_break_minutes:
                keys.add("MICROGAP")
        if abs(week_amount[r.emp_idx] * 60 - week_minutes[r.emp_idx]) > s.weekly_amount_tolerance_minutes:
            keys.add("WEEKDIFF")
        if r.has_comment:
            keys.add("MANUAL")
        if not r.is_ca:
            keys.add("NONCA")
        r.tags = order_tags(keys, catalogue)

    return CheckResult(table, s, catalogue, records, shifts, columns, pairs)


# =============================================================================
# Excel output
# =============================================================================
FONT = Font(name="Arial", size=10)
PRI_COLOR = {HIGH: "F8CBAD", MEDIUM: "FCE4D6", REVIEW: "FFF2CC", INFO: "DDEBF7"}
PRI_ROW_COLOR = {HIGH: "FBE5DC", MEDIUM: "FEF3EC", REVIEW: "FFFAE6"}
RED, YELLOW = "FF9999", "FFE699"
GRID = Side(style="thin", color="D9D9D9")

NOTES = {
    "Before lunch": "Punch Out 1 - Punch In 1 (per row). Blank when Punch Out is "
                    "earlier than Punch In (out-of-order punch), so the formula never "
                    "wraps to ~24h. Red = over the max work before lunch.",
    "During lunch": "Punch In 2 - Punch Out 1 (per row). Blank when Punch In 2 is "
                    "earlier than Punch Out 1. Red = shorter than the minimum lunch; "
                    "yellow = over 3h (usually a row holding 2 shifts).",
    "Shift ID": "Punches of one worker are joined by time into real shifts (gap under the new-shift "
                "threshold = same shift). An overnight shift split over 2 rows has one Shift ID.",
    "Shift Total Hours (from punches)": "Total hours of the whole shift, from punches (not the Amount column).",
    "Shift Work Before 1st Lunch": "Work before the 1st lunch of the shift (mis-tap breaks ignored).",
    "Shift 1st Lunch Length": "Length of the 1st lunch of the shift, even when it sits between 2 rows.",
    "Row Hours (from punches)": "Hours from the punches on this row only, to compare with Amount.",
    "Priority": "High = likely premium; Medium = action needed (waiver, missing punch...); "
                "Review = unusual, take a look; Info = for information.",
}


def _fill(color: str) -> PatternFill:
    return PatternFill("solid", start_color=color, end_color=color)


def _note(cell, text: str) -> None:
    c = Comment(text, "Timecard Checker")
    c.width, c.height = 260, 90
    cell.comment = c


def _abs_datetime(minutes: int) -> datetime:
    day, minute = divmod(minutes, 1440)
    return datetime.combine(date.fromordinal(day), time(minute // 60, minute % 60))


def default_output_path(src: Path) -> Path:
    stem = src.stem
    if stem.lower().endswith(OUT_SUFFIX.lower()):
        stem = stem[: -len(OUT_SUFFIX)]
    out = src.with_name(f"{stem}{OUT_SUFFIX}.xlsx")
    if out.resolve() == src.resolve():
        out = src.with_name(f"{stem}{OUT_SUFFIX} {datetime.now():%H%M%S}.xlsx")
    return out


def write_checked_sheet(ws, res: CheckResult) -> dict:
    """Write the 'Checked' sheet and return the output column positions (1-based)."""
    t, s, cat = res.table, res.settings, res.catalogue
    hdr = t.header
    punch_cols = {c for pair in res.pairs for c in pair}
    date_c, amount_c = res.columns["Date"], res.columns["Amount"]

    # ---- layout: original columns, with lunch columns inserted ----
    layout: list[tuple[str, int | None]] = []     # (header, source column or None)
    src_to_out: dict[int, int] = {}
    for c, h in enumerate(hdr):
        layout.append((h, c))
        src_to_out[c] = len(layout)
        if h == "Punch Out 1":
            layout.append(("Before lunch", None))
        if h == "Punch In 2":
            layout.append(("During lunch", None))
    last_orig = len(layout)
    if "During lunch" not in [h for h, _ in layout]:
        layout.append(("During lunch", None))
    new_cols = ["Shift ID", "Shift Type", "Shift Start", "Shift End", "Shift Total Hours (from punches)",
                "Shift Work Before 1st Lunch", "Shift 1st Lunch Length", "Row Hours (from punches)",
                "Priority", "Issue", "Suggested Action", "Orig Row #"]
    layout += [(h, None) for h in new_cols]
    pos = {h: i + 1 for i, (h, src) in enumerate(layout) if src is None}
    n_out = len(layout)

    # ---- order: name, employee, first punch ----
    def sort_key(r: Record):
        first = r.segments[0][0] if r.segments else r.day * 1440
        return (r.name.lower(), r.employee_id, first)

    ordered = sorted(res.records, key=sort_key)
    last_row = len(ordered) + 1

    # ---- header ----
    for c, (h, src) in enumerate(layout, start=1):
        cell = ws.cell(1, c, h)
        cell.font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
        cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        cell.fill = _fill("1F4E78" if src is None else "404040")
    ws.row_dimensions[1].height = 42

    col_letter = {k: get_column_letter(v) for k, v in pos.items()}
    p_in = [get_column_letter(src_to_out[a]) for a, _ in res.pairs]
    p_out = [get_column_letter(src_to_out[b]) for _, b in res.pairs]

    for n, r in enumerate(ordered, start=2):
        # original values (punches as times, date as date)
        for c, (h, src) in enumerate(layout, start=1):
            if src is None:
                continue
            v = r.values[src]
            if src in punch_cols and not is_blank(v):
                try:
                    m = parse_minute(v)
                except ValueError:
                    pass  # unreadable punch: keep the original text visible
                else:
                    v = time(m // 60, m % 60)
            elif src == date_c and not is_blank(v):
                # A skipped row (day 0) keeps its original date text, so the
                # bad value stays visible instead of crashing the writer.
                v = date.fromordinal(r.day) if r.day > 0 else v
            elif src == amount_c and not is_blank(v):
                try:
                    v = float(v)
                except (TypeError, ValueError):
                    pass
            ws.cell(n, c, v)

        # Formulas: identical on every row, so users can audit them. A
        # difference that is negative (Out earlier than In) returns blank
        # instead of wrapping to ~24h the way MOD(...,1) would, so the
        # formula columns never contradict the code's own numbers.
        ws.cell(n, pos["Before lunch"],
                f'=IF(OR({p_in[0]}{n}="",{p_out[0]}{n}=""),"",IF({p_out[0]}{n}<{p_in[0]}{n},"",{p_out[0]}{n}-{p_in[0]}{n}))')
        if len(res.pairs) >= 2:
            ws.cell(n, pos["During lunch"],
                    f'=IF(OR({p_out[0]}{n}="",{p_in[1]}{n}=""),"",IF({p_in[1]}{n}<{p_out[0]}{n},"",{p_in[1]}{n}-{p_out[0]}{n}))')
        terms = "+".join(f'IF(OR({a}{n}="",{b}{n}=""),0,IF({b}{n}<{a}{n},0,{b}{n}-{a}{n}))' for a, b in zip(p_in, p_out))
        ws.cell(n, pos["Row Hours (from punches)"], f"=ROUND(24*({terms}),4)")

        # shift columns
        if r.display_shift:
            sh = res.shifts[r.display_shift - 1]
            ws.cell(n, pos["Shift ID"], sh.id)
            ws.cell(n, pos["Shift Type"], "Overnight" if sh.is_overnight else "Day")
            ws.cell(n, pos["Shift Start"], _abs_datetime(sh.start))
            ws.cell(n, pos["Shift End"], _abs_datetime(sh.end))
            ws.cell(n, pos["Shift Total Hours (from punches)"], round(sh.total / 60, 4))
            if sh.n_breaks > 0:
                ws.cell(n, pos["Shift Work Before 1st Lunch"], sh.first_block / 1440)
                ws.cell(n, pos["Shift 1st Lunch Length"], sh.first_break / 1440)
            else:
                ws.cell(n, pos["Shift Work Before 1st Lunch"], "No lunch")
        ws.cell(n, pos["Orig Row #"], r.src_row)

        # issues
        pri = res.record_priority(r)
        ws.cell(n, pos["Priority"], pri)
        if r.tags:
            issue_text = " | ".join(res.issue(k).label for k in r.tags)
            if r.error:
                issue_text += f" - {r.error}"
            ws.cell(n, pos["Issue"], issue_text)
            ws.cell(n, pos["Suggested Action"], res.issue(r.tags[0]).action)

        # fonts, borders, number formats
        for c in range(1, n_out + 1):
            cell = ws.cell(n, c)
            cell.font = FONT
            cell.border = Border(bottom=GRID)
        for c in p_in + p_out:
            ws[f"{c}{n}"].number_format = "hh:mm AM/PM"
        ws.cell(n, src_to_out[date_c] + 0).number_format = "mm/dd/yyyy"
        for h in ("Before lunch", "During lunch", "Shift Work Before 1st Lunch", "Shift 1st Lunch Length"):
            ws.cell(n, pos[h]).number_format = "[h]:mm"
        for h in ("Shift Start", "Shift End"):
            ws.cell(n, pos[h]).number_format = "mm/dd hh:mm AM/PM"
        for h in ("Shift Total Hours (from punches)", "Row Hours (from punches)"):
            ws.cell(n, pos[h]).number_format = "0.00"

        # colors
        if r.tags:
            if pri in PRI_ROW_COLOR:
                for c in range(1, last_orig + 1):
                    ws.cell(n, c).fill = _fill(PRI_ROW_COLOR[pri])
            ws.cell(n, pos["Priority"]).fill = _fill(PRI_COLOR[pri])
            ws.cell(n, pos["Issue"]).fill = _fill(PRI_COLOR[pri])
            if pri == HIGH:
                ws.cell(n, pos["Issue"]).font = Font(name="Arial", size=10, bold=True)
        if r.display_shift:
            sh = res.shifts[r.display_shift - 1]
            if "LATE" in sh.tags:
                ws.cell(n, pos["Shift Work Before 1st Lunch"]).fill = _fill(RED)
            if "SHORTL" in sh.tags:
                ws.cell(n, pos["Shift 1st Lunch Length"]).fill = _fill(RED)
            if {"NO2ND", "GT12", "WAIVER2", "GT10"} & set(sh.tags):
                ws.cell(n, pos["Shift Total Hours (from punches)"]).fill = _fill(RED if sh.total > 720 else YELLOW)
            others = [i for i in r.shift_ids if i != sh.id]
            if others:
                _note(ws.cell(n, pos["Shift ID"]),
                      f"This row holds 2 shifts: the first punches are the end of Shift {others[0]} "
                      f"(the overnight shift on the row above). Shift and Issue columns on this row "
                      f"belong to Shift {sh.id}.")

    # ---- conditional formatting on the per-row lunch columns ----
    b, d = col_letter["Before lunch"], col_letter["During lunch"]
    ws.conditional_formatting.add(f"{b}2:{b}{last_row}", FormulaRule(
        formula=[f"AND(ISNUMBER({b}2),ROUND({b}2*1440,0)>{s.max_before})"], fill=_fill(RED)))
    ws.conditional_formatting.add(f"{d}2:{d}{last_row}", FormulaRule(
        formula=[f"AND(ISNUMBER({d}2),ROUND({d}2*1440,0)<{s.min_lunch_minutes})"], fill=_fill(RED)))
    ws.conditional_formatting.add(f"{d}2:{d}{last_row}", FormulaRule(
        formula=[f"AND(ISNUMBER({d}2),{d}2>3/24)"], fill=_fill(YELLOW)))

    # ---- widths, notes, filter, freeze ----
    for c in range(1, n_out + 1):
        ws.column_dimensions[get_column_letter(c)].width = 12
    widths = {"Full Name": 22, "Location Name": 30, "Worker's Manager": 20}
    for h, w in widths.items():
        if h in hdr:
            ws.column_dimensions[get_column_letter(src_to_out[hdr.index(h)])].width = w
    for h, w in {"Shift Start": 16, "Shift End": 16, "Priority": 9, "Issue": 60,
                 "Suggested Action": 48, "Orig Row #": 8}.items():
        ws.column_dimensions[col_letter[h]].width = w
    for h, text in NOTES.items():
        _note(ws.cell(1, pos[h]), text)
    ws.auto_filter.ref = f"A1:{get_column_letter(n_out)}{last_row}"
    ws.freeze_panes = f"{get_column_letter(src_to_out[date_c])}2"
    return {"pos": pos, "last_row": last_row}


def summary_counts(res: CheckResult) -> dict:
    """Rows and distinct shifts per issue, and rows per priority."""
    rows = {t.key: 0 for t in res.catalogue}
    shifts = {t.key: set() for t in res.catalogue}
    by_priority = {p: 0 for p in PRIORITIES + ["OK"]}
    for i, r in enumerate(res.records):
        by_priority[res.record_priority(r)] += 1
        key = f"S{r.display_shift}" if r.display_shift else f"R{i}"
        for k in r.tags:
            rows[k] += 1
            shifts[k].add(key)
    return {"rows": rows, "shifts": {k: len(v) for k, v in shifts.items()}, "priority": by_priority}


def summary_notes(s: Settings) -> list[str]:
    return [
        f"Shift: punches of one worker are sorted by time; a gap under {_h(s.new_shift_gap)} = same shift. "
        "An overnight shift split over 2 rows (e.g. 9:59 PM-2:30 AM and 3:00 AM-6:30 AM) is joined, "
        "so the lunch between the rows is measured correctly.",
        "Past midnight: an AM punch after a PM punch is read as the next day.",
        "Total hours are calculated from punches ('Shift Total Hours'), not from Amount, because the "
        "Amount of an overnight shift usually sits on one row.",
        f"Lunch: an Out -> In gap of at least {s.min_break_minutes} min counts as a lunch. Shorter gaps "
        "(mis-taps) are ignored and tagged MICRO BREAK.",
        "Minutes only: seconds are dropped from every punch (11:14:52 -> 11:14). The raw sheet keeps them.",
        f"Lunch 1 (CA): a shift over {_h(s.meal1_req)} needs a lunch of at least {s.min_lunch_minutes} min "
        f"that starts before {_h(s.max_before)} of work. Shifts up to {_h(s.meal1_req)} need no lunch.",
        f"A shift over {_h(s.meal1_req)} and up to {_h(s.meal1_waive)} without a proper lunch is fine with "
        f"a signed meal waiver -> WAIVER NEEDED. Over {_h(s.meal1_waive)}: cannot be waived -> PENALTY.",
        f"Lunch 2 (CA): over {_h(s.meal2_req)} and up to {_h(s.meal2_waive)} with only one lunch -> 2nd meal "
        f"waiver needed. Over {_h(s.meal2_waive)} with only one lunch -> PENALTY.",
        "Premium = 1 extra hour of pay at the regular rate for the day of the meal-period violation.",
        "Long-shift checks apply to every location; meal-period rules apply only to California locations "
        f"(Location Name contains '{s.ca_location_text}').",
        "Priority colors: High (red) = premium likely; Medium (orange) = action needed; "
        "Review (yellow) = unusual; Info (blue) = for information.",
        "'Before lunch' / 'During lunch' are per-row formulas. For a shift split over 2 rows, use the "
        "'Shift ...' columns to decide.",
    ]


def write_summary_sheet(ws, res: CheckResult, source_name: str) -> None:
    counts = summary_counts(res)
    valid_days = [r.day for r in res.records if r.day > 0]
    max_day = max(valid_days) if valid_days else date.today().toordinal()
    last = date.fromordinal(max_day)
    week_end = last + timedelta(days=(6 - last.weekday()) % 7)    # next Sunday

    ws["A1"] = f"Timecard Check - Week Ending {week_end:%m/%d/%Y}"
    ws["A1"].font = Font(name="Arial", size=14, bold=True)
    ws["A2"] = (f"Created {datetime.now():%m/%d/%Y %I:%M %p} from: {source_name}. "
                "# Rows = rows tagged with the issue; # Shifts = distinct Shift IDs with the issue.")
    ws["A2"].font = Font(name="Arial", size=9, italic=True, color="595959")

    for c, h in enumerate(["Issue", "Priority", "# Rows", "# Shifts", "Meaning", "Suggested action"], start=1):
        cell = ws.cell(4, c, h)
        cell.font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
        cell.fill = _fill("1F4E78")
        cell.alignment = Alignment(wrap_text=True, vertical="center")

    r = 5
    for t in res.catalogue:
        values = [t.label, t.priority, counts["rows"][t.key], counts["shifts"][t.key], t.meaning, t.action]
        for c, v in enumerate(values, start=1):
            cell = ws.cell(r, c, v)
            cell.font = Font(name="Arial", size=10, bold=(c == 1))
            cell.alignment = Alignment(vertical="top", wrap_text=c in (1, 5, 6),
                                       horizontal="center" if c in (2, 3, 4) else None)
        ws.cell(r, 2).fill = _fill(PRI_COLOR[t.priority])
        r += 1

    r += 1
    ws.cell(r, 1, "Overview").font = Font(name="Arial", size=11, bold=True)
    r += 1
    for p in PRIORITIES + ["OK"]:
        ws.cell(r, 1, f"Priority = {p}").font = FONT
        if p in PRI_COLOR:
            ws.cell(r, 2, p).fill = _fill(PRI_COLOR[p])
            ws.cell(r, 2).font = FONT
        ws.cell(r, 3, counts["priority"][p]).alignment = Alignment(horizontal="center")
        r += 1
    ws.cell(r, 1, "Total rows").font = Font(name="Arial", size=10, bold=True)
    ws.cell(r, 3, len(res.records)).font = Font(name="Arial", size=10, bold=True)
    ws.cell(r, 3).alignment = Alignment(horizontal="center")
    r += 2

    ws.cell(r, 1, "How to read & thresholds in use").font = Font(name="Arial", size=11, bold=True)
    r += 1
    for note in summary_notes(res.settings):
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
        cell = ws.cell(r, 1, f"• {note}")
        cell.font = FONT
        cell.alignment = Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[r].height = 30
        r += 1

    for col, w in zip("ABCDEF", [44, 10, 9, 9, 60, 55]):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A5"


def run(input_path: str | Path, output_path: str | Path | None = None,
        settings: Settings | None = None) -> tuple[Path, CheckResult]:
    """Check a time-punch file and save '<file> - Checked.xlsx'. The input file is not changed."""
    src = Path(input_path)
    s = settings or Settings()
    out = Path(output_path) if output_path else default_output_path(src)
    if out.resolve() == src.resolve():
        raise ValueError(f"Output path must be different from the input file: {src}")
    table = read_table(src, s.source_sheet)
    res = check(table, s)

    if src.suffix.lower() == ".csv":
        wb = Workbook()
        raw = wb.active
        raw.title = table.sheet_name[:31]
        raw.append(table.header)
        for _, values in table.rows:
            raw.append(values)
    else:
        wb = load_workbook(src)
        raw = wb[table.sheet_name]
    for name in ("Checked", "Issue Summary"):
        if name in wb.sheetnames:
            del wb[name]
    idx = wb.sheetnames.index(raw.title)
    checked = wb.create_sheet("Checked", idx + 1)
    write_checked_sheet(checked, res)
    write_summary_sheet(wb.create_sheet("Issue Summary", idx + 2), res, src.name)
    wb.active = wb.sheetnames.index("Checked")
    for sheet in wb.worksheets:
        sheet.sheet_view.tabSelected = sheet.title == "Checked"
    wb.save(out)
    return out, res


def main() -> None:
    parser = argparse.ArgumentParser(description="Check a weekly time-punch export for meal-period and punch issues.")
    parser.add_argument("input", help="Time-punch file (.xlsx or .csv)")
    parser.add_argument("--out", help="Output .xlsx path (default: '<input> - Checked.xlsx')")
    parser.add_argument("--settings", help="JSON file with threshold overrides")
    args = parser.parse_args()

    try:
        settings = Settings.from_json(args.settings) if args.settings else Settings()
        out, res = run(args.input, args.out, settings)
    except (ValueError, FileNotFoundError, OSError) as exc:
        print(f"Error: {exc}", file=sys.stderr)
        raise SystemExit(1)
    counts = summary_counts(res)
    print(f"Checked {len(res.records)} rows, {len(res.shifts)} shifts.")
    for p in PRIORITIES + ["OK"]:
        print(f"  {p:<7} {counts['priority'][p]:>4} rows")
    print(f"Saved: {out}")


if __name__ == "__main__":
    main()
