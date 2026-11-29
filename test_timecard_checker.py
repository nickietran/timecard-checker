"""Unit tests for timecard_checker.py. Run with: pytest"""

from datetime import date, datetime, time
from pathlib import Path

import pytest
from openpyxl import load_workbook

import timecard_checker as tc

HERE = Path(__file__).parent
HEADER = ["Employee ID", "Full Name", "Location Name", "Date",
          "Punch In 1", "Punch Out 1", "Punch In 2", "Punch Out 2", "Punch In 3", "Punch Out 3",
          "Amount", "Comments"]
CA, WA = "Site-US-CA-San Jose", "Site-US-WA-Seattle"


def make_row(punches, amount=None, day="11/16/2026", emp="001", loc=CA, comment=""):
    punches = list(punches) + [""] * (6 - len(punches))
    return ["E" + emp, f"Worker {emp}", loc, day, *punches, amount, comment]


def run_rows(*rows, settings=None):
    rows = [list(r) for r in rows]
    # default Amount = punch hours, so the weekly check stays quiet unless a test wants it
    if any(r[10] is None for r in rows):
        base = tc.check(tc.Table("T", HEADER, [(i + 2, [*r[:10], 0, r[11]]) for i, r in enumerate(rows)]))
        for r, rec in zip(rows, base.records):
            if r[10] is None:
                r[10] = rec.minutes / 60
    table = tc.Table("T", HEADER, [(i + 2, r) for i, r in enumerate(rows)])
    return tc.check(table, settings)


def tags(*rows, **kw):
    return [r.tags for r in run_rows(*rows, **kw).records]


# --- Parsing ------------------------------------------------------------------

@pytest.mark.parametrize("value, expected", [
    ("03:41:52 PM", 15 * 60 + 41),
    ("03:41 PM", 15 * 60 + 41),
    ("12:05 AM", 5),
    ("12:05 PM", 12 * 60 + 5),
    ("15:41", 15 * 60 + 41),
    (time(11, 14, 52), 11 * 60 + 14),
    (datetime(2026, 11, 16, 7, 30), 7 * 60 + 30),
    (0.5, 12 * 60),
])
def test_parse_minute(value, expected):
    assert tc.parse_minute(value) == expected


@pytest.mark.parametrize("value", ["11/16/2026", "11/16/26", "2026-11-16", date(2026, 11, 16),
                                   datetime(2026, 11, 16, 0, 0), 46342])
def test_parse_day(value):
    assert tc.parse_day(value) == date(2026, 11, 16).toordinal()


def test_bad_time_raises():
    with pytest.raises(ValueError):
        tc.parse_minute("noon")


def test_missing_column_raises():
    table = tc.Table("T", ["Employee ID", "Date"], [(2, ["E1", "11/16/2026"])])
    with pytest.raises(ValueError, match="Full Name"):
        tc.check(table)


# --- Shift stitching ----------------------------------------------------------

def test_overnight_shift_split_over_two_rows_is_one_shift():
    res = run_rows(make_row(["09:59 PM", "02:30 AM"], 8.0, day="11/16/2026"),
                   make_row(["03:00 AM", "06:30 AM"], 0, day="11/17/2026"))
    a, b = res.records
    assert a.display_shift == b.display_shift == 1
    sh = res.shifts[0]
    assert (sh.total, sh.first_block, sh.first_break, sh.n_breaks) == (481, 271, 30, 1)
    assert sh.is_overnight
    assert a.tags == b.tags == ["SPLIT"]


def test_gap_of_three_hours_starts_a_new_shift():
    res = run_rows(make_row(["08:00 AM", "10:00 AM", "01:00 PM", "03:00 PM"]))
    assert len(res.shifts) == 2


def test_micro_break_does_not_count_as_lunch():
    res = run_rows(make_row(["08:00 AM", "12:00 PM", "12:05 PM", "03:00 PM"]))
    sh = res.shifts[0]
    assert sh.n_breaks == 0 and sh.total == 415
    assert res.records[0].tags == ["NOL6", "MICROGAP"]


# --- California meal-period rules ---------------------------------------------

def test_compliant_shift_is_ok():
    assert tags(make_row(["08:00 AM", "12:00 PM", "12:30 PM", "04:30 PM"])) == [[]]


def test_short_shift_needs_no_lunch():
    assert tags(make_row(["10:00 AM", "03:00 PM"])) == [[]]          # exactly 5h


def test_late_lunch():
    assert tags(make_row(["07:00 AM", "12:30 PM", "01:00 PM", "03:30 PM"])) == [["LATE"]]


def test_short_lunch():
    assert tags(make_row(["09:00 AM", "01:00 PM", "01:20 PM", "05:30 PM"])) == [["SHORTL"]]


def test_late_and_short_lunch_both_flagged():
    assert tags(make_row(["07:00 AM", "12:30 PM", "12:45 PM", "04:00 PM"])) == [["LATE", "SHORTL"]]


def test_no_lunch_over_six_hours():
    assert tags(make_row(["08:00 AM", "02:30 PM"])) == [["NOL6"]]


def test_no_lunch_between_five_and_six_hours_needs_waiver():
    assert tags(make_row(["09:00 AM", "02:30 PM"])) == [["WAIVER"]]


def test_late_lunch_on_short_shift_needs_waiver_not_penalty():
    result = tags(make_row(["08:00 AM", "01:15 PM", "01:45 PM", "02:15 PM"]))[0]
    assert "WAIVER" in result and "LATE" not in result


def test_one_lunch_between_ten_and_twelve_hours_needs_second_waiver():
    assert tags(make_row(["06:00 AM", "10:30 AM", "11:00 AM", "05:30 PM"])) == [["WAIVER2"]]


def test_one_lunch_over_twelve_hours_is_penalty():
    assert tags(make_row(["05:00 AM", "09:30 AM", "10:00 AM", "06:30 PM"])) == [["NO2ND"]]


def test_two_lunches_long_shift_is_flagged_for_overtime():
    assert tags(make_row(["06:00 AM", "10:00 AM", "10:30 AM", "02:30 PM", "03:00 PM", "06:00 PM"])) \
        == [["GT10", "EXTRA"]]


def test_non_california_skips_meal_rules():
    assert tags(make_row(["07:00 AM", "07:30 PM"], loc=WA)) == [["GT12", "LONGSEG", "NONCA"]]


# --- Row-level data checks ----------------------------------------------------

def test_missing_punch_out():
    assert tags(make_row(["08:00 AM"], 0)) == [["ORPHAN"]]


def test_out_of_order_punch():
    assert "OVERLAP" in tags(make_row(["08:00 AM", "12:00 PM", "11:50 AM", "04:30 PM"]))[0]


def test_hours_without_punches():
    assert tags(make_row([], 8.0)) == [["NOPUNCH", "WEEKDIFF"]]


def test_micro_punch_and_short_segment():
    assert "MICROSEG" in tags(make_row(["08:00 AM", "08:02 AM", "08:30 AM", "12:00 PM"]))[0]
    assert tags(make_row(["09:00 AM", "09:40 AM"])) == [["SHORTSEG"]]


def test_weekly_amount_mismatch():
    assert tags(make_row(["08:00 AM", "12:00 PM", "12:30 PM", "04:30 PM"], 9.0)) == [["WEEKDIFF"]]


def test_weekly_amount_within_tolerance():
    assert tags(make_row(["08:00 AM", "12:00 PM", "12:30 PM", "04:30 PM"], 8.2)) == [[]]


def test_comment_means_manual_edit():
    assert tags(make_row(["08:00 AM", "12:00 PM", "12:30 PM", "04:30 PM"], comment="Missed punch")) == [["MANUAL"]]


def test_tags_sorted_by_priority():
    rec = run_rows(make_row(["08:00 AM", "02:30 PM"], 8.0, comment="error")).records[0]
    assert rec.tags == ["NOL6", "WEEKDIFF", "MANUAL"]          # High before Review


# --- Settings -----------------------------------------------------------------

def test_custom_threshold_changes_result():
    row = make_row(["08:00 AM", "12:00 PM", "12:25 PM", "04:30 PM"])
    assert tags(row) == [["SHORTL"]]
    assert tags(row, settings=tc.Settings(min_lunch_minutes=20)) == [[]]


def test_settings_from_json(tmp_path):
    path = tmp_path / "settings.json"
    path.write_text('{"min_lunch_minutes": 20, "ca_location_text": "-CA-"}')
    s = tc.Settings.from_json(path)
    assert s.min_lunch_minutes == 20 and s.ca_location_text == "-CA-"
    path.write_text('{"lunch": 20}')
    with pytest.raises(ValueError, match="Unknown"):
        tc.Settings.from_json(path)


# --- Output file --------------------------------------------------------------

def test_sample_file_end_to_end(tmp_path):
    out, res = tc.run(HERE / "sample_timepunches.xlsx", tmp_path / "out.xlsx")
    wb = load_workbook(out)
    assert wb.sheetnames == ["TimePunches - Agency", "Checked", "Issue Summary"]
    ws = wb["Checked"]
    header = [c.value for c in ws[1]]
    assert header.index("Before lunch") == header.index("Punch Out 1") + 1
    assert header.index("During lunch") == header.index("Punch In 2") + 1
    assert ws.max_row == len(res.records) + 1 == 20
    counts = tc.summary_counts(res)
    assert counts["priority"] == {"High": 5, "Medium": 5, "Review": 5, "Info": 2, "OK": 2}
    assert all(counts["rows"][t.key] > 0 for t in res.catalogue
               if t.key not in ("BADROW", "NOID"))   # every issue type appears
    # The two data-error types only appear on bad input, so the sample has none.
    assert counts["rows"]["BADROW"] == 0 and counts["rows"]["NOID"] == 0


def test_csv_input_matches_excel_input(tmp_path):
    _, a = tc.run(HERE / "sample_timepunches.xlsx", tmp_path / "a.xlsx")
    _, b = tc.run(HERE / "sample_timepunches.csv", tmp_path / "b.xlsx")
    assert [r.tags for r in a.records] == [r.tags for r in b.records]


def test_default_output_name():
    assert tc.default_output_path(Path("week 47.xlsx")).name == "week 47 - Checked.xlsx"
    rerun = tc.default_output_path(Path("week 47 - Checked.xlsx")).name
    assert rerun.startswith("week 47 - Checked ") and rerun.endswith(".xlsx")   # never overwrites the input


# --- Fixes for the pre-push review ------------------------------------------

def test_rollover_only_after_midnight():
    # 06:00 AM after 03:00 PM is an AM/PM typo, not a next-day punch.
    assert "OVERLAP" in tags(make_row(["02:00 PM", "03:00 PM", "06:00 AM", "07:00 AM"]))[0]
    # 01:00 AM after 05:00 PM is plausibly after midnight: one 8h shift.
    res = run_rows(make_row(["05:00 PM", "01:00 AM"], 8.0))
    assert len(res.shifts) == 1 and res.shifts[0].total == 480
    assert "OVERLAP" not in res.records[0].tags


def test_overnight_shift_within_one_row_still_rolls_over():
    res = run_rows(make_row(["10:00 PM", "02:00 AM"], 4.0))
    assert len(res.shifts) == 1 and res.shifts[0].total == 240
    assert res.records[0].tags == []


def test_reversed_pair_never_produces_negative_totals():
    res = run_rows(make_row(["08:00 AM", "09:00 AM", "12:00 PM", "11:00 AM"], 1.0))
    rec = res.records[0]
    assert len(rec.segments) == 1 and rec.segments[0][1] - rec.segments[0][0] == 60
    assert rec.minutes == 60
    assert all(sh.total >= 0 for sh in res.shifts)
    assert "OVERLAP" in rec.tags


def test_zero_length_pair_is_a_micro_punch_not_negative():
    res = run_rows(make_row(["08:00 AM", "08:00 AM"], 0))
    assert res.records[0].minutes == 0
    assert "MICROSEG" in res.records[0].tags
    assert all(sh.total >= 0 for sh in res.shifts)


def test_blank_employee_id_rows_are_not_merged():
    rows = [
        ["", "Alice", CA, "11/16/2026", "08:00 AM", "12:00 PM", "", "", "", "", 4.0, ""],
        ["", "Bob", CA, "11/16/2026", "01:00 PM", "05:00 PM", "", "", "", "", 4.0, ""],
    ]
    res = tc.check(tc.Table("T", HEADER, [(i + 2, r) for i, r in enumerate(rows)]))
    assert len(res.shifts) == 2
    assert res.records[0].display_shift != res.records[1].display_shift
    assert all("NOID" in r.tags for r in res.records)
    assert all("SPLIT" not in r.tags for r in res.records)


def test_bad_date_row_is_flagged_not_fatal():
    res = run_rows(
        make_row(["08:00 AM", "12:00 PM", "12:30 PM", "04:30 PM"], 8.0, day="13/40/2026"),
        make_row(["08:00 AM", "12:00 PM", "12:30 PM", "04:30 PM"], 8.0),
    )
    assert [r.tags for r in res.records] == [["BADROW"], []]
    assert len(res.shifts) == 1


def test_bad_time_and_blank_date_rows_are_flagged(tmp_path):
    res = run_rows(
        make_row(["noon", "12:00 PM"], 0, day="11/16/2026"),
        make_row(["08:00 AM", "12:00 PM"], 4.0, day=""),
    )
    assert [r.tags for r in res.records] == [["BADROW"], ["BADROW"]]
    # A bad row must not abort the run: the checked file is still written.
    out, _ = tc.run(HERE / "sample_timepunches.xlsx", tmp_path / "out.xlsx")
    assert out.exists()


def test_bad_row_still_writes_a_checked_file(tmp_path):
    bad = tmp_path / "bad.xlsx"
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "TimePunches - Agency"
    ws.append(["Employee ID", "Full Name", "Location Name", "Date",
               "Punch In 1", "Punch Out 1", "Amount", "Comments"])
    ws.append(["001", "Worker", CA, "13/40/2026", "08:00 AM", "04:30 PM", 8.0, ""])
    ws.append(["001", "Worker", CA, "11/16/2026", "08:00 AM", "04:30 PM", 8.5, ""])
    wb.save(bad)
    out, res = tc.run(bad, tmp_path / "bad - Checked.xlsx")
    assert [r.tags for r in res.records] == [["BADROW"], ["NOL6"]]
    ws = load_workbook(out)["Checked"]
    issues = [c.value for row in ws.iter_rows(min_row=2) for c in row
              if c.value and isinstance(c.value, str) and "DATA ERROR" in c.value]
    assert len(issues) == 1 and "13/40/2026" in issues[0]


def test_non_numeric_amount_is_flagged():
    res = run_rows(make_row(["08:00 AM", "12:00 PM", "12:30 PM", "04:30 PM"], "abc"))
    assert "BADROW" in res.records[0].tags
    assert res.records[0].amount == 0.0


def test_out_equal_to_input_is_refused():
    with pytest.raises(ValueError, match="different from the input"):
        tc.run(HERE / "sample_timepunches.xlsx", HERE / "sample_timepunches.xlsx")


def test_missing_named_sheet_raises(tmp_path):
    from openpyxl import Workbook
    path = tmp_path / "other.xlsx"
    wb = Workbook()
    wb.active.title = "Something Else"
    wb.active.append(["Employee ID"])
    wb.save(path)
    with pytest.raises(ValueError, match="not found"):
        tc.run(path, tmp_path / "out.xlsx")


def test_formula_columns_do_not_wrap_to_24h(tmp_path):
    out, _ = tc.run(HERE / "sample_timepunches.xlsx", tmp_path / "out.xlsx")
    ws = load_workbook(out)["Checked"]
    header = [c.value for c in ws[1]]
    for name in ("Before lunch", "During lunch", "Row Hours (from punches)"):
        col = header.index(name) + 1
        for row in ws.iter_rows(min_row=2, min_col=col, max_col=col):
            formula = row[0].value
            if isinstance(formula, str) and formula.startswith("="):
                assert "MOD(" not in formula


def test_microgap_needs_a_non_negative_gap():
    result = tags(make_row(["08:00 AM", "12:00 PM", "11:50 AM", "04:30 PM"]))[0]
    assert "OVERLAP" in result and "MICROGAP" not in result


def test_parse_minute_rejects_out_of_range():
    for bad in ("24:00", "25:00", "12:60 PM", "13:00 AM"):
        with pytest.raises(ValueError):
            tc.parse_minute(bad)


def test_blank_date_raises():
    with pytest.raises(ValueError, match="blank"):
        tc.parse_day("")
