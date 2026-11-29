# Case Study: Timecard Checker

**Screening a weekly time-punch export for meal-period and punch errors — before payroll runs.**

All names, locations, IDs, and numbers in this case study are fictional. They come from the sample data in this repo (`sample_timepunches.xlsx`): 19 rows, 8 fictional workers, 3 fictional locations.

---

## Problem

Every week, the payroll team receives a time-punch export: one row per worker per day, with In/Out punches and an Amount column (paid hours, as recorded in the time system). Somebody has to read it before payroll runs, because the mistakes in it cost money:

- A lunch taken after 5 hours of work, or no lunch at all, can mean a **meal premium** — 1 hour of pay — under California law.
- A lunch shorter than 30 minutes is not a lunch.
- A punch typed AM instead of PM makes a shift look 24 hours long.
- An overnight shift split across two rows looks like two short shifts — and the lunch between them gets missed entirely.
- A weekly Amount that does not match the punches means somebody gets paid wrong.

Checked by hand, this is slow, and the expensive rows are scattered through hundreds of ordinary ones. The reviewer either reads every row, or trusts that nothing is hiding. Neither is a good plan on the busiest morning of the week.

## User & workflow

**User:** an Accounting Associate on the payroll team who checks the weekly export before payroll runs. She is not a software engineer — she is the person who knows which rows cost money and what a reviewer needs to see to act on one.

**Workflow, before the tool:**

1. The export arrives (`.xlsx` or `.csv`).
2. She reads it row by row, doing the meal math in her head: when did lunch start, how long was it, how long was the shift?
3. She flags the rows that look wrong, then confirms each one with the worker's manager.
4. Payroll runs.

The tool slots into step 2 and 3. It does not replace step 3 — a flag is a question, not an answer, and a premium is never paid on a flag alone.

**What the reviewer needs on each row:** the issue in plain words, a priority that says how urgent it is, and a suggested next step. Not a code, not a score.

## Decisions

- **Excel output, not a web app.** The review happens in a spreadsheet. A file the team can filter, sort, and forward beats a dashboard they have to learn. The original file is never changed — the output is always a new file, so a wrong check never destroys the export as it arrived.
- **Stitch punches into shifts first.** Almost every rule is a shift rule, not a row rule. Punches for one worker are sorted by time; a gap under 3 hours means the same shift. This is the decision the whole tool hangs on — see the example below.
- **Priority order is the workflow.** High = a meal premium may be owed. Medium = a waiver or a long shift to confirm. Review = the data itself looks wrong. Info = context, no action. The reviewer starts at High and works down.
- **Thresholds are settings, not hard-coded law.** 5h, 6h, 30 minutes, 10h, 12h, the 3-hour stitching gap, the 5-minute mis-tap, the 15-minute Amount tolerance — all in `settings.example.json`, so the payroll team can change a rule without touching code.
- **VBA first, Python second.** The Excel macro is the version the team runs inside the workbook. The Python version does the same check from the command line and is the one with automated tests. Both are designed to give the same results on the sample data.
- **Lunch columns are visible Excel formulas.** `Before lunch`, `During lunch`, and `Row Hours` are formulas a reviewer can click and audit — not hidden numbers. If a reviewer can see the math, they will trust the flag.
- **Screening, not judgement.** The tool never decides whether a premium is owed. It flags, explains, and suggests the next step. A person confirms with the manager.

## One hand-checked example

Dakota Lane (fictional worker, ID 00104) works an overnight shift. The time system splits it across two rows:

| Row | Date | Punches | Amount |
|---|---|---|---|
| 1 | Mon 11/16/2026 | 9:59 PM → 2:30 AM | 8.0 |
| 2 | Tue 11/17/2026 | 3:00 AM → 6:30 AM | 0 |

Read row by row, this looks like two short shifts: 4h31 and 3h30. Neither one is long enough to need a lunch, so a row-by-row check finds nothing.

Read as one shift, it is different. The punches sort to 9:59 PM → 2:30 AM → 3:00 AM → 6:30 AM. The gap between 2:30 AM and 3:00 AM is 30 minutes — under the 3-hour stitching gap — so it is one shift of **8h01** (9:59 PM to 6:30 AM, minus the 30-minute lunch between the rows). The lunch is exactly 30 minutes, taken 4h31 into the shift: on time, long enough, no premium. The checker tags both rows **OVERNIGHT - Shift split across rows** (Info) so the reviewer can see why one shift spans two rows — and, crucially, it does *not* flag a meal case that is not there.

If the lunch had been 20 minutes instead of 30, the same stitching would have produced **PENALTY - Lunch < 30 min** (High). The stitching is what makes the difference between a missed premium and a correct one.

## What I tested

The Python version has **59 automated tests** (`pytest`), covering:

- **Every meal rule**, at its boundary: lunch at exactly 5h, shift at exactly 6h and 12h, lunch at exactly 30 minutes.
- **Shift stitching**: overnight shifts, gaps just under and just over 3 hours, a shift split across rows.
- **Messy input** — the cases that used to break the check:
  - A punch more than 6 hours earlier than the previous one: rolls to the next day only when it is an AM punch after a punch at or after 5 PM; otherwise flagged **OUT OF ORDER**. (An AM/PM typo no longer reads as a 24-hour shift.)
  - A reversed In/Out pair: flagged, excluded from totals — totals can no longer go negative.
  - A blank Employee ID: the row is checked on its own and flagged **MISSING ID**, instead of merging different workers into one phantom shift.
  - An unreadable date, time, or Amount: the row is flagged **DATA ERROR** with the employee, row, and column in the issue text, and the rest of the file still gets checked. A blank Date no longer silently becomes 1899-12-30.
  - A non-numeric Amount: flagged, not silently treated as 0.
- **Output correctness**: the formula columns in the checked file contain no `MOD(...,1)` — an Out earlier than In now returns blank instead of wrapping to ~24h. (In the old sample output, an out-of-order row showed a 23:50 lunch. It now shows blank.)
- **CLI safety**: `--out` equal to the input file is refused; a missing named sheet fails with the sheets that were found.

The VBA version was checked by hand on the sample data. It has no automated tests, and the two versions have not been run side by side on a larger file — that is the next step, not a claim.

## Limits

- **California meal rules only.** Other states are not in here; a non-CA location is tagged Info and skipped.
- **No rest-break or multi-day overtime rules.** Those need confirming with the payroll team before they are coded.
- **The checker trusts the export.** A punch missing from the export entirely cannot be flagged.
- **A flag is a question, not an answer.** Every High and Medium row still needs a person to confirm with the manager before any premium is paid.
- **VBA/Python parity is by design, not by test.** Only the Python version has automated tests.

## What I learned

- **Messy input was the hard part, not the CA rules.** The meal rules fit on an index card. The real work was the export: the AM/PM typo, the punch after midnight, the blank Employee ID, the one bad cell that used to kill the whole run. Every one of those became a test.
- **A flag is only useful if the reviewer trusts it.** Visible formulas, the original file untouched, and a suggested action on every row — that is what turns a list of flags into a morning's work a reviewer will actually do.
- **Screening is a product decision, not a coding one.** The tool's job is to set the order of the work, with a priority on every row, so the busiest morning of the week starts with the rows that cost money.
