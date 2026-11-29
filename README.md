# Timecard Checker

**Catch meal-period and punch mistakes in a weekly time-punch export — before payroll runs.**

![How the checker works on the fictional sample: 19 rows are read, stitched into 16 shifts, given a priority, then filtered to the 5 High rows](docs/how-it-works.gif)

*Animated walkthrough of one run on the fictional sample data. Rows, shifts, priorities and issues come from the checker's real output file.*

### At a glance

| | |
|---|---|
| **Users** | Payroll reviewers who check the weekly time-punch export before payroll runs |
| **Problem** | Meal-period and punch mistakes hide in hundreds of rows, and a reviewer had to read every row |
| **What I built** | A checker that stitches punches into shifts, applies California meal rules and punch checks, and gives every row a priority and a next step |
| **Quality** | 59 automated tests on the Python version, including the edge cases that used to break the check |
| **Scope decision** | It flags and explains; it never decides whether a premium is owed and never changes the original file |
| **Companion tool** | [timecard-automation](https://github.com/nickietran/timecard-automation) turns timecards into client billing |

A weekly time-punch export is hundreds of rows of In/Out times. Somewhere in there are the rows that cost money: a lunch taken too late, a lunch that never happened, a shift that ran past 12 hours, a punch that was typed AM instead of PM. This tool screens the whole export, stitches punches into shifts, flags the rows that need a human look, and gives each one a priority color and a filter — so a reviewer can start with the rows that need attention instead of reading every row.

> **The full story:** [docs/CASE_STUDY.md](docs/CASE_STUDY.md) — problem, workflow, decisions, what I tested, limits, what I learned.
>
> **All names, locations, IDs, and numbers in the sample data are fictional.** The sample export has 19 rows for 8 fictional workers at 3 fictional locations. Nothing in this repo comes from a real payroll run.

The payroll team runs this check each week before payroll.

---

## What it does

1. **Reads** a weekly time-punch export (`.xlsx` or `.csv`) — one row per worker per day, up to 3 In/Out pairs, plus an Amount column (paid hours, as recorded in the time system).
2. **Stitches punches into shifts.** Punches for one worker are sorted by time; a gap under 3 hours means the same shift. An overnight shift split across two rows — clock out after midnight, clock back in a few hours later — reads as one shift.
3. **Checks California meal-period rules** for locations marked `-US-CA-`:
   - First lunch required after 5 hours; waivable up to 6 hours if the shift is 6 hours or less.
   - Lunch must be at least 30 minutes.
   - Second lunch required after 10 hours; waivable up to 12 hours.
   - Missing or late lunch = a meal premium may be owed (1 hour of pay).
4. **Checks the punches themselves**: missing or stray punches, an In/Out pair over 10 hours (usually an AM/PM typo), out-of-order punches, mis-taps under 5 minutes, breaks under 10 minutes, a weekly Amount that differs from the punches by more than 15 minutes, manual-edit comments, long shifts.
5. **Writes a new file** — `<input> - Checked.xlsx`. The original file is never changed. It has three sheets:

| Sheet | What is in it |
|---|---|
| `TimePunches - Agency` | Your original data, untouched |
| `Checked` | Every row, with a **Shift ID**, **Issue**, **Priority**, **Suggested Action**, and lunch columns as visible Excel formulas (`Before lunch`, `During lunch`, `Row Hours`) you can click and audit |
| `Issue Summary` | One line per issue type, with counts, meanings, and actions — plus an overview by priority |

![Issue Summary from the fictional sample data](docs/issue-summary.png)
*Issue Summary for the fictional sample data — 19 rows, 16 shifts. All 20 of the original issue types appear; the two data-error types (DATA ERROR, MISSING ID) are 0 in this clean sample, by design.*

### The fictional sample, at a glance

| | |
|---|---|
| Rows checked | **19** |
| Shifts found | **16** |
| High priority (possible meal premium) | **5 rows** |
| Medium priority (waiver or long shift to confirm) | **5 rows** |
| Review (data to check) | **5 rows** |
| Info (overnight / non-CA, no action) | **2 rows** |
| OK | **2 rows** |

---

## My role

I work as an Accounting Associate at a staffing company, and I am not a software engineer by training. I defined this tool the way I define a payroll check: by the rules and the workflow, then I tested it against cases I had already checked by hand.

What I owned:

- **The checks.** Which meal cases are a penalty and which are a waiver; how an overnight shift split across two rows reads as one shift; what a reviewer needs on each row (issue, priority, what to do next).
- **The workflow.** The output is a spreadsheet, not a dashboard, because the review happens in a spreadsheet. Priority order *is* the workflow: High first, then Medium, then Review.
- **The thresholds.** Every number — 5h, 6h, 30 minutes, 10h, 12h, 3-hour stitching gap, 5-minute mis-tap, 15-minute Amount tolerance — lives in `settings.example.json`, not buried in code, so the payroll team can change a rule without touching the code.
- **The testing.** I tested the rules against hand-checked cases, including the tricky ones: an overnight shift, an AM/PM typo, a reversed In/Out pair, a blank Employee ID, a row with an unreadable date.

---

## Decisions

- **Excel output, not a web app.** The people who review timecards live in Excel. A file they can filter, sort, and forward beats a dashboard they have to learn.
- **Screening, not judgement.** The tool never decides whether a premium is owed. It flags, explains, and suggests the next step. A person confirms with the manager.
- **Stitch punches into shifts first.** Almost every rule is a *shift* rule, not a row rule. An overnight shift split across two rows would look like two short shifts if you checked row by row — and you would miss the meal case entirely.
- **Priority order is the workflow.** High = a meal premium may be owed. Medium = a waiver or a long shift to confirm. Review = the data itself looks wrong. Info = context, no action. OK = nothing to do.
- **Thresholds are settings, not hard-coded law.** Meal rules change, and different teams use different tolerances. Everything is in `settings.example.json`.
- **VBA first, Python second.** The Excel macro (VBA) is the version the team runs inside the workbook. The Python version does the same check from the command line and is the one with automated tests. Both are designed to give the same results on the sample data. Only the Python version has automated tests; the VBA version was checked by hand on the sample data.
- **The original file is never changed.** The output is always a new file. If a check is wrong, you still have the export exactly as it arrived.

---

## What it checks

| Priority | Issue | Meaning |
|---|---|---|
| High | PENALTY - Lunch after 5h | First lunch started after 5 hours of work |
| High | PENALTY - Lunch < 30 min | Lunch was shorter than 30 minutes |
| High | PENALTY - No lunch, worked > 6h | No lunch, shift over 6 hours (waiver no longer possible) |
| High | PENALTY - No 2nd lunch, worked > 12h | No second lunch, shift over 12 hours |
| Medium | WAIVER NEEDED - Lunch 1 (shift 5-6h) | Lunch after 5h, but shift is 6h or less — a waiver may cover it |
| Medium | WAIVER NEEDED - 2nd lunch (shift 10-12h) | Second lunch missing, shift 10–12h — a waiver may cover it |
| Medium | LONG SHIFT - Over 12h | Shift longer than 12 hours |
| Medium | MISSED PUNCH? - Missing or stray punch | An In without an Out, or an Out without an In |
| Medium | TYPO? - One In/Out over 10h (check AM/PM) | A single In/Out pair over 10 hours — usually an AM/PM typo |
| Medium | NO PUNCHES - Amount > 0 | Amount recorded, but no punches at all |
| Review | LONG SHIFT - 10 to 12h | Shift of 10–12 hours, worth a look |
| Review | OUT OF ORDER - Punch earlier than previous punch | A punch earlier than the one before it |
| Review | DATA ERROR - Cannot read date, time or Amount | A date, time, or Amount on the row could not be read; the row was skipped |
| Review | MISSING ID - Employee ID is blank | No Employee ID, so the row was checked on its own |
| Review | EXTRA PUNCHES - 3+ In/Out pairs | More than 3 In/Out pairs on one row |
| Review | MICRO PUNCH - In to Out < 5 min | An In/Out pair under 5 minutes — probably a mis-tap |
| Review | MICRO BREAK - Out to In < 10 min | A break under 10 minutes between two segments |
| Review | SHORT SEGMENT - In to Out under 1h | A work segment under 1 hour |
| Review | AMOUNT MISMATCH - Weekly Amount differs from punches | Weekly Amount differs from punch hours by more than 15 minutes |
| Review | MANUAL EDIT - Has comment | The row has a comment, usually a manual edit |
| Info | OVERNIGHT - Shift split across rows | One shift read across two rows |
| Info | NON-CA LOCATION - CA meal rules skipped | Location is not in California, so CA meal rules do not apply |

A row with no issue is tagged **OK**.

---

## Python version

Requires **Python 3.10+** (developed on 3.12).

```bash
python3 -m venv .venv
source .venv/bin/activate          # Windows: .venv\Scripts\activate
pip install -r requirements.txt

python3 timecard_checker.py sample_timepunches.xlsx
python3 timecard_checker.py sample_timepunches.csv --out checked.xlsx
pytest
```

![Terminal run: the checker reads the sample, prints rows per priority, saves the checked file, and all 59 tests pass](docs/demo.gif)

Output for the fictional sample data:

```
Checked 19 rows, 16 shifts.
  High       5 rows
  Medium     5 rows
  Review     5 rows
  Info       2 rows
  OK         2 rows
Saved: sample_timepunches - Checked.xlsx
```

### Options

```
python3 timecard_checker.py --help
python3 timecard_checker.py input.xlsx --out checked.xlsx
python3 timecard_checker.py input.xlsx --settings settings.json
```

### Settings

Thresholds live in `settings.example.json`. To change them, copy it and edit the copy:

```bash
cp settings.example.json settings.json
python3 timecard_checker.py input.xlsx --settings settings.json
```

`settings.json` is yours — it is ignored by git, so your team's thresholds never get committed.

### Tests

59 tests, including the edge cases that used to break the check: a punch that rolls past midnight, a reversed In/Out pair, a blank Employee ID, an unreadable date or time, a non-numeric Amount, and the formula columns in the output file.

```bash
pytest
pytest -W error
```

---

## Excel (VBA) version

For reviewers who work inside the workbook. No Python needed.

1. Open the time-punch export in Excel.
2. Press **Alt+F11** (Mac: **Option+F11**) to open the VBA editor.
3. Import `vba/TimecardChecker.bas` (**File → Import File…**).
4. Press **Alt+F8** and run **RunTimecardCheck**, then pick the time-punch file. Or run **CreateRunButton** once — it adds a **Check Timecards** button to the sheet for next time.
5. The macro creates `<file> - Checked.xlsx` next to your export, with the same three sheets as the Python version. Optional sheets named `Settings`, `Issue Types`, and `Texts` in the macro workbook can override thresholds, labels, meanings, and actions — no code change needed.

Both versions are designed to give the same results on the sample data. Only the Python version has automated tests; the VBA version was checked by hand on the sample data.

---

## Input format

One row per worker per day. The first row is the header.

| Column | Example (fictional) |
|---|---|
| Employee ID | `00101` |
| Full Name | `Avery Stone` |
| Worker's Manager | `Morgan Hale` |
| Location Name | `Acme Labs-US-CA-Palo Alto` |
| Date | `11/16/2026` |
| Punch In 1 … Punch Out 3 | `08:00:12 AM` … `04:30:22 PM` |
| Amount | `8.0` (paid hours, as recorded) |
| Comments | (optional) |

- **Location Name** decides whether CA meal rules apply: it must contain `-US-CA-`.
- **Amount** is paid hours from the time system, not a pay rate. The checker compares it with the hours the punches add up to; it never calculates pay.
- A missing named sheet, an unreadable date/time, or a blank Employee ID is flagged on the row instead of stopping the whole run — the rest of the file still gets checked.

Run `python3 make_sample_data.py` to regenerate the fictional sample files (`sample_timepunches.xlsx` and `sample_timepunches.csv`).

---

## Repository structure

```
timecard-checker/
├── timecard_checker.py      # Python checker (CLI) — the tested version
├── test_timecard_checker.py # 59 tests
├── vba/
│   └── TimecardChecker.bas  # Excel macro — same check, inside the workbook
├── make_sample_data.py      # Regenerates the fictional sample files
├── sample_timepunches.xlsx  # Fictional sample export (19 rows, 8 workers)
├── sample_timepunches.csv   # Same sample as CSV
├── sample_output/
│   └── sample_timepunches - Checked.xlsx   # What the checker produces
├── settings.example.json    # All thresholds, with defaults
├── docs/
│   ├── CASE_STUDY.md        # The full story: problem → decisions → testing
│   ├── issue-summary.png    # Issue Summary for the fictional sample
│   ├── how-it-works.gif     # Animated walkthrough of one run
│   └── demo.gif             # Terminal run and test results
├── requirements.txt
├── .python-version
└── LICENSE
```

Related project: [timecard-automation](https://github.com/nickietran/timecard-automation) — the companion tool that pivots staffing timecards into billing per client. This repo screens a weekly punch export *before* payroll; that repo turns the checked timecards into billing *after*.

---

## Limits

- **California meal rules only.** Other states' rules are not in here. A non-CA location is tagged Info and skipped.
- **No rest-break or multi-day overtime rules yet.** Those need confirming with the payroll team first.
- **The checker trusts the export.** If a punch is missing from the export entirely, there is nothing to flag — garbage in, garbage out.
- **A flag is a question, not an answer.** Every High and Medium row still needs a person to confirm with the manager before any premium is paid.
- **VBA/Python parity is by design, not by test.** The Python version has 59 automated tests. The VBA version was checked by hand on the sample data and has not been run side by side with Python on a larger file.

---

## What I learned

- **Messy input was the hard part, not the CA rules.** The meal rules fit on an index card. The real work was the export: an AM/PM typo that made a shift look 24 hours long, a punch that landed after midnight, a blank Employee ID that glued two workers into one phantom shift, one bad cell that used to kill the whole run.
- **A flag is only useful if the reviewer trusts it.** That is why the lunch columns are visible Excel formulas instead of hidden numbers, and why the original file is never changed. If a reviewer can click a cell and see the math, they will act on the flag.
- **Screening is a product decision, not a coding one.** The tool's job is to set the order of the work — High first, then Medium, then Review — with a priority on every row, so the busiest morning of the week starts with the rows that cost money.

**Next:** run the VBA and Python versions side by side on a larger export and record where they agree; add rest-break and multi-day overtime rules only after confirming them with the payroll team.

---

## License

MIT — see [LICENSE](LICENSE).
