"""Create fictional sample time-punch files (one case per issue type).

Writes sample_timepunches.xlsx and sample_timepunches.csv.
All names, IDs and locations are made up.
"""

import csv

from openpyxl import Workbook
from openpyxl.styles import Font

HEADER = ["Employee ID", "Full Name", "Worker's Manager", "Location Name", "Date",
          "Punch In 1", "Punch Out 1", "Punch In 2", "Punch Out 2", "Punch In 3", "Punch Out 3",
          "Amount", "Comments"]

CA_1 = "Acme Labs-US-CA-Palo Alto"
CA_2 = "Northwind Clinic-US-CA-San Jose"
WA = "Acme Labs-US-WA-Seattle"
MGR_1, MGR_2 = "Morgan Hale", "Riley Brooks"

MON, TUE, WED, THU, FRI = "11/16/2026", "11/17/2026", "11/18/2026", "11/19/2026", "11/20/2026"


def row(emp, name, mgr, loc, day, punches, amount, comment=""):
    punches = list(punches) + [""] * (6 - len(punches))
    return [emp, name, mgr, loc, day, *punches, amount, comment]


ROWS = [
    # Normal day: lunch on time, 30 min -> OK
    row("00101", "Avery Stone", MGR_1, CA_1, MON, ["08:00:12 AM", "12:01:40 PM", "12:31:05 PM", "04:30:22 PM"], 8.0),
    # 5.5h of work before lunch -> PENALTY lunch after 5h
    row("00101", "Avery Stone", MGR_1, CA_1, TUE, ["07:00:00 AM", "12:30:00 PM", "01:00:00 PM", "03:30:00 PM"], 8.0),
    # 6.5h with no lunch -> PENALTY no lunch
    row("00101", "Avery Stone", MGR_1, CA_1, WED, ["08:00:00 AM", "02:30:00 PM"], 6.5),

    # 20-minute lunch -> PENALTY lunch < 30 min
    row("00102", "Bailey Frost", MGR_1, CA_1, MON, ["09:00:00 AM", "01:00:00 PM", "01:20:00 PM", "05:30:00 PM"], 8.17),
    # 5.5h with no lunch -> WAIVER NEEDED
    row("00102", "Bailey Frost", MGR_1, CA_1, TUE, ["09:00:00 AM", "02:30:00 PM"], 5.5),
    # 4h with no lunch -> OK (no lunch needed)
    row("00102", "Bailey Frost", MGR_1, CA_1, WED, ["10:00:00 AM", "02:00:00 PM"], 4.0),

    # 11h with one lunch -> WAIVER NEEDED (2nd lunch)
    row("00103", "Cameron Vale", MGR_2, CA_2, MON, ["06:00:00 AM", "10:30:00 AM", "11:00:00 AM", "05:30:00 PM"], 11.0),
    # 13h with one lunch -> PENALTY no 2nd lunch
    row("00103", "Cameron Vale", MGR_2, CA_2, TUE, ["05:00:00 AM", "09:30:00 AM", "10:00:00 AM", "06:30:00 PM"], 13.0),
    # 11h with two lunches -> LONG SHIFT 10-12h, and 3 In/Out pairs -> EXTRA PUNCHES
    row("00103", "Cameron Vale", MGR_2, CA_2, WED,
        ["06:00:00 AM", "10:00:00 AM", "10:30:00 AM", "02:30:00 PM", "03:00:00 PM", "06:00:00 PM"], 11.0),

    # Overnight shift split by the system into two rows; lunch sits between the rows -> OVERNIGHT (info)
    row("00104", "Dakota Lane", MGR_2, CA_2, MON, ["09:59:00 PM", "02:30:00 AM"], 8.0),
    row("00104", "Dakota Lane", MGR_2, CA_2, TUE, ["03:00:00 AM", "06:30:00 AM"], 0),

    # Hours edited by hand -> MANUAL EDIT
    row("00105", "Emerson Reed", MGR_1, CA_1, MON, ["08:00:00 AM", "12:00:00 PM", "12:30:00 PM", "04:30:00 PM"],
        8.0, "Missed punch"),
    # Missing Punch Out -> MISSED PUNCH; weekly Amount no longer matches punches -> AMOUNT MISMATCH
    row("00105", "Emerson Reed", MGR_1, CA_1, TUE, ["08:00:00 AM"], 8.0),

    # Washington: 12.5h, CA meal rules skipped -> LONG SHIFT over 12h, TYPO? one In/Out over 10h, NON-CA
    row("00106", "Finley Marsh", MGR_2, WA, MON, ["07:00:00 AM", "07:30:00 PM"], 12.5),

    # Mis-tap 2-min punch and a 3-min break -> MICRO PUNCH, MICRO BREAK, EXTRA PUNCHES
    row("00107", "Harper Quinn", MGR_1, CA_1, MON,
        ["08:00:00 AM", "08:02:00 AM", "08:05:00 AM", "12:00:00 PM", "12:30:00 PM", "04:30:00 PM"], 7.95),
    # Second In is earlier than the first Out -> OUT OF ORDER
    row("00107", "Harper Quinn", MGR_1, CA_1, TUE, ["08:00:00 AM", "12:00:00 PM", "11:50:00 AM", "04:30:00 PM"], 8.5),

    # Hours with no punches -> NO PUNCHES
    row("00108", "Kendall Pierce", MGR_2, CA_2, WED, [], 8.0),
    row("00108", "Kendall Pierce", MGR_2, CA_2, THU, ["08:00:00 AM", "12:00:00 PM", "12:30:00 PM", "04:30:00 PM"], 8.0),
    # 40-minute shift -> SHORT SEGMENT
    row("00108", "Kendall Pierce", MGR_2, CA_2, FRI, ["09:00:00 AM", "09:40:00 AM"], 0.67),
]


def main() -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "TimePunches - Agency"
    ws.append(HEADER)
    for r in ROWS:
        ws.append(r)
    for cell in ws[1]:
        cell.font = Font(bold=True)
    wb.save("sample_timepunches.xlsx")

    with open("sample_timepunches.csv", "w", newline="") as f:
        writer = csv.writer(f)
        writer.writerow(HEADER)
        writer.writerows(ROWS)
    print(f"Wrote {len(ROWS)} rows to sample_timepunches.xlsx and sample_timepunches.csv")


if __name__ == "__main__":
    main()
