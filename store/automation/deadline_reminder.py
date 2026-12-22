#!/usr/bin/env python3
"""Tax / month-end deadline list for the next N days (covers idea_deadline_reminder).

Input : a CSV you keep (UTF-8, Excel "CSV UTF-8" is fine) with columns
          Client, Task, Due, Repeat, Owner, Done
        Due    = yyyy-mm-dd (or dd/mm/yyyy)
        Repeat = blank (one-off) | monthly | quarterly | yearly
                 repeating tasks roll forward to the next date after today
        Done   = Y once finished for the current period (rows with Y are
                 skipped; clear it when the next period starts)
        A starter file with common HK items is written by --make-sample.
        Dates in the sample are EXAMPLES - always confirm against the
        IRD / MPFA / Companies Registry notices for your clients.
Output: list on screen sorted by due date, plus deadlines_<today>.csv
        Overdue items are shown first.

Example
    python deadline_reminder.py --make-sample            (creates deadlines.csv)
    python deadline_reminder.py --file deadlines.csv --days 30
    python deadline_reminder.py --file deadlines.csv --today 2026-12-01

Dependencies: standard library only
"""
import argparse
import calendar
import csv
from datetime import date, datetime, timedelta
from pathlib import Path

SAMPLE = [
    ["Client", "Task", "Due", "Repeat", "Owner", "Done"],
    ["ABC Ltd", "MPF contribution day (payroll month end + 10 days)", "2027-01-10", "monthly", "Hugo", ""],
    ["ABC Ltd", "Month-end close pack", "2027-01-08", "monthly", "Hugo", ""],
    ["ABC Ltd", "Profits tax return (example date - check the IRD block extension)", "2027-04-30", "yearly", "Hugo", ""],
    ["XYZ Co", "Employer's return BIR56A (example date)", "2027-05-31", "yearly", "Hugo", ""],
    ["XYZ Co", "Annual return to Companies Registry (example)", "2027-02-15", "yearly", "Hugo", ""],
    ["XYZ Co", "Quarterly management accounts", "2027-01-20", "quarterly", "Hugo", ""],
]


def parse_date(s):
    s = (s or "").strip()
    for f in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%Y/%m/%d"):
        try:
            return datetime.strptime(s, f).date()
        except ValueError:
            pass
    return None


def add_months(d, n):
    m = d.month - 1 + n
    y = d.year + m // 12
    m = m % 12 + 1
    return date(y, m, min(d.day, calendar.monthrange(y, m)[1]))


def next_due(due, repeat, today):
    step = {"monthly": 1, "quarterly": 3, "yearly": 12}.get((repeat or "").strip().lower())
    if not step:
        return due
    n = 0
    d = due
    while d < today - timedelta(days=0):
        n += step
        d = add_months(due, n)
    return d


def main():
    ap = argparse.ArgumentParser(description="Upcoming deadline list")
    ap.add_argument("--file", default="deadlines.csv")
    ap.add_argument("--days", type=int, default=30)
    ap.add_argument("--today", help="yyyy-mm-dd (default: today)")
    ap.add_argument("--make-sample", action="store_true")
    args = ap.parse_args()

    if args.make_sample:
        with open(args.file, "w", newline="", encoding="utf-8-sig") as f:
            csv.writer(f).writerows(SAMPLE)
        print(f"Sample written to {args.file} - edit it, then run without --make-sample.")
        return

    today = parse_date(args.today) if args.today else date.today()
    horizon = today + timedelta(days=args.days)
    items, bad = [], []
    with open(args.file, newline="", encoding="utf-8-sig") as f:
        for row in csv.DictReader(f):
            if (row.get("Done") or "").strip().upper() in ("Y", "YES", "DONE"):
                continue
            due = parse_date(row.get("Due"))
            if not due:
                bad.append(row)
                continue
            repeat = row.get("Repeat", "")
            d = due if due < today and not repeat.strip() else next_due(due, repeat, today)
            if d <= horizon:
                items.append({"Due": d, "Days": (d - today).days, "Client": row.get("Client", ""),
                              "Task": row.get("Task", ""), "Owner": row.get("Owner", ""),
                              "Status": "OVERDUE" if d < today else ("TODAY" if d == today else "Upcoming")})

    items.sort(key=lambda x: (x["Due"], x["Client"]))
    print(f"Deadlines from {today:%Y-%m-%d} to {horizon:%Y-%m-%d} ({len(items)} item(s))\n")
    for it in items:
        print(f"{it['Status']:<9} {it['Due']:%Y-%m-%d} ({it['Days']:>+4} d)  {it['Client']:<15} {it['Task']}  [{it['Owner']}]")
    for row in bad:
        print("Bad or missing date:", row)

    out = Path(f"deadlines_{today:%Y%m%d}.csv")
    with open(out, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=["Status", "Due", "Days", "Client", "Task", "Owner"])
        w.writeheader()
        for it in items:
            w.writerow({**it, "Due": it["Due"].isoformat()})
    print(f"\nSaved: {out}")


if __name__ == "__main__":
    main()
