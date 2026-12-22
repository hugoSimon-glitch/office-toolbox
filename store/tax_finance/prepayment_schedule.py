#!/usr/bin/env python3
"""Prepayment amortisation schedule (covers py_acc_04).

Input : Excel/CSV of prepayments with columns
          Item, Amount, Start, End
        (End = last day of the service period, e.g. a 1-year insurance
         policy 2026-07-01 to 2027-06-30)
Output: Excel with
          "Schedule"  - one row per item, one column per month (amortisation),
                        plus Total and Check (Amount - Total = 0)
          "Balances"  - remaining prepaid balance at each month end
          "Journal"   - month-by-month Dr Expense / Cr Prepayment totals

Methods (--method)
    monthly : equal amount per month, months counted from the start month
              to the end month inclusive (common practice) - default
    daily   : amount spread by days in each month (exact pro-rata)
The last month takes the rounding difference so each row totals exactly.

Example
    python prepayment_schedule.py --input prepay.xlsx
    python prepayment_schedule.py --input prepay.xlsx --method daily --from 2026-04 --to 2027-03

Dependencies: pandas, openpyxl
"""
import argparse
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter


def read_table(path, sheet=None):
    path = Path(path)
    if path.suffix.lower() in (".csv", ".txt"):
        return pd.read_csv(path)
    return pd.read_excel(path, sheet_name=sheet or 0)


def allocate(amount, start, end, method):
    months = pd.period_range(start.to_period("M"), end.to_period("M"), freq="M")
    if method == "daily":
        total_days = (end - start).days + 1
        parts = []
        for p in months:
            s = max(start, p.start_time.normalize())
            e = min(end, p.end_time.normalize())
            parts.append(amount * ((e - s).days + 1) / total_days)
    else:
        parts = [amount / len(months)] * len(months)
    parts = [round(x, 2) for x in parts]
    parts[-1] = round(amount - sum(parts[:-1]), 2)
    return dict(zip(months, parts))


def main():
    ap = argparse.ArgumentParser(description="Prepayment amortisation schedule")
    ap.add_argument("--input", required=True)
    ap.add_argument("--sheet")
    ap.add_argument("--item-col", default="Item")
    ap.add_argument("--amt-col", default="Amount")
    ap.add_argument("--start-col", default="Start")
    ap.add_argument("--end-col", default="End")
    ap.add_argument("--method", choices=["monthly", "daily"], default="monthly")
    ap.add_argument("--from", dest="p_from", help="first month to show, yyyy-mm")
    ap.add_argument("--to", dest="p_to", help="last month to show, yyyy-mm")
    ap.add_argument("--out", default="Prepayment_Schedule.xlsx")
    args = ap.parse_args()

    df = read_table(args.input, args.sheet)
    rows, problems = [], []
    for _, r in df.iterrows():
        amt = pd.to_numeric(r.get(args.amt_col), errors="coerce")
        s = pd.to_datetime(r.get(args.start_col), errors="coerce")
        e = pd.to_datetime(r.get(args.end_col), errors="coerce")
        if pd.isna(amt) or pd.isna(s) or pd.isna(e) or e < s:
            problems.append(str(r.get(args.item_col)))
            continue
        alloc = allocate(round(float(amt), 2), s, e, args.method)
        rows.append({"Item": r.get(args.item_col), "Amount": round(float(amt), 2), "Start": s.date(), "End": e.date(), **alloc})

    if not rows:
        raise SystemExit("No valid rows (need Amount, Start, End).")
    sched = pd.DataFrame(rows)
    mcols = sorted(c for c in sched.columns if isinstance(c, pd.Period))
    if args.p_from:
        mcols = [c for c in mcols if c >= pd.Period(args.p_from, "M")]
    if args.p_to:
        mcols = [c for c in mcols if c <= pd.Period(args.p_to, "M")]
    all_m = sorted(c for c in sched.columns if isinstance(c, pd.Period))
    sched[all_m] = sched[all_m].fillna(0)
    sched["Total"] = sched[all_m].sum(axis=1).round(2)
    sched["Check"] = (sched["Amount"] - sched["Total"]).round(2)

    bal = sched[["Item", "Amount"]].copy()
    run = sched[all_m].cumsum(axis=1)
    for p in mcols:
        bal[p] = (sched["Amount"] - run[p]).round(2)

    show = sched[["Item", "Amount", "Start", "End"] + mcols + ["Total", "Check"]].copy()
    rename = {p: p.strftime("%b-%y") for p in all_m}
    journal = pd.DataFrame({"Month": [p.strftime("%Y-%m") for p in mcols],
                            "Dr Expense / Cr Prepayment": [round(sched[p].sum(), 2) for p in mcols]})
    with pd.ExcelWriter(args.out, engine="openpyxl") as xw:
        show.rename(columns=rename).to_excel(xw, sheet_name="Schedule", index=False)
        bal.rename(columns=rename).to_excel(xw, sheet_name="Balances", index=False)
        journal.to_excel(xw, sheet_name="Journal", index=False)

    wb = load_workbook(args.out)
    for ws in wb.worksheets:
        for c in ws[1]:
            c.font = Font(bold=True)
        for col in ws.columns:
            letter = get_column_letter(col[0].column)
            ws.column_dimensions[letter].width = 13 if col[0].column > 1 else 30
            for c in col[1:]:
                if isinstance(c.value, (int, float)):
                    c.number_format = "#,##0.00;[Red](#,##0.00)"
        ws.freeze_panes = "B2"
    wb.save(args.out)

    print(f"Items: {len(sched)}  Months: {len(all_m)}  Rows not balancing: {(sched['Check'] != 0).sum()}")
    if problems:
        print("Skipped (missing/invalid amount or dates):", ", ".join(problems))
    print(f"Saved: {args.out}")


if __name__ == "__main__":
    main()
