#!/usr/bin/env python3
"""HK MPF mandatory contribution check for monthly payroll (covers idea_mpf_payroll).

Rules used (MPFA website, checked Dec 2026 - change the constants if the
levels are revised):
    relevant income (RI) minimum 7,100 / maximum 30,000 per month, rate 5%
    Employer (ER): 5% x min(RI, 30,000) - payable even when RI < 7,100
    Employee (EE): 0 when RI < 7,100, else 5% x min(RI, 30,000)  (max 1,500 each)
    EE contribution holiday: first 30 days of employment + rest of that wage
    period (calendar month assumed) -> expected EE = 0.
Not handled (flagged "CHECK"): part-month pro-rata levels, non-monthly
wage periods, voluntary contributions.

Input : payroll Excel/CSV with employee, relevant income, ER and EE as booked,
        optional employment start date.
Output: Excel copy with Expected ER / EE, differences and notes; sheet
        "Differences" lists only the rows that do not agree.

Example
    python mpf_check.py --input payroll_2026_12.xlsx --month 2026-12

Default columns (change with options): Employee, RI, ER, EE, Start Date

Dependencies: pandas, openpyxl
"""
import argparse
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

MIN_RI = 7100
MAX_RI = 30000
RATE = 0.05
TOL = 0.01


def read_table(path, sheet=None):
    path = Path(path)
    if path.suffix.lower() in (".csv", ".txt"):
        return pd.read_csv(path)
    return pd.read_excel(path, sheet_name=sheet or 0)


def num(v):
    v = pd.to_numeric(v, errors="coerce")
    return 0.0 if pd.isna(v) else round(float(v), 2)


def expected(ri, start, p_start, p_end):
    notes = []
    er = round(min(ri, MAX_RI) * RATE, 2)
    if ri < MIN_RI:
        ee = 0.0
        notes.append(f"RI below {MIN_RI:,}: EE nil")
    else:
        ee = round(min(ri, MAX_RI) * RATE, 2)
    if pd.notna(start):
        if start > p_end:
            return 0.0, 0.0, "Starts after this month"
        if p_start <= start + pd.Timedelta(days=29):
            ee = 0.0
            notes.append("EE 30-day holiday")
        if start > p_start:
            notes.append("CHECK: part month (pro-rata levels)")
    return er, ee, "; ".join(notes)


def main():
    ap = argparse.ArgumentParser(description="HK MPF contribution check")
    ap.add_argument("--input", required=True)
    ap.add_argument("--sheet")
    ap.add_argument("--month", required=True, help="payroll month yyyy-mm")
    ap.add_argument("--emp-col", default="Employee")
    ap.add_argument("--ri-col", default="RI")
    ap.add_argument("--er-col", default="ER")
    ap.add_argument("--ee-col", default="EE")
    ap.add_argument("--start-col", default="Start Date", help="optional; ignored if missing")
    ap.add_argument("--out")
    args = ap.parse_args()

    df = read_table(args.input, args.sheet)
    for c in (args.emp_col, args.ri_col, args.er_col, args.ee_col):
        if c not in df.columns:
            raise SystemExit(f"Column '{c}' not found. Columns are: {list(df.columns)}")
    p_start = pd.Timestamp(args.month + "-01")
    p_end = p_start + pd.offsets.MonthEnd(0)
    starts = pd.to_datetime(df[args.start_col], errors="coerce") if args.start_col in df.columns else pd.Series(pd.NaT, index=df.index)

    rows = []
    for i, r in df.iterrows():
        ri = pd.to_numeric(r[args.ri_col], errors="coerce")
        if pd.isna(ri):
            rows.append((None, None, None, None, "No relevant income"))
            continue
        er, ee, note = expected(float(ri), starts[i], p_start, p_end)
        rec_er = num(r[args.er_col])
        rec_ee = num(r[args.ee_col])
        rows.append((er, ee, round(rec_er - er, 2), round(rec_ee - ee, 2), note))

    res = pd.DataFrame(rows, columns=["Expected ER", "Expected EE", "ER Diff", "EE Diff", "Note"], index=df.index)
    out_df = pd.concat([df, res], axis=1)
    bad = out_df[(out_df["ER Diff"].abs() > TOL) | (out_df["EE Diff"].abs() > TOL)]

    out = args.out or f"MPF_Check_{p_start:%Y%m}.xlsx"
    with pd.ExcelWriter(out, engine="openpyxl") as xw:
        out_df.to_excel(xw, sheet_name="Payroll", index=False)
        bad.to_excel(xw, sheet_name="Differences", index=False)

    wb = load_workbook(out)
    red = PatternFill("solid", fgColor="FFC7CE")
    amber = PatternFill("solid", fgColor="FFEB9C")
    for ws in wb.worksheets:
        hdr = [c.value for c in ws[1]]
        for c in ws[1]:
            c.font = Font(bold=True)
        for row in ws.iter_rows(min_row=2):
            vals = dict(zip(hdr, [c.value for c in row]))
            fill = None
            if any(abs(vals.get(k) or 0) > TOL for k in ("ER Diff", "EE Diff")):
                fill = red
            elif "CHECK" in str(vals.get("Note") or ""):
                fill = amber
            if fill:
                for c in row:
                    c.fill = fill
        for col in ws.columns:
            w = max(len(str(c.value)) if c.value is not None else 0 for c in col) + 2
            ws.column_dimensions[get_column_letter(col[0].column)].width = min(max(w, 10), 45)
    wb.save(out)

    print(f"Payroll month {p_start:%Y-%m}: {len(df)} employee(s), {len(bad)} with differences")
    print(f"Expected ER total {res['Expected ER'].sum():,.2f}  EE total {res['Expected EE'].sum():,.2f}")
    print(f"Saved: {out}")


if __name__ == "__main__":
    main()
