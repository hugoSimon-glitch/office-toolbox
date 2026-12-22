#!/usr/bin/env python3
"""Accrual vs next-month reversal tracker (covers py_acc_03).

Checks that every accrual booked this month is reversed next month, for
the same amount, and lists anything left over.

Input : one Excel/CSV of journal lines (both months) with columns
          Ref, Type, Date, Amount[, Description]
        Type = "Accrual" or "Reversal" (any text starting with ACC / REV)
        Ref  = the accrual reference used on both entries
        (Reversal amounts may be negative or positive - only size is compared.)
Output: Excel with
          "Not reversed"     accruals with no reversal yet (days outstanding)
          "Amount mismatch"  reversal amount <> accrual amount
          "Reversal only"    reversals with no matching accrual
          "All"              full match table

Example
    python accrual_reversal_tracker.py --input accruals_nov_dec.xlsx --as-at 2026-12-31
    python accrual_reversal_tracker.py --input je.csv --type-col "Entry Type" --max-days 30

Dependencies: pandas, openpyxl
"""
import argparse
from datetime import date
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


def main():
    ap = argparse.ArgumentParser(description="Accrual reversal tracker")
    ap.add_argument("--input", required=True)
    ap.add_argument("--sheet")
    ap.add_argument("--ref-col", default="Ref")
    ap.add_argument("--type-col", default="Type")
    ap.add_argument("--date-col", default="Date")
    ap.add_argument("--amt-col", default="Amount")
    ap.add_argument("--as-at", default=date.today().isoformat())
    ap.add_argument("--max-days", type=int, default=30, help="flag accruals older than this")
    ap.add_argument("--out", default="Accrual_Reversal_Check.xlsx")
    args = ap.parse_args()

    df = read_table(args.input, args.sheet)
    for c in (args.ref_col, args.type_col, args.date_col, args.amt_col):
        if c not in df.columns:
            raise SystemExit(f"Column '{c}' not found. Columns are: {list(df.columns)}")
    df["_ref"] = df[args.ref_col].astype(str).str.strip().str.upper().str.replace(r"\.0$", "", regex=True)
    df["_type"] = df[args.type_col].astype(str).str.strip().str.upper().str[:3]
    df["_amt"] = pd.to_numeric(df[args.amt_col], errors="coerce").fillna(0).abs().round(2)
    df["_date"] = pd.to_datetime(df[args.date_col], errors="coerce")

    acc = df[df["_type"] == "ACC"].groupby("_ref").agg(Accrual_Date=("_date", "min"), Accrual_Amount=("_amt", "sum"))
    rev = df[df["_type"] == "REV"].groupby("_ref").agg(Reversal_Date=("_date", "min"), Reversal_Amount=("_amt", "sum"))
    m = acc.join(rev, how="outer")
    as_at = pd.Timestamp(args.as_at)
    m["Difference"] = (m["Accrual_Amount"].fillna(0) - m["Reversal_Amount"].fillna(0)).round(2)
    m["Days Outstanding"] = (as_at - m["Accrual_Date"]).dt.days.where(m["Reversal_Amount"].isna())

    def status(r):
        if pd.isna(r["Reversal_Amount"]):
            return "NOT REVERSED - OVERDUE" if (r["Days Outstanding"] or 0) > args.max_days else "Not reversed"
        if pd.isna(r["Accrual_Amount"]):
            return "Reversal only"
        return "OK" if abs(r["Difference"]) < 0.005 else "Amount mismatch"

    m["Status"] = m.apply(status, axis=1)
    m = m.reset_index().rename(columns={"_ref": "Ref"})
    for c in ("Accrual_Date", "Reversal_Date"):
        m[c] = m[c].dt.date

    with pd.ExcelWriter(args.out, engine="openpyxl") as xw:
        m[m["Status"].str.startswith("NOT") | (m["Status"] == "Not reversed")].to_excel(xw, sheet_name="Not reversed", index=False)
        m[m["Status"] == "Amount mismatch"].to_excel(xw, sheet_name="Amount mismatch", index=False)
        m[m["Status"] == "Reversal only"].to_excel(xw, sheet_name="Reversal only", index=False)
        m.to_excel(xw, sheet_name="All", index=False)
    wb = load_workbook(args.out)
    for ws in wb.worksheets:
        for c in ws[1]:
            c.font = Font(bold=True)
        for col in ws.columns:
            w = max(len(str(c.value)) if c.value is not None else 0 for c in col) + 2
            ws.column_dimensions[get_column_letter(col[0].column)].width = min(max(w, 10), 40)
    wb.save(args.out)

    print(m["Status"].value_counts().to_string())
    print(f"Saved: {args.out}")


if __name__ == "__main__":
    main()
