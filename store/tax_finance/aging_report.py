#!/usr/bin/env python3
"""AR / AP aging report 0-30 / 31-60 / 61-90 / 90+ (covers idea_ar_aging, py_acc_02).

Input : Excel/CSV of open (unpaid) invoices with at least
        party, invoice number, invoice date (or due date) and open amount.
Output: Excel with sheets
        "Summary"  - one row per customer / vendor, amount per bucket, total
        "Detail"   - every invoice with days and bucket
        "Over90"   - invoices older than 90 days

Example
    python aging_report.py --type AR --input open_ar.xlsx --as-at 2026-12-31
    python aging_report.py --type AP --input open_ap.csv --age-from due --date-col "Due Date"

Assumptions (change with options)
    --party-col  Party       customer (AR) or vendor (AP) name
    --inv-col    Invoice     invoice number
    --date-col   Date        date used for ageing
    --amt-col    Amount      open amount (credit notes negative)
    --age-from   invoice     "invoice" = days since the date;
                             "due" = days past the due date (not-yet-due -> "Current")
    Buckets: 0-30, 31-60, 61-90, 90+ (edit BUCKETS below).

Dependencies: pandas, openpyxl
"""
import argparse
from datetime import date
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

BUCKETS = [(0, 30, "0-30"), (31, 60, "31-60"), (61, 90, "61-90"), (91, 10**6, "90+")]


def read_table(path, sheet=None):
    path = Path(path)
    if path.suffix.lower() in (".csv", ".txt"):
        return pd.read_csv(path)
    return pd.read_excel(path, sheet_name=sheet or 0)


def bucket(days, age_from):
    if pd.isna(days):
        return "No date"
    if age_from == "due" and days <= 0:
        return "Current"
    days = max(days, 0)
    for lo, hi, name in BUCKETS:
        if lo <= days <= hi:
            return name
    return "90+"


def format_book(path):
    wb = load_workbook(path)
    for ws in wb.worksheets:
        for c in ws[1]:
            c.font = Font(bold=True)
        for col in ws.columns:
            letter = get_column_letter(col[0].column)
            width = max(len(str(c.value)) if c.value is not None else 0 for c in col) + 2
            ws.column_dimensions[letter].width = min(max(width, 10), 50)
            if any(isinstance(c.value, float) for c in col[1:]):
                for c in col[1:]:
                    c.number_format = "#,##0.00;[Red](#,##0.00)"
        ws.freeze_panes = "A2"
    wb.save(path)


def main():
    ap = argparse.ArgumentParser(description="AR / AP aging report")
    ap.add_argument("--type", choices=["AR", "AP"], default="AR")
    ap.add_argument("--input", required=True)
    ap.add_argument("--sheet")
    ap.add_argument("--as-at", default=date.today().isoformat(), help="yyyy-mm-dd (default today)")
    ap.add_argument("--party-col", default="Party")
    ap.add_argument("--inv-col", default="Invoice")
    ap.add_argument("--date-col", default="Date")
    ap.add_argument("--amt-col", default="Amount")
    ap.add_argument("--age-from", choices=["invoice", "due"], default="invoice")
    ap.add_argument("--dayfirst", action="store_true", help="text dates are DD/MM/YYYY")
    ap.add_argument("--out")
    args = ap.parse_args()

    df = read_table(args.input, args.sheet)
    need = [args.party_col, args.inv_col, args.date_col, args.amt_col]
    missing = [c for c in need if c not in df.columns]
    if missing:
        raise SystemExit(f"Column(s) not found: {missing}. Columns are: {list(df.columns)}")

    as_at = pd.Timestamp(args.as_at)
    df = df[need].copy()
    df.columns = ["Party", "Invoice", "Date", "Amount"]
    df["Date"] = pd.to_datetime(df["Date"], errors="coerce", dayfirst=args.dayfirst)
    df["Amount"] = pd.to_numeric(df["Amount"], errors="coerce").fillna(0).round(2)
    df = df[df["Amount"] != 0]
    df["Days"] = (as_at - df["Date"]).dt.days
    df["Bucket"] = df["Days"].apply(lambda d: bucket(d, args.age_from))

    order = (["Current"] if args.age_from == "due" else []) + [b[2] for b in BUCKETS] + ["No date"]
    summary = df.pivot_table(index="Party", columns="Bucket", values="Amount", aggfunc="sum", fill_value=0)
    summary = summary.reindex(columns=[c for c in order if c in summary.columns])
    summary["Total"] = summary.sum(axis=1)
    summary = summary.sort_values("Total", ascending=False).round(2)
    summary.loc["TOTAL"] = summary.sum().round(2)

    out = args.out or f"{args.type}_Aging_{as_at:%Y%m%d}.xlsx"
    detail = df.sort_values(["Party", "Date"])
    detail["Date"] = detail["Date"].dt.date
    with pd.ExcelWriter(out, engine="openpyxl") as xw:
        summary.reset_index().to_excel(xw, sheet_name="Summary", index=False)
        detail.to_excel(xw, sheet_name="Detail", index=False)
        detail[detail["Bucket"] == "90+"].to_excel(xw, sheet_name="Over90", index=False)
    format_book(out)

    total = summary.loc["TOTAL"]
    print(f"{args.type} aging as at {as_at:%Y-%m-%d}: {len(df)} open item(s), total {total['Total']:,.2f}")
    for col in summary.columns[:-1]:
        print(f"  {col:>8}: {total[col]:>15,.2f}")
    print(f"Saved: {out}")


if __name__ == "__main__":
    main()
