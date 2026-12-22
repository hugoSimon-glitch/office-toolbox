#!/usr/bin/env python3
"""Journal entry Debit = Credit check per voucher (covers py_acc_05).

Input : ERP journal export (Excel/CSV). Either
          * separate Debit and Credit columns (default: Debit, Credit), or
          * one signed amount column: --amount-col Amount (Dr +, Cr -)
        grouped by the voucher / journal number (default column: Journal No).
Output: Excel with
          "Unbalanced"  - journals where Dr <> Cr, with the difference
          "Summary"     - every journal: lines, total Dr, total Cr, diff, status
          "Lines"       - all lines with the journal status added

Example
    python je_balance_check.py --input je_dec.xlsx
    python je_balance_check.py --input gl.csv --journal-col Voucher --amount-col Amount

Dependencies: pandas, openpyxl
"""
import argparse
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter


def read_table(path, sheet=None):
    path = Path(path)
    if path.suffix.lower() in (".csv", ".txt"):
        return pd.read_csv(path)
    return pd.read_excel(path, sheet_name=sheet or 0)


def main():
    ap = argparse.ArgumentParser(description="JE debit = credit check")
    ap.add_argument("--input", required=True)
    ap.add_argument("--sheet")
    ap.add_argument("--journal-col", default="Journal No")
    ap.add_argument("--debit-col", default="Debit")
    ap.add_argument("--credit-col", default="Credit")
    ap.add_argument("--amount-col", help="use one signed amount column instead of Debit/Credit")
    ap.add_argument("--tolerance", type=float, default=0.005)
    ap.add_argument("--out", default="JE_Balance_Check.xlsx")
    args = ap.parse_args()

    df = read_table(args.input, args.sheet)
    if args.journal_col not in df.columns:
        raise SystemExit(f"Column '{args.journal_col}' not found. Columns are: {list(df.columns)}")
    df = df[df[args.journal_col].notna()].copy()
    df["_jnl"] = df[args.journal_col].astype(str).str.strip().str.replace(r"\.0$", "", regex=True)
    if args.amount_col:
        a = pd.to_numeric(df[args.amount_col], errors="coerce").fillna(0)
        df["_dr"], df["_cr"] = a.clip(lower=0), (-a).clip(lower=0)
    else:
        for c in (args.debit_col, args.credit_col):
            if c not in df.columns:
                raise SystemExit(f"Column '{c}' not found (or use --amount-col).")
        df["_dr"] = pd.to_numeric(df[args.debit_col], errors="coerce").fillna(0)
        df["_cr"] = pd.to_numeric(df[args.credit_col], errors="coerce").fillna(0)

    s = df.groupby("_jnl", sort=False).agg(Lines=("_dr", "size"), Total_Dr=("_dr", "sum"), Total_Cr=("_cr", "sum"))
    s["Total_Dr"] = s["Total_Dr"].round(2)
    s["Total_Cr"] = s["Total_Cr"].round(2)
    s["Difference"] = (s["Total_Dr"] - s["Total_Cr"]).round(2)
    s["Status"] = s["Difference"].abs().le(args.tolerance).map({True: "BALANCED", False: "UNBALANCED"})
    s = s.reset_index().rename(columns={"_jnl": args.journal_col})

    lines = df.drop(columns=["_dr", "_cr"]).merge(
        s[[args.journal_col, "Status", "Difference"]].rename(columns={args.journal_col: "_jnl"}), on="_jnl", how="left"
    ).drop(columns="_jnl")
    bad = s[s["Status"] == "UNBALANCED"]

    with pd.ExcelWriter(args.out, engine="openpyxl") as xw:
        bad.to_excel(xw, sheet_name="Unbalanced", index=False)
        s.to_excel(xw, sheet_name="Summary", index=False)
        lines.to_excel(xw, sheet_name="Lines", index=False)
    wb = load_workbook(args.out)
    red = PatternFill("solid", fgColor="FFC7CE")
    for ws in wb.worksheets:
        hdr = [c.value for c in ws[1]]
        for c in ws[1]:
            c.font = Font(bold=True)
        st = hdr.index("Status") if "Status" in hdr else None
        for row in ws.iter_rows(min_row=2):
            if st is not None and row[st].value == "UNBALANCED":
                for c in row:
                    c.fill = red
            for c in row:
                if isinstance(c.value, float):
                    c.number_format = "#,##0.00;[Red]-#,##0.00"
        for col in ws.columns:
            w = max(len(str(c.value)) if c.value is not None else 0 for c in col) + 2
            ws.column_dimensions[get_column_letter(col[0].column)].width = min(max(w, 10), 40)
        ws.freeze_panes = "A2"
    wb.save(args.out)

    print(f"Journals: {len(s)}  Unbalanced: {len(bad)}  Total Dr {s['Total_Dr'].sum():,.2f}  Total Cr {s['Total_Cr'].sum():,.2f}")
    print(f"Saved: {args.out}")


if __name__ == "__main__":
    main()
