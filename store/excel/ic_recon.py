#!/usr/bin/env python3
"""Intercompany reconciliation (covers py_acc_01).

Compares the intercompany ledgers of two related companies by reference
number and lists one-sided entries and amount differences.

Input : two Excel/CSV files (or two sheets of one workbook) that each have
        a reference column and an amount column.
Output: Excel with sheets "Exceptions" (only problems) and "All" (every Ref).

Example
    python ic_recon.py --a CoA.xlsx --b CoB.xlsx --out IC_Diff.xlsx
    python ic_recon.py --a group.xlsx --sheet-a CoA --b group.xlsx --sheet-b CoB --b-sign -1

Assumptions (change with options)
    --ref-col  Ref      reference / invoice number column
    --amt-col  Amount   amount column
    --b-sign   1        use -1 if company B books the opposite sign
    Duplicate refs on the same side are summed first. Amounts rounded to 2 dp.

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


def norm_key(s: pd.Series) -> pd.Series:
    """Text key: strip spaces, drop a trailing '.0' that Excel adds to numbers."""
    return s.astype(str).str.strip().str.replace(r"\.0$", "", regex=True).str.upper()


def load_side(path, sheet, ref_col, amt_col, sign):
    df = read_table(path, sheet)
    missing = [c for c in (ref_col, amt_col) if c not in df.columns]
    if missing:
        raise SystemExit(f"{path}: column(s) not found: {missing}. Columns are: {list(df.columns)}")
    df = df[[ref_col, amt_col]].copy()
    df = df[df[ref_col].notna() & (df[ref_col].astype(str).str.strip() != "")]
    df["key"] = norm_key(df[ref_col])
    df["amt"] = pd.to_numeric(df[amt_col], errors="coerce").fillna(0) * sign
    return df.groupby("key", as_index=False)["amt"].sum()


def autofit(ws, money_cols=()):
    for col in ws.columns:
        width = max(len(str(c.value)) if c.value is not None else 0 for c in col) + 2
        ws.column_dimensions[get_column_letter(col[0].column)].width = min(max(width, 10), 60)
    for c in ws[1]:
        c.font = Font(bold=True)
    for col_idx in money_cols:
        for row in ws.iter_rows(min_row=2, min_col=col_idx, max_col=col_idx):
            row[0].number_format = "#,##0.00;[Red]-#,##0.00"


def main():
    ap = argparse.ArgumentParser(description="Intercompany reconciliation A vs B")
    ap.add_argument("--a", required=True, help="file for company A")
    ap.add_argument("--b", required=True, help="file for company B")
    ap.add_argument("--sheet-a")
    ap.add_argument("--sheet-b")
    ap.add_argument("--ref-col", default="Ref")
    ap.add_argument("--amt-col", default="Amount")
    ap.add_argument("--b-sign", type=float, default=1.0)
    ap.add_argument("--tolerance", type=float, default=0.005)
    ap.add_argument("--out", default="IC_Diff.xlsx")
    args = ap.parse_args()

    a = load_side(args.a, args.sheet_a, args.ref_col, args.amt_col, 1)
    b = load_side(args.b, args.sheet_b, args.ref_col, args.amt_col, args.b_sign)
    m = a.merge(b, on="key", how="outer", suffixes=("_A", "_B"), indicator=True)
    m["amt_A"] = m["amt_A"].round(2)
    m["amt_B"] = m["amt_B"].round(2)
    m["Difference"] = (m["amt_A"].fillna(0) - m["amt_B"].fillna(0)).round(2)

    def status(row):
        if row["_merge"] == "left_only":
            return "Unmatched - A only"
        if row["_merge"] == "right_only":
            return "Unmatched - B only"
        return "Amount mismatch" if abs(row["Difference"]) > args.tolerance else "Matched"

    m["Status"] = m.apply(status, axis=1)
    out = m.rename(columns={"key": "Ref", "amt_A": "A Amount", "amt_B": "B Amount"})[
        ["Ref", "A Amount", "B Amount", "Difference", "Status"]
    ].sort_values(["Status", "Ref"])
    exc = out[out["Status"] != "Matched"]

    with pd.ExcelWriter(args.out, engine="openpyxl") as xw:
        exc.to_excel(xw, sheet_name="Exceptions", index=False)
        out.to_excel(xw, sheet_name="All", index=False)

    wb = load_workbook(args.out)
    red = PatternFill("solid", fgColor="FFC7CE")
    for ws in wb.worksheets:
        autofit(ws, money_cols=(2, 3, 4))
        for row in ws.iter_rows(min_row=2):
            if row[4].value and row[4].value != "Matched":
                row[4].fill = red
    wb.save(args.out)

    print(f"Refs A: {len(a)}  Refs B: {len(b)}  Exceptions: {len(exc)}")
    print(f"Net difference: {out['Difference'].sum():,.2f}")
    print(f"Saved: {args.out}")


if __name__ == "__main__":
    main()
