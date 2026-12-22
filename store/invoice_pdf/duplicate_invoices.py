#!/usr/bin/env python3
"""Possible duplicate AP invoices / expense claims (covers idea_dup_check).

Two tests:
  1. same vendor + same invoice number   (spaces, "-", "/", "." and case ignored)
  2. same vendor + same date + same amount (2 dp)
Optional --near-days N: also flags same vendor + same amount within N days
(catches an invoice keyed twice with a typo in the date).

Input : AP ledger / expense claim list (Excel or CSV)
Output: Excel with "Suspects" (every suspect row, grouped, with the rule and
        a group number) and "All" (all rows with a flag column).

Example
    python duplicate_invoices.py --input ap_2026.xlsx
    python duplicate_invoices.py --input claims.csv --vendor-col Claimant --inv-col "Receipt No" --near-days 3

Default columns: Vendor, Invoice, Date, Amount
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


def norm(s):
    return (s.astype(str).str.upper().str.replace(r"\.0$", "", regex=True)
            .str.replace(r"[\s\-/.\u00a0]", "", regex=True))


def main():
    ap = argparse.ArgumentParser(description="Duplicate invoice detector")
    ap.add_argument("--input", required=True)
    ap.add_argument("--sheet")
    ap.add_argument("--vendor-col", default="Vendor")
    ap.add_argument("--inv-col", default="Invoice")
    ap.add_argument("--date-col", default="Date")
    ap.add_argument("--amt-col", default="Amount")
    ap.add_argument("--near-days", type=int, default=0)
    ap.add_argument("--dayfirst", action="store_true")
    ap.add_argument("--out", default="Duplicate_Invoices.xlsx")
    args = ap.parse_args()

    df = read_table(args.input, args.sheet)
    for c in (args.vendor_col, args.amt_col):
        if c not in df.columns:
            raise SystemExit(f"Column '{c}' not found. Columns are: {list(df.columns)}")
    df = df.reset_index(drop=True)
    df.insert(0, "Source Row", df.index + 2)          # Excel row number (header = row 1)
    v = norm(df[args.vendor_col])
    amt = pd.to_numeric(df[args.amt_col], errors="coerce").round(2)
    dt = pd.to_datetime(df[args.date_col], errors="coerce", dayfirst=args.dayfirst) if args.date_col in df.columns else pd.Series(pd.NaT, index=df.index)
    rules = pd.Series("", index=df.index)
    group = pd.Series("", index=df.index)

    def mark(mask_keys, label, tag):
        keys = mask_keys.dropna()
        dup = keys[keys.duplicated(keep=False)]
        for gi, (_, idx) in enumerate(dup.groupby(dup).groups.items(), start=1):
            for i in idx:
                rules[i] = (rules[i] + " / " if rules[i] else "") + label
                group[i] = (group[i] + " " if group[i] else "") + f"{tag}{gi}"

    if args.inv_col in df.columns:
        inv = norm(df[args.inv_col])
        k1 = (v + "|" + inv).where((v != "NAN") & (inv != "NAN") & (inv != ""))
        mark(k1, "Same vendor + invoice no.", "I")
    k2 = (v + "|" + dt.dt.strftime("%Y%m%d") + "|" + amt.map("{:.2f}".format)).where(dt.notna() & amt.notna())
    mark(k2, "Same vendor + date + amount", "D")

    if args.near_days > 0:
        tmp = pd.DataFrame({"v": v, "amt": amt, "dt": dt}).dropna().sort_values(["v", "amt", "dt"])
        gi = 0
        for _, g in tmp.groupby(["v", "amt"]):
            if len(g) < 2:
                continue
            gap = g["dt"].diff().dt.days
            close = gap.le(args.near_days) & gap.gt(0)
            for pos in range(1, len(g)):
                if close.iloc[pos]:
                    gi += 1
                    for i in (g.index[pos - 1], g.index[pos]):
                        if "near" not in rules[i]:
                            rules[i] = (rules[i] + " / " if rules[i] else "") + f"Same vendor + amount within {args.near_days} days (near)"
                            group[i] = (group[i] + " " if group[i] else "") + f"N{gi}"

    df["Dup Rule"] = rules
    df["Dup Group"] = group
    sus = df[df["Dup Rule"] != ""].copy()
    sus["_k"] = sus["Dup Group"].str.split().str[0]
    sus = sus.sort_values(["_k", "Source Row"]).drop(columns="_k")

    with pd.ExcelWriter(args.out, engine="openpyxl") as xw:
        sus.to_excel(xw, sheet_name="Suspects", index=False)
        df.to_excel(xw, sheet_name="All", index=False)
    wb = load_workbook(args.out)
    orange = PatternFill("solid", fgColor="FABF8F")
    for ws in wb.worksheets:
        for c in ws[1]:
            c.font = Font(bold=True)
        rule_col = [c.value for c in ws[1]].index("Dup Rule")
        for row in ws.iter_rows(min_row=2):
            if row[rule_col].value:
                for c in row:
                    c.fill = orange
        for col in ws.columns:
            w = max(len(str(c.value)) if c.value is not None else 0 for c in col) + 2
            ws.column_dimensions[get_column_letter(col[0].column)].width = min(max(w, 8), 50)
        ws.freeze_panes = "A2"
    wb.save(args.out)

    print(f"Rows checked: {len(df)}  Suspect rows: {len(sus)}")
    print(f"Saved: {args.out}")


if __name__ == "__main__":
    main()
