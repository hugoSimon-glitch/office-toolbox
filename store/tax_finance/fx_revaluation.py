#!/usr/bin/env python3
"""Month-end FX revaluation of foreign-currency balances (covers py_acc_06).

Input : 1. balances file (Excel/CSV): Account, Currency, FCY Balance, Book HKD
           (signed: Dr +, Cr -)
        2. rates file (Excel/CSV): Currency, Rate   (HKD per 1 unit, month-end close)
           or give rates on the command line: --rate USD=7.78 --rate EUR=8.45
Output: Excel with
          "Revaluation" - each account: rate, revalued HKD, unrealised gain/(loss)
          "By currency" - totals per currency
          "Journal"     - suggested entry: each account Dr/Cr the difference,
                          contra to the FX gain/loss account (--gl-account)
        HKD balances use rate 1; missing rates are flagged "NO RATE".

Example
    python fx_revaluation.py --balances fx_bal.xlsx --rates rates.xlsx --period 2026-12
    python fx_revaluation.py --balances fx_bal.xlsx --rate USD=7.7810 --rate RMB=1.0702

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


def main():
    ap = argparse.ArgumentParser(description="FX revaluation")
    ap.add_argument("--balances", required=True)
    ap.add_argument("--rates", help="file with Currency, Rate")
    ap.add_argument("--rate", action="append", default=[], help="CCY=rate, can repeat")
    ap.add_argument("--acct-col", default="Account")
    ap.add_argument("--ccy-col", default="Currency")
    ap.add_argument("--fcy-col", default="FCY Balance")
    ap.add_argument("--book-col", default="Book HKD")
    ap.add_argument("--base", default="HKD")
    ap.add_argument("--gl-account", default="Unrealised FX gain/loss")
    ap.add_argument("--period", default="")
    ap.add_argument("--out", default="FX_Revaluation.xlsx")
    args = ap.parse_args()

    rates = {args.base.upper(): 1.0}
    if args.rates:
        rt = read_table(args.rates)
        for _, r in rt.iterrows():
            v = pd.to_numeric(r.get("Rate"), errors="coerce")
            if pd.notna(v) and v > 0:
                rates[str(r.get("Currency")).strip().upper()] = float(v)
    for item in args.rate:
        ccy, val = item.split("=")
        rates[ccy.strip().upper()] = float(val)

    df = read_table(args.balances)
    for c in (args.acct_col, args.ccy_col, args.fcy_col, args.book_col):
        if c not in df.columns:
            raise SystemExit(f"Column '{c}' not found. Columns are: {list(df.columns)}")
    df["CCY"] = df[args.ccy_col].astype(str).str.strip().str.upper()
    df["FCY"] = pd.to_numeric(df[args.fcy_col], errors="coerce").fillna(0).round(2)
    df["Book"] = pd.to_numeric(df[args.book_col], errors="coerce").fillna(0).round(2)
    df["Closing Rate"] = df["CCY"].map(rates)
    df["Revalued HKD"] = (df["FCY"] * df["Closing Rate"]).round(2)
    df["FX Gain/(Loss)"] = (df["Revalued HKD"] - df["Book"]).round(2)
    df["Note"] = df["Closing Rate"].isna().map({True: "NO RATE", False: ""})

    rev = df[[args.acct_col, "CCY", "FCY", "Book", "Closing Rate", "Revalued HKD", "FX Gain/(Loss)", "Note"]]
    by_ccy = df.groupby("CCY", as_index=False)[["FCY", "Book", "Revalued HKD", "FX Gain/(Loss)"]].sum().round(2)

    jl = []
    for _, r in df[df["FX Gain/(Loss)"].fillna(0) != 0].iterrows():
        g = r["FX Gain/(Loss)"]
        jl.append({"Account": r[args.acct_col], "Debit": g if g > 0 else None, "Credit": -g if g < 0 else None,
                   "Narration": f"FX revaluation {args.period} {r['CCY']} @ {r['Closing Rate']}"})
    total = round(df["FX Gain/(Loss)"].sum(), 2)
    if total:
        jl.append({"Account": args.gl_account, "Debit": -total if total < 0 else None,
                   "Credit": total if total > 0 else None, "Narration": f"Unrealised FX {'gain' if total > 0 else 'loss'} {args.period}"})
    journal = pd.DataFrame(jl, columns=["Account", "Debit", "Credit", "Narration"])

    with pd.ExcelWriter(args.out, engine="openpyxl") as xw:
        rev.to_excel(xw, sheet_name="Revaluation", index=False)
        by_ccy.to_excel(xw, sheet_name="By currency", index=False)
        journal.to_excel(xw, sheet_name="Journal", index=False)
    wb = load_workbook(args.out)
    for ws in wb.worksheets:
        for c in ws[1]:
            c.font = Font(bold=True)
        for col in ws.columns:
            w = max(len(str(c.value)) if c.value is not None else 0 for c in col) + 2
            ws.column_dimensions[get_column_letter(col[0].column)].width = min(max(w, 11), 50)
            for c in col[1:]:
                if isinstance(c.value, float):
                    c.number_format = "0.000000" if ws[1][c.column - 1].value == "Closing Rate" else "#,##0.00;[Red](#,##0.00)"
    wb.save(args.out)

    print(f"Accounts: {len(df)}  Missing rates: {(df['Note'] == 'NO RATE').sum()}")
    print(f"Total unrealised FX gain/(loss): {total:,.2f}")
    print(f"Saved: {args.out}")


if __name__ == "__main__":
    main()
