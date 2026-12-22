#!/usr/bin/env python3
"""Budget vs Actual variance analysis (covers py_acc_07).

Input : either one file with Account, Budget, Actual columns, or two files
        (--budget and --actual), each with Account + Amount, joined by account.
        Optional column Type: "Revenue" lines are adverse when actual < budget;
        everything else is treated as cost (adverse when actual > budget).
Output: Excel "Variance" sheet with Variance, Variance %, Adverse?, Flag;
        rows that breach BOTH --pct and --amt are red, "Flagged" sheet lists them.

Example
    python budget_vs_actual.py --input bva_dec.xlsx --pct 10 --amt 5000
    python budget_vs_actual.py --budget budget.xlsx --actual tb_dec.xlsx --acct-col "Account Code"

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
    ap = argparse.ArgumentParser(description="Budget vs actual")
    ap.add_argument("--input", help="one file with Account, Budget, Actual")
    ap.add_argument("--budget", help="budget file (Account, Amount)")
    ap.add_argument("--actual", help="actual file (Account, Amount)")
    ap.add_argument("--acct-col", default="Account")
    ap.add_argument("--amount-col", default="Amount", help="amount column in --budget/--actual files")
    ap.add_argument("--type-col", default="Type")
    ap.add_argument("--pct", type=float, default=10.0, help="flag if |variance %%| >= this")
    ap.add_argument("--amt", type=float, default=1000.0, help="... and |variance| >= this")
    ap.add_argument("--out", default="Budget_vs_Actual.xlsx")
    args = ap.parse_args()

    if args.input:
        df = read_table(args.input)
        need = [args.acct_col, "Budget", "Actual"]
        miss = [c for c in need if c not in df.columns]
        if miss:
            raise SystemExit(f"Column(s) {miss} not found. Columns are: {list(df.columns)}")
    elif args.budget and args.actual:
        b = read_table(args.budget)
        a = read_table(args.actual)
        b["_k"] = b[args.acct_col].astype(str).str.strip()
        a["_k"] = a[args.acct_col].astype(str).str.strip()
        keep = ["_k"] + ([args.type_col] if args.type_col in b.columns else [])
        bb = b.groupby(keep, as_index=False)[args.amount_col].sum().rename(columns={args.amount_col: "Budget"})
        aa = a.groupby("_k", as_index=False)[args.amount_col].sum().rename(columns={args.amount_col: "Actual"})
        df = bb.merge(aa, on="_k", how="outer").rename(columns={"_k": args.acct_col})
    else:
        raise SystemExit("Give --input, or both --budget and --actual.")

    df["Budget"] = pd.to_numeric(df["Budget"], errors="coerce").fillna(0).round(2)
    df["Actual"] = pd.to_numeric(df["Actual"], errors="coerce").fillna(0).round(2)
    df["Variance"] = (df["Actual"] - df["Budget"]).round(2)
    df["Variance %"] = (df["Variance"] / df["Budget"].abs()).where(df["Budget"] != 0)
    is_rev = df[args.type_col].astype(str).str.upper().str.startswith("REV") if args.type_col in df.columns else False
    df["Adverse?"] = ((df["Variance"] < 0) & is_rev) | ((df["Variance"] > 0) & ~is_rev)
    pct_hit = df["Variance %"].abs().ge(args.pct / 100) | df["Variance %"].isna()
    df["Flag"] = df["Adverse?"] & df["Variance"].abs().ge(args.amt) & pct_hit
    df = df.sort_values("Variance", key=lambda s: s.abs(), ascending=False)

    with pd.ExcelWriter(args.out, engine="openpyxl") as xw:
        df.to_excel(xw, sheet_name="Variance", index=False)
        df[df["Flag"]].to_excel(xw, sheet_name="Flagged", index=False)
    wb = load_workbook(args.out)
    red = PatternFill("solid", fgColor="FFC7CE")
    for ws in wb.worksheets:
        hdr = [c.value for c in ws[1]]
        for c in ws[1]:
            c.font = Font(bold=True)
        fi = hdr.index("Flag")
        pi = hdr.index("Variance %")
        for row in ws.iter_rows(min_row=2):
            for c in row:
                if isinstance(c.value, float):
                    c.number_format = "#,##0.00;[Red]-#,##0.00"
            row[pi].number_format = "0.0%;[Red]-0.0%"
            if row[fi].value:
                for c in row:
                    c.fill = red
        for col in ws.columns:
            w = max(len(str(c.value)) if c.value is not None else 0 for c in col) + 2
            ws.column_dimensions[get_column_letter(col[0].column)].width = min(max(w, 10), 40)
        ws.freeze_panes = "B2"
    wb.save(args.out)

    print(f"Lines: {len(df)}  Flagged: {int(df['Flag'].sum())}  Total variance: {df['Variance'].sum():,.2f}")
    print(f"Saved: {args.out}")


if __name__ == "__main__":
    main()
