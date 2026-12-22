#!/usr/bin/env python3
"""Month x category summary table with subtotals and grand totals (covers py_xl_08).

Input : transaction list (Excel/CSV) with a date, one or two category
        columns and an amount.
Output: Excel
          "Pivot"   rows = category (and sub-category with subtotals),
                    columns = months (yyyy-mm) [or quarters], Total column,
                    grand total row; subtotal rows bold
          "Data"    the cleaned rows used
Options
    --rows "Department"            one level
    --rows "Department,Account"    two levels -> subtotal per Department
    --period month|quarter|year
    --agg sum|count|mean

Example
    python pivot_summary.py --input gl_2026.xlsx --date-col Date --rows "Cost Centre" --value-col Amount
    python pivot_summary.py --input sales.csv --rows "Region,Product" --period quarter

Dependencies: pandas, openpyxl
"""
import argparse
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


def read_table(path, sheet=None):
    path = Path(path)
    if path.suffix.lower() in (".csv", ".txt"):
        return pd.read_csv(path)
    return pd.read_excel(path, sheet_name=sheet or 0)


def main():
    ap = argparse.ArgumentParser(description="Month x category pivot with subtotals")
    ap.add_argument("--input", required=True)
    ap.add_argument("--sheet")
    ap.add_argument("--date-col", default="Date")
    ap.add_argument("--rows", required=True, help="1 or 2 columns, comma separated")
    ap.add_argument("--value-col", default="Amount")
    ap.add_argument("--period", choices=["month", "quarter", "year"], default="month")
    ap.add_argument("--agg", choices=["sum", "count", "mean"], default="sum")
    ap.add_argument("--dayfirst", action="store_true")
    ap.add_argument("--out", default="Pivot_Summary.xlsx")
    a = ap.parse_args()

    df = read_table(a.input, a.sheet)
    rows = [r.strip() for r in a.rows.split(",") if r.strip()][:2]
    for c in rows + [a.date_col, a.value_col]:
        if c not in df.columns:
            raise SystemExit(f"Column '{c}' not found. Columns are: {list(df.columns)}")
    df["_d"] = pd.to_datetime(df[a.date_col], errors="coerce", dayfirst=a.dayfirst)
    df["_v"] = pd.to_numeric(df[a.value_col], errors="coerce")
    df = df[df["_d"].notna() & df["_v"].notna()].copy()
    freq = {"month": "M", "quarter": "Q", "year": "Y"}[a.period]
    df["Period"] = df["_d"].dt.to_period(freq).astype(str)
    for r in rows:
        df[r] = df[r].fillna("(blank)").astype(str)

    pv = pd.pivot_table(df, index=rows, columns="Period", values="_v", aggfunc=a.agg, fill_value=0)
    pv["Total"] = pv.sum(axis=1) if a.agg != "mean" else df.groupby(rows)["_v"].mean()
    pv = pv.round(2)

    out_rows = []
    if len(rows) == 2:
        for top, block in pv.groupby(level=0, sort=True):
            for (t, sub), vals in block.iterrows():
                out_rows.append([t, sub] + vals.tolist() + [False])
            sub_tot = block.sum() if a.agg != "mean" else block.mean()
            out_rows.append([f"{top} Subtotal", ""] + sub_tot.round(2).tolist() + [True])
    else:
        for k, vals in pv.iterrows():
            out_rows.append([k] + vals.tolist() + [False])
    grand = pv.sum() if a.agg != "mean" else pv.mean()
    out_rows.append(["Grand Total"] + ([""] if len(rows) == 2 else []) + grand.round(2).tolist() + [True])
    cols = rows + list(pv.columns) + ["_bold"]
    table = pd.DataFrame(out_rows, columns=cols)

    with pd.ExcelWriter(a.out, engine="openpyxl") as xw:
        table.drop(columns="_bold").to_excel(xw, sheet_name="Pivot", index=False)
        df.drop(columns=["_d", "_v"]).to_excel(xw, sheet_name="Data", index=False)
    wb = load_workbook(a.out)
    ws = wb["Pivot"]
    thin = Side(style="thin")
    for c in ws[1]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="D9D9D9")
    for i, bold in enumerate(table["_bold"], start=2):
        for c in ws[i]:
            if isinstance(c.value, (int, float)):
                c.number_format = "#,##0.00;[Red](#,##0.00)" if a.agg != "count" else "#,##0"
            if bold:
                c.font = Font(bold=True)
                c.border = Border(top=thin)
    for col in ws.columns:
        w = max(len(str(c.value)) if c.value is not None else 0 for c in col) + 2
        ws.column_dimensions[get_column_letter(col[0].column)].width = min(max(w, 11), 40)
    ws.freeze_panes = ws.cell(2, len(rows) + 1)
    wb.save(a.out)
    print(f"Rows used: {len(df)}  Periods: {pv.shape[1] - 1}  Grand total: {grand['Total']:,.2f}")
    print(f"Saved: {a.out}")


if __name__ == "__main__":
    main()
