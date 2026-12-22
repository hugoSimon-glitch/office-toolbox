#!/usr/bin/env python3
"""員工佣金 / 花紅階梯式計算器 (covers py2_acc_08)

Input : 1. sales file (Excel/CSV) with Employee and Sales (one row per employee,
           or many rows that are summed per employee)
        2. tiers, either --tiers "0:0,100000:2,300000:3.5,500000:5"
           (from-amount : rate %) or --tiers-file with columns From, Rate %
        --mode slab        whole sales amount at the rate of the highest tier reached
               progressive each part of sales at its own tier rate (like tax bands)
        --cap optional maximum commission per employee.
Output: Excel "Commission" (sales, tier reached, rate, commission, breakdown),
        "Tiers" (the table used) and "Total".

Example
    python commission_tiers.py --input sales_q4.xlsx --tiers "0:0,100000:2,300000:3.5"
    python commission_tiers.py --input sales.csv --tiers-file tiers.xlsx --mode progressive --cap 50000

Dependencies: pandas, openpyxl
"""
import argparse
import os
from pathlib import Path

import pandas as pd

def default_out(src, name):
    """Default output: PYSTORE_DATA_OUT when run from the toolbox, else next to the input."""
    return Path(os.environ.get("PYSTORE_DATA_OUT") or Path(src).parent) / name


def save_excel(sheets, out, money_cols=(), pct_cols=()):
    """Write {sheet name: DataFrame} to a formatted .xlsx (bold header, frozen row 1,
    auto column width, #,##0.00 on money columns, 0.0% on percent columns)."""
    from openpyxl.styles import Font
    from openpyxl.utils import get_column_letter
    with pd.ExcelWriter(out, engine="openpyxl") as xw:
        for name, df in sheets.items():
            df.to_excel(xw, sheet_name=name[:31], index=False)
            ws = xw.sheets[name[:31]]
            for i, col in enumerate(df.columns, 1):  # text starting with "=" stays text, never a formula
                if not pd.api.types.is_numeric_dtype(df[col]) and df[col].astype(str).str.startswith("=").any():
                    for cell in ws[get_column_letter(i)][1:]:
                        if isinstance(cell.value, str) and cell.value.startswith("="):
                            cell.data_type = "s"
            for c in ws[1]:
                c.font = Font(bold=True)
            ws.freeze_panes = "A2"
            for i, col in enumerate(df.columns, 1):
                letter = get_column_letter(i)
                width = max([len(str(col))] + [len(str(v)) for v in df[col].head(500)]) + 2
                ws.column_dimensions[letter].width = min(max(width, 8), 60)
                fmt = "#,##0.00" if col in money_cols else ("0.0%" if col in pct_cols else None)
                if fmt:
                    for cell in ws[letter][1:]:
                        cell.number_format = fmt
    return out


def read_table(path, sheet=None):
    """Read .xlsx/.xls/.csv into a DataFrame with stripped column names."""
    p = Path(path)
    if p.suffix.lower() in (".csv", ".txt"):
        df = pd.read_csv(p, encoding="utf-8-sig")
    else:
        df = pd.read_excel(p, sheet_name=sheet or 0)
    df.columns = [str(c).strip() for c in df.columns]
    return df


def calc(sales, tiers, mode):
    reached = [t for t in tiers if sales >= t[0]]
    if not reached:
        return 0.0, None, 0.0, ""
    top = reached[-1]
    if mode == "slab":
        return round(sales * top[1] / 100, 2), top[0], top[1], f"{sales:,.2f} x {top[1]}%"
    total, parts = 0.0, []
    for i, (lo, rate) in enumerate(tiers):
        hi = tiers[i + 1][0] if i + 1 < len(tiers) else float("inf")
        part = max(min(sales, hi) - lo, 0)
        if part > 0 and rate:
            total += part * rate / 100
            parts.append(f"{part:,.0f}x{rate}%")
    return round(total, 2), top[0], top[1], " + ".join(parts)


def main():
    ap = argparse.ArgumentParser(description="Tiered commission calculator")
    ap.add_argument("--input", required=True)
    ap.add_argument("--emp-col", default="Employee")
    ap.add_argument("--sales-col", default="Sales")
    ap.add_argument("--tiers")
    ap.add_argument("--tiers-file")
    ap.add_argument("--mode", choices=["slab", "progressive"], default="slab")
    ap.add_argument("--cap", type=float)
    ap.add_argument("--out")
    a = ap.parse_args()
    if a.tiers_file:
        tf = read_table(a.tiers_file)
        tiers = [(float(f), float(r)) for f, r in zip(tf["From"], tf["Rate %"])]
    elif a.tiers:
        tiers = [(float(x.split(":")[0]), float(x.split(":")[1])) for x in a.tiers.split(",")]
    else:
        ap.error("give --tiers or --tiers-file")
    tiers.sort()
    df = read_table(a.input)
    df[a.sales_col] = pd.to_numeric(df[a.sales_col], errors="coerce").fillna(0)
    s = df.groupby(a.emp_col, as_index=False)[a.sales_col].sum()
    rows = []
    for _, r in s.iterrows():
        com, tier, rate, how = calc(r[a.sales_col], tiers, a.mode)
        capped = ""
        if a.cap is not None and com > a.cap:
            com, capped = a.cap, "CAPPED"
        rows.append({"Employee": r[a.emp_col], "Sales": round(r[a.sales_col], 2), "Tier From": tier,
                     "Top Rate %": rate, "Commission": com, "Breakdown": how, "Note": capped})
    out = pd.DataFrame(rows)
    res = a.out or str(default_out(Path(a.input), Path(a.input).stem + "_commission.xlsx"))
    save_excel({"Commission": out, "Tiers": pd.DataFrame(tiers, columns=["From", "Rate %"]),
                "Total": pd.DataFrame([{"Mode": a.mode, "Employees": len(out),
                                        "Total Commission": round(out["Commission"].sum(), 2)}])},
               res, money_cols=("Sales", "Tier From", "Commission", "Total Commission", "From"))
    print(f"{len(out)} employees, commission {out['Commission'].sum():,.2f} ({a.mode}) -> {res}")


if __name__ == "__main__":
    main()
