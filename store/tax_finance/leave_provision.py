#!/usr/bin/env python3
"""應計薪金與年假撥備計算 Leave Provision (covers py2_acc_03)

Input : employee file (Excel/CSV) with columns
          Employee, Unused Days, Monthly Salary
        Optional column "Daily Rate" overrides the calculated daily rate
        (use it when you already have the 12-month average daily wage that the
        Employment Ordinance uses for annual leave pay).
        Daily rate = Monthly Salary x 12 / --divisor (default 365).
Output: Excel with "Provision" (daily rate, provision per employee), "Summary"
        (total, opening provision if given, movement) and "Check" (rows with
        negative days, missing salary, or days above --max-days).
        --opening gives last period's provision so the movement entry is shown:
          Dr Staff cost - leave pay / Cr Accrued leave pay (or the reverse).

Example
    python leave_provision.py --input leave.xlsx --as-at 2026-12-31
    python leave_provision.py --input leave.xlsx --divisor 260 --opening 85000 --max-days 30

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


def main():
    ap = argparse.ArgumentParser(description="Annual leave provision")
    ap.add_argument("--input", required=True)
    ap.add_argument("--emp-col", default="Employee")
    ap.add_argument("--days-col", default="Unused Days")
    ap.add_argument("--salary-col", default="Monthly Salary")
    ap.add_argument("--rate-col", default="Daily Rate")
    ap.add_argument("--divisor", type=float, default=365, help="days per year for daily rate (365 / 260 / 313)")
    ap.add_argument("--opening", type=float, help="provision at last period end")
    ap.add_argument("--max-days", type=float, default=40)
    ap.add_argument("--as-at", default="")
    ap.add_argument("--out")
    a = ap.parse_args()
    df = read_table(a.input)
    days = pd.to_numeric(df[a.days_col], errors="coerce")
    sal = pd.to_numeric(df[a.salary_col], errors="coerce") if a.salary_col in df else pd.Series([None] * len(df))
    rate = (sal * 12 / a.divisor).round(2)
    if a.rate_col in df:
        given = pd.to_numeric(df[a.rate_col], errors="coerce")
        rate = given.where(given.notna(), rate).round(2)
    out = pd.DataFrame({"Employee": df[a.emp_col], "Unused Days": days, "Monthly Salary": sal,
                        "Daily Rate": rate})
    out["Provision"] = (out["Unused Days"].fillna(0) * out["Daily Rate"].fillna(0)).round(2)
    chk = []
    for _, r in out.iterrows():
        if pd.isna(r["Daily Rate"]):
            chk.append({"Employee": r["Employee"], "Issue": "no salary / daily rate"})
        if pd.notna(r["Unused Days"]) and r["Unused Days"] < 0:
            chk.append({"Employee": r["Employee"], "Issue": "negative unused days"})
        if pd.notna(r["Unused Days"]) and r["Unused Days"] > a.max_days:
            chk.append({"Employee": r["Employee"], "Issue": f"unused days above {a.max_days:g}"})
    total = round(out["Provision"].sum(), 2)
    summ = [{"Item": f"Leave provision {a.as_at}".strip(), "Amount": total}]
    if a.opening is not None:
        mv = round(total - a.opening, 2)
        summ += [{"Item": "Opening provision", "Amount": a.opening},
                 {"Item": "Movement (Dr staff cost / Cr accrued leave pay)" if mv >= 0
                  else "Movement (Dr accrued leave pay / Cr staff cost)", "Amount": abs(mv)}]
    res = a.out or str(default_out(Path(a.input), Path(a.input).stem + "_leave_provision.xlsx"))
    save_excel({"Provision": out, "Summary": pd.DataFrame(summ),
                "Check": pd.DataFrame(chk) if chk else pd.DataFrame([{"Issue": "none"}])},
               res, money_cols=("Monthly Salary", "Daily Rate", "Provision", "Amount"))
    print(f"Total provision {total:,.2f} for {len(out)} staff, {len(chk)} issue(s) -> {res}")


if __name__ == "__main__":
    main()
