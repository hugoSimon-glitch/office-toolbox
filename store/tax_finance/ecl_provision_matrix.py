#!/usr/bin/env python3
"""壞帳撥備矩陣 ECL 預期信用損失 (covers py2_acc_06)

Simplified approach (HKFRS 9 / IFRS 9 provision matrix) for trade receivables.

Input : 1. open receivables (Excel/CSV) with Customer, Amount and EITHER
           Days Overdue OR Due Date (then give --as-at)
        2. loss rates by bucket, either --rates-file (Excel/CSV with
           From Days, To Days, Loss Rate %) or on the command line:
           --rates "current=0.5,1-30=1.5,31-60=4,61-90=10,91-180=30,181+=60"
           ("current" means not yet due / 0 days overdue or less)
        Optional column "Specific %" overrides the matrix rate for that row
        (for customers assessed individually, e.g. in liquidation = 100).
Output: Excel with "Detail" (bucket, rate, ECL per invoice), "Matrix"
        (balance, rate, ECL per bucket), "By customer", and "Journal"
        (movement vs --opening allowance).

Example
    python ecl_provision_matrix.py --input ar_open.xlsx --as-at 2026-12-31
    python ecl_provision_matrix.py --input ar_open.xlsx --rates "current=1,1-90=5,91+=50" --opening 120000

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

DEFAULT = "current=0.5,1-30=1.5,31-60=4,61-90=10,91-180=30,181+=60"


def parse_rates(text):
    out = []
    for part in text.split(","):
        k, v = part.split("=")
        k = k.strip().lower()
        if k == "current":
            lo, hi = -10**9, 0
        elif k.endswith("+"):
            lo, hi = int(k[:-1]), 10**9
        else:
            lo, hi = (int(x) for x in k.split("-"))
        out.append((lo, hi, float(v), k))
    return out


def to_date(series):
    """Parse dates: ISO (2026-12-31) first, then day-first (31/12/2026)."""
    s = series.astype(str).str.strip()
    iso = pd.to_datetime(s.where(s.str.match(r"^\d{4}-\d{1,2}-\d{1,2}")), errors="coerce", format="%Y-%m-%d")
    iso = iso.fillna(pd.to_datetime(s.where(s.str.match(r"^\d{4}-\d{1,2}-\d{1,2}")).str[:10], errors="coerce", format="%Y-%m-%d"))
    rest = pd.to_datetime(s.where(iso.isna()), errors="coerce", dayfirst=True, format="mixed")
    return iso.fillna(rest)


def main():
    ap = argparse.ArgumentParser(description="ECL provision matrix")
    ap.add_argument("--input", required=True)
    ap.add_argument("--as-at")
    ap.add_argument("--rates", default=DEFAULT)
    ap.add_argument("--rates-file")
    ap.add_argument("--cust-col", default="Customer")
    ap.add_argument("--amt-col", default="Amount")
    ap.add_argument("--days-col", default="Days Overdue")
    ap.add_argument("--due-col", default="Due Date")
    ap.add_argument("--opening", type=float, help="loss allowance brought forward")
    ap.add_argument("--out")
    a = ap.parse_args()
    df = read_table(a.input)
    if a.rates_file:
        rf = read_table(a.rates_file)
        rates = [(int(r["From Days"]), int(r["To Days"]), float(r["Loss Rate %"]),
                  f"{int(r['From Days'])}-{int(r['To Days'])}") for _, r in rf.iterrows()]
    else:
        rates = parse_rates(a.rates)
    if a.days_col in df:
        days = pd.to_numeric(df[a.days_col], errors="coerce")
    else:
        if not a.as_at:
            ap.error("give --as-at when the file has Due Date instead of Days Overdue")
        days = (pd.Timestamp(a.as_at) - to_date(df[a.due_col])).dt.days
    df["Days Overdue"] = days
    df[a.amt_col] = pd.to_numeric(df[a.amt_col], errors="coerce").fillna(0)
    bucket, rate = [], []
    for d in days:
        hit = next((r for r in rates if pd.notna(d) and r[0] <= d <= r[1]), None)
        bucket.append(hit[3] if hit else "NO BUCKET")
        rate.append(hit[2] if hit else None)
    df["Bucket"], df["Loss Rate %"] = bucket, rate
    if "Specific %" in df:
        sp = pd.to_numeric(df["Specific %"], errors="coerce")
        df["Loss Rate %"] = sp.where(sp.notna(), df["Loss Rate %"])
        df.loc[sp.notna(), "Bucket"] = "Specific"
    df["ECL"] = (df[a.amt_col] * df["Loss Rate %"].fillna(0) / 100).round(2)
    order = [r[3] for r in rates] + ["Specific", "NO BUCKET"]
    mat = df.groupby("Bucket", as_index=False).agg(Balance=(a.amt_col, "sum"), ECL=("ECL", "sum"))
    mat["Effective Rate %"] = (mat["ECL"] / mat["Balance"] * 100).round(2)
    mat["_o"] = mat["Bucket"].map({b: i for i, b in enumerate(order)})
    mat = mat.sort_values("_o").drop(columns="_o")
    mat.loc[len(mat)] = ["TOTAL", round(mat["Balance"].sum(), 2), round(mat["ECL"].sum(), 2),
                         round(mat["ECL"].sum() / mat["Balance"].sum() * 100, 2) if mat["Balance"].sum() else 0]
    cust = df.groupby(a.cust_col, as_index=False).agg(Balance=(a.amt_col, "sum"), ECL=("ECL", "sum"))
    total = round(df["ECL"].sum(), 2)
    jr = [{"Item": "Required loss allowance", "Amount": total}]
    if a.opening is not None:
        mv = round(total - a.opening, 2)
        jr += [{"Item": "Opening allowance", "Amount": a.opening},
               {"Item": "Dr Impairment loss / Cr Loss allowance" if mv >= 0
                else "Dr Loss allowance / Cr Impairment loss (reversal)", "Amount": abs(mv)}]
    out = a.out or str(default_out(Path(a.input), Path(a.input).stem + "_ECL.xlsx"))
    save_excel({"Detail": df, "Matrix": mat, "By customer": cust, "Journal": pd.DataFrame(jr)}, out,
               money_cols=(a.amt_col, "Balance", "ECL", "Amount"))
    print(f"ECL {total:,.2f} on balance {df[a.amt_col].sum():,.2f} -> {out}")


if __name__ == "__main__":
    main()
