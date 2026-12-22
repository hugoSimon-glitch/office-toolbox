#!/usr/bin/env python3
"""資料表異常數值偵測 Z-Score / IQR (covers py2_db_05)

Input : --db SQLite file (read-only) and either --table with --amount-col, or
        --query "SELECT ..." for your own selection.
        --group-col compares each amount only with others in its group
        (e.g. account or supplier), which finds "big for this supplier".
        --method zscore (|z| > --z, default 3) or iqr (outside Q1 - k*IQR ..
        Q3 + k*IQR, k = --k default 1.5) or both.
        Groups with fewer than --min-group rows are skipped (too few to judge).
Output: Excel (--out) with
          "Outliers" flagged rows with the group's mean, median, z-score, IQR limits
          "Groups"   statistics per group and number of outliers
          "All"      every row with its scores (for filtering yourself)

Example
    python amount_anomaly_detect.py --db ledger.db --table payments --amount-col amount --group-col method
    python amount_anomaly_detect.py --db ledger.db --query "SELECT * FROM invoices WHERE invoice_date >= '2026-07-01'" --amount-col total --method iqr

Dependencies: sqlite3, pandas, numpy (openpyxl to write Excel)
"""
import argparse
import sqlite3
from pathlib import Path

import numpy as np
import pandas as pd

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


def to_date(series):
    """Parse dates: ISO (2026-12-31) first, then day-first (31/12/2026)."""
    s = series.astype(str).str.strip()
    iso = pd.to_datetime(s.where(s.str.match(r"^\d{4}-\d{1,2}-\d{1,2}")), errors="coerce", format="%Y-%m-%d")
    iso = iso.fillna(pd.to_datetime(s.where(s.str.match(r"^\d{4}-\d{1,2}-\d{1,2}")).str[:10], errors="coerce", format="%Y-%m-%d"))
    rest = pd.to_datetime(s.where(iso.isna()), errors="coerce", dayfirst=True, format="mixed")
    return iso.fillna(rest)


def main():
    ap = argparse.ArgumentParser(description="Flag unusual amounts (z-score / IQR)")
    ap.add_argument("--db", required=True)
    ap.add_argument("--table")
    ap.add_argument("--query")
    ap.add_argument("--amount-col", required=True)
    ap.add_argument("--group-col")
    ap.add_argument("--method", choices=["zscore", "iqr", "both"], default="both")
    ap.add_argument("--z", type=float, default=3.0)
    ap.add_argument("--k", type=float, default=1.5)
    ap.add_argument("--min-group", type=int, default=8)
    ap.add_argument("--out", default="anomalies.xlsx")
    a = ap.parse_args()
    if not (a.table or a.query):
        ap.error("give --table or --query")
    con = sqlite3.connect(f"file:{Path(a.db).resolve().as_posix()}?mode=ro", uri=True)
    df = pd.read_sql_query(a.query or f'SELECT * FROM "{a.table}"', con)
    df["_amt"] = pd.to_numeric(df[a.amount_col], errors="coerce")
    g = a.group_col or "_all"
    if g == "_all":
        df["_all"] = "All"
    parts, stats = [], []
    for key, sub in df.groupby(g, dropna=False):
        x = sub["_amt"]
        st = {"Group": key, "Rows": len(sub), "Mean": x.mean(), "Std": x.std(ddof=0), "Median": x.median(),
              "Q1": x.quantile(0.25), "Q3": x.quantile(0.75)}
        st["IQR"] = st["Q3"] - st["Q1"]
        st["Low Limit"], st["High Limit"] = st["Q1"] - a.k * st["IQR"], st["Q3"] + a.k * st["IQR"]
        sub = sub.copy()
        if len(sub) < a.min_group:
            sub["Flag"] = "group too small"
            sub["Z"] = np.nan
        else:
            sub["Z"] = (x - st["Mean"]) / st["Std"] if st["Std"] else 0.0
            zf = sub["Z"].abs() > a.z
            qf = (x < st["Low Limit"]) | (x > st["High Limit"])
            use = zf if a.method == "zscore" else (qf if a.method == "iqr" else (zf | qf))
            sub["Flag"] = np.where(use, np.where(zf & qf, "Z+IQR", np.where(zf, "Z", "IQR")), "")
        for k in ("Mean", "Median", "Low Limit", "High Limit"):
            sub[f"Group {k}"] = st[k]
        st["Outliers"] = int((sub["Flag"].isin(["Z", "IQR", "Z+IQR"])).sum())
        parts.append(sub)
        stats.append(st)
    allr = pd.concat(parts).drop(columns=["_amt"] + (["_all"] if g == "_all" else []))
    allr["Z"] = allr["Z"].round(2)
    out = allr[allr["Flag"].isin(["Z", "IQR", "Z+IQR"])]
    gs = pd.DataFrame(stats).round(2)
    save_excel({"Outliers": out, "Groups": gs, "All": allr}, a.out,
               money_cols=(a.amount_col, "Group Mean", "Group Median", "Group Low Limit", "Group High Limit",
                           "Mean", "Std", "Median", "Q1", "Q3", "IQR", "Low Limit", "High Limit"))
    print(f"{len(df)} rows, {len(out)} outliers ({a.method}) -> {a.out}")


if __name__ == "__main__":
    main()
