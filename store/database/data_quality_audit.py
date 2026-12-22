#!/usr/bin/env python3
"""Column-by-column data quality audit of a CSV / Excel file or SQLite table (covers py_db_05).

For each column:
  * inferred type (number / date / text / mixed), % numbers, % dates
  * NULL / blank count and %, distinct values, duplicate values
  * min, max, mean, median for numbers; earliest / latest for dates
  * outliers: values outside Q1 - 3*IQR .. Q3 + 3*IQR (count + examples)
  * values with leading / trailing spaces, text numbers in a number column
  * top 5 most frequent values
Flags (column "Check"): HIGH NULLS (>= --null-pct), MIXED TYPES, OUTLIERS,
SPACES, ALL SAME VALUE, POSSIBLE KEY (all distinct).
Output: Data_Quality.xlsx with "Columns" (one row per column) and
        "Outliers" (rows that hit the outlier rule, with row number).

Example
    python data_quality_audit.py --input vendor_master.csv
    python data_quality_audit.py --db finance.db --table gl --null-pct 20

Dependencies: sqlite3, pandas
"""
import argparse
import sqlite3
from pathlib import Path

import pandas as pd


def main():
    ap = argparse.ArgumentParser(description="Data quality audit")
    ap.add_argument("--input")
    ap.add_argument("--sheet")
    ap.add_argument("--db")
    ap.add_argument("--table")
    ap.add_argument("--null-pct", type=float, default=10.0)
    ap.add_argument("--out", default="Data_Quality.xlsx")
    a = ap.parse_args()

    if a.input:
        p = Path(a.input)
        df = pd.read_csv(p, dtype=str, keep_default_na=False) if p.suffix.lower() == ".csv" else \
            pd.read_excel(p, sheet_name=a.sheet or 0, dtype=str, keep_default_na=False)
        src = p.name
    elif a.db and a.table:
        with sqlite3.connect(a.db) as c:
            df = pd.read_sql_query(f'SELECT * FROM "{a.table}"', c).astype(str).replace({"None": "", "nan": ""})
        src = f"{a.db}:{a.table}"
    else:
        raise SystemExit("Give --input, or --db and --table")

    n = len(df)
    rows, outl = [], []
    for col in df.columns:
        s = df[col].astype(str)
        blank = s.str.strip().isin(["", "nan", "NaN", "None", "NULL", "null"])
        vals = s[~blank]
        nums = pd.to_numeric(vals.str.replace(",", "", regex=False), errors="coerce")
        dates = pd.to_datetime(vals, errors="coerce", format="mixed") if len(vals) else pd.Series(dtype="datetime64[ns]")
        pn = nums.notna().mean() * 100 if len(vals) else 0
        pd_ = dates.notna().mean() * 100 if len(vals) else 0
        typ = "number" if pn >= 95 else ("date" if pd_ >= 95 else ("text" if pn < 5 and pd_ < 5 else "mixed"))
        r = {"Column": col, "Type": typ, "% numeric": round(pn, 1), "% date": round(pd_, 1),
             "Blank": int(blank.sum()), "Blank %": round(blank.mean() * 100, 1) if n else 0,
             "Distinct": int(vals.nunique()), "Duplicated values": int(vals.duplicated().sum()),
             "Leading/trailing spaces": int((vals != vals.str.strip()).sum()),
             "Top 5": "; ".join(f"{k} ({v})" for k, v in vals.value_counts().head(5).items())}
        checks = []
        if typ == "number":
            x = nums.dropna()
            r.update({"Min": x.min(), "Max": x.max(), "Mean": round(x.mean(), 2), "Median": x.median()})
            q1, q3 = x.quantile(0.25), x.quantile(0.75)
            iqr = q3 - q1
            if iqr > 0:
                mask = (nums < q1 - 3 * iqr) | (nums > q3 + 3 * iqr)
                r["Outliers"] = int(mask.sum())
                if mask.any():
                    checks.append("OUTLIERS")
                    for idx in nums[mask].index[:200]:
                        outl.append({"Column": col, "Row": idx + 2, "Value": df.at[idx, col]})
            r["Text numbers (with commas)"] = int(vals.str.contains(",").sum())
        elif typ == "date":
            x = dates.dropna()
            r.update({"Min": x.min().date() if len(x) else None, "Max": x.max().date() if len(x) else None})
        if r["Blank %"] >= a.null_pct:
            checks.append("HIGH NULLS")
        if typ == "mixed":
            checks.append("MIXED TYPES")
        if r["Leading/trailing spaces"]:
            checks.append("SPACES")
        if r["Distinct"] == 1 and n > 1:
            checks.append("ALL SAME VALUE")
        if r["Distinct"] == n and n > 1 and r["Blank"] == 0:
            checks.append("POSSIBLE KEY")
        r["Check"] = ", ".join(checks)
        rows.append(r)

    cols = ["Column", "Type", "Check", "Blank", "Blank %", "Distinct", "Duplicated values", "% numeric", "% date",
            "Min", "Max", "Mean", "Median", "Outliers", "Leading/trailing spaces", "Text numbers (with commas)", "Top 5"]
    res = pd.DataFrame(rows).reindex(columns=cols)
    with pd.ExcelWriter(a.out, engine="openpyxl") as xw:
        res.to_excel(xw, sheet_name="Columns", index=False)
        pd.DataFrame(outl, columns=["Column", "Row", "Value"]).to_excel(xw, sheet_name="Outliers", index=False)
    print(f"{src}: {n:,} rows x {len(df.columns)} columns")
    for r in rows:
        if r["Check"]:
            print(f"  {r['Column']}: {r['Check']}")
    print(f"Saved: {a.out}")


if __name__ == "__main__":
    main()
