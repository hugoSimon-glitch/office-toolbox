#!/usr/bin/env python3
"""Cross-month transaction checks with SQL window functions (covers py_db_04).

Finds, across many months of postings:
  1. DUPLICATES   - the same party + reference + amount posted more than
                    once (often in two different months)
  2. NOT CLEARED  - references whose postings do not net to zero, e.g. an
                    invoice never paid, an accrual never reversed, a
                    suspense item left open; shows months open and the
                    running balance by month (LAG / SUM OVER)
  3. LATE CLEARED - references that net to zero but only after
                    more than --max-months months
Input : either a table in a SQLite DB (--db + --table) or an Excel/CSV file
        (loaded into an in-memory SQLite DB). Columns (rename with options):
          Date, Party, Ref, Amount   (Amount signed: Dr +, Cr -)
Output: Excel with sheets Duplicates, Not cleared, Late cleared, Monthly
        running balance; the SQL used is shown at the top of the script.
Needs SQLite 3.25+ for window functions (Python 3.8+ ships with it).

Example
    python cross_month_recon.py --input suspense_2026.xlsx
    python cross_month_recon.py --db gl.db --table gl --ref-col invoice_no --party-col customer

Dependencies: sqlite3, pandas
"""
import argparse
import sqlite3
from pathlib import Path

import pandas as pd

SQL_DUP = """
WITH t AS (
  SELECT *, COUNT(*) OVER (PARTITION BY party, ref, ROUND(amount, 2)) AS n_same
  FROM tx WHERE ref IS NOT NULL AND TRIM(ref) <> ''
)
SELECT party, ref, ROUND(amount, 2) AS amount, month, date, n_same
FROM t WHERE n_same > 1
ORDER BY party, ref, amount, date
"""

SQL_OPEN = """
WITH m AS (
  SELECT party, ref, month, ROUND(SUM(amount), 2) AS month_amount
  FROM tx WHERE ref IS NOT NULL AND TRIM(ref) <> ''
  GROUP BY party, ref, month
), r AS (
  SELECT *,
         ROUND(SUM(month_amount) OVER (PARTITION BY party, ref ORDER BY month
               ROWS BETWEEN UNBOUNDED PRECEDING AND CURRENT ROW), 2) AS running_balance,
         LAG(month) OVER (PARTITION BY party, ref ORDER BY month) AS prev_month,
         FIRST_VALUE(month) OVER (PARTITION BY party, ref ORDER BY month) AS first_month,
         COUNT(*) OVER (PARTITION BY party, ref) AS n_months
  FROM m
)
SELECT * FROM r ORDER BY party, ref, month
"""


def month_diff(a, b):
    ya, ma = map(int, a.split("-"))
    yb, mb = map(int, b.split("-"))
    return (yb - ya) * 12 + (mb - ma)


def main():
    ap = argparse.ArgumentParser(description="Cross-month duplicates / open items")
    ap.add_argument("--input", help="Excel/CSV file")
    ap.add_argument("--db")
    ap.add_argument("--table")
    ap.add_argument("--date-col", default="Date")
    ap.add_argument("--party-col", default="Party")
    ap.add_argument("--ref-col", default="Ref")
    ap.add_argument("--amt-col", default="Amount")
    ap.add_argument("--max-months", type=int, default=2)
    ap.add_argument("--out", default="Cross_Month_Recon.xlsx")
    a = ap.parse_args()

    if a.input:
        p = Path(a.input)
        src = pd.read_csv(p) if p.suffix.lower() == ".csv" else pd.read_excel(p)
    elif a.db and a.table:
        with sqlite3.connect(a.db) as c:
            src = pd.read_sql_query(f'SELECT * FROM "{a.table}"', c)
    else:
        raise SystemExit("Give --input, or --db and --table")
    for c in (a.date_col, a.ref_col, a.amt_col):
        if c not in src.columns:
            raise SystemExit(f"Column '{c}' not found. Columns are: {list(src.columns)}")

    tx = pd.DataFrame({
        "date": pd.to_datetime(src[a.date_col], errors="coerce").dt.strftime("%Y-%m-%d"),
        "party": src[a.party_col].astype(str).str.strip().str.upper() if a.party_col in src.columns else "",
        "ref": src[a.ref_col].astype(str).str.strip().str.upper().str.replace(r"\.0$", "", regex=True).replace({"NAN": None, "NONE": None}),
        "amount": pd.to_numeric(src[a.amt_col], errors="coerce").fillna(0),
    })
    tx["month"] = tx["date"].str[:7]
    tx = tx[tx["date"].notna()]
    con = sqlite3.connect(":memory:")
    tx.to_sql("tx", con, index=False)

    dup = pd.read_sql_query(SQL_DUP, con)
    run = pd.read_sql_query(SQL_OPEN, con)
    last = run.groupby(["party", "ref"]).tail(1).copy()
    last["months_open"] = last.apply(lambda r: month_diff(r["first_month"], r["month"]) + 1, axis=1)
    not_cleared = last[last["running_balance"].abs() >= 0.005][["party", "ref", "first_month", "month", "running_balance", "n_months"]] \
        .rename(columns={"month": "last_month", "running_balance": "open_balance"})
    late = last[(last["running_balance"].abs() < 0.005) & (last["months_open"] > a.max_months)][["party", "ref", "first_month", "month", "months_open"]] \
        .rename(columns={"month": "cleared_month"})

    with pd.ExcelWriter(a.out, engine="openpyxl") as xw:
        dup.to_excel(xw, sheet_name="Duplicates", index=False)
        not_cleared.sort_values("open_balance", key=abs, ascending=False).to_excel(xw, sheet_name="Not cleared", index=False)
        late.to_excel(xw, sheet_name="Late cleared", index=False)
        run.to_excel(xw, sheet_name="Monthly running balance", index=False)
    print(f"Postings: {len(tx):,}  Duplicate rows: {len(dup)}  Refs not cleared: {len(not_cleared)} "
          f"(open {not_cleared['open_balance'].sum():,.2f})  Late cleared: {len(late)}")
    print(f"Saved: {a.out}")


if __name__ == "__main__":
    main()
