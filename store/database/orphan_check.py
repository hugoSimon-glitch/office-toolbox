#!/usr/bin/env python3
"""Referential checks between a master table and a detail table (covers py_db_09).

Examples of what it catches:
  * GL lines whose account code is not in the chart of accounts
  * invoices whose customer is not in the customer master
  * duplicate primary keys in the master (two vendors with the same code)
  * master records never used (dormant vendors / accounts) - optional
Input : two tables in a SQLite DB (--db), or two Excel/CSV files
        (loaded into an in-memory database).
          --master  table/file   --master-key  column(s) e.g. "account"
          --detail  table/file   --detail-key  column(s) e.g. "acct_code"
        Composite keys: "entity,account" on both sides (same order).
Output: Excel with "Orphans" (detail rows with no master), "Duplicate keys"
        (in the master), "Unused master" (--unused) and "Summary".
Keys are compared as trimmed upper-case text so 1001 and "1001 " match.

Example
    python orphan_check.py --db finance.db --master coa --master-key account --detail gl --detail-key account
    python orphan_check.py --master vendor_master.xlsx --master-key "Vendor Code" --detail ap_invoices.xlsx --detail-key Vendor --unused

Dependencies: sqlite3, pandas
"""
import argparse
import sqlite3
from pathlib import Path

import pandas as pd


def load(con, src, name):
    p = Path(src)
    if p.suffix.lower() in (".csv", ".xlsx", ".xlsm", ".xls"):
        df = pd.read_csv(p, dtype=str) if p.suffix.lower() == ".csv" else pd.read_excel(p, dtype=str)
        df.to_sql(name, con, index=False, if_exists="replace")
        return name
    return src


def keyexpr(alias, cols):
    return " || '|' || ".join(f"UPPER(TRIM(COALESCE(CAST({alias}.\"{c}\" AS TEXT), '')))" for c in cols)


def main():
    ap = argparse.ArgumentParser(description="Orphan / duplicate key check")
    ap.add_argument("--db", help="SQLite database (omit when using files)")
    ap.add_argument("--master", required=True)
    ap.add_argument("--master-key", required=True)
    ap.add_argument("--detail", required=True)
    ap.add_argument("--detail-key", required=True)
    ap.add_argument("--unused", action="store_true")
    ap.add_argument("--out", default="Orphan_Check.xlsx")
    a = ap.parse_args()

    con = sqlite3.connect(a.db) if a.db else sqlite3.connect(":memory:")
    m = load(con, a.master, "master_t")
    d = load(con, a.detail, "detail_t")
    mk = [c.strip() for c in a.master_key.split(",")]
    dk = [c.strip() for c in a.detail_key.split(",")]
    if len(mk) != len(dk):
        raise SystemExit("Master and detail keys must have the same number of columns.")

    # strip the trailing ".0" Excel adds to numbers
    clean = lambda e: f"CASE WHEN ({e}) LIKE '%.0' THEN SUBSTR(({e}), 1, LENGTH({e}) - 2) ELSE ({e}) END"
    mke, dke = clean(keyexpr("m", mk)), clean(keyexpr("d", dk))
    orphans = pd.read_sql_query(f"""
        SELECT d.*, {dke} AS _key FROM "{d}" d
        WHERE {dke} <> '' AND NOT EXISTS (SELECT 1 FROM "{m}" m WHERE {mke} = {dke})""", con)
    blanks = con.execute(f"SELECT COUNT(*) FROM \"{d}\" d WHERE {dke} = ''").fetchone()[0]
    dups = pd.read_sql_query(f"""
        SELECT {mke} AS _key, COUNT(*) AS times FROM "{m}" m GROUP BY 1 HAVING COUNT(*) > 1 ORDER BY times DESC""", con)
    unused = pd.read_sql_query(f"""
        SELECT m.* FROM "{m}" m WHERE NOT EXISTS (SELECT 1 FROM "{d}" d WHERE {dke} = {mke})""", con) if a.unused else None
    n_m = con.execute(f'SELECT COUNT(*) FROM "{m}"').fetchone()[0]
    n_d = con.execute(f'SELECT COUNT(*) FROM "{d}"').fetchone()[0]
    con.close()

    summary = pd.DataFrame([
        ("Master rows", n_m), ("Detail rows", n_d),
        ("Detail rows with no master (orphans)", len(orphans)),
        ("Distinct orphan keys", orphans["_key"].nunique() if len(orphans) else 0),
        ("Detail rows with blank key", blanks),
        ("Duplicate keys in master", len(dups)),
    ] + ([("Master rows never used", len(unused))] if unused is not None else []), columns=["Check", "Count"])
    with pd.ExcelWriter(a.out, engine="openpyxl") as xw:
        summary.to_excel(xw, sheet_name="Summary", index=False)
        orphans.to_excel(xw, sheet_name="Orphans", index=False)
        dups.to_excel(xw, sheet_name="Duplicate keys", index=False)
        if unused is not None:
            unused.to_excel(xw, sheet_name="Unused master", index=False)
    print(summary.to_string(index=False))
    print(f"Saved: {a.out}")


if __name__ == "__main__":
    main()
