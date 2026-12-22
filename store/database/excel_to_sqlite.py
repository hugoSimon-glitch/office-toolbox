#!/usr/bin/env python3
"""Load every Excel / CSV file in a folder into a local SQLite database (covers py_db_01).

Each sheet becomes one table:
    table name = <file name>[_<sheet name>]  (lower case, non-letters -> _)
    or all files into ONE table with --table NAME (columns lined up by name)
Columns names are cleaned the same way; a column _source_file (and
_source_sheet) is added so every row can be traced back.
--if-exists replace (default) | append | fail
CSV files are read in chunks, so big CSVs do not run out of memory.
A table _load_log records file, sheet, table, rows and time of each load.

Example
    python excel_to_sqlite.py --folder data_in --db finance.db
    python excel_to_sqlite.py --folder monthly_gl --db gl.db --table gl --if-exists append

Then query with:  sqlite3 finance.db   or   sqlite_query_to_excel.py

Dependencies: sqlite3 (standard library), pandas (openpyxl for .xlsx)
"""
import argparse
import re
import sqlite3
from datetime import datetime
from pathlib import Path

import pandas as pd


def clean(name):
    s = re.sub(r"[^0-9a-zA-Z\u4e00-\u9fff]+", "_", str(name)).strip("_").lower()
    if not s or s[0].isdigit():
        s = "t_" + s
    return s[:60]


def unique_cols(cols):
    seen, out = {}, []
    for c in cols:
        c = clean(c) or "col"
        n = seen.get(c, 0)
        out.append(c if n == 0 else f"{c}_{n + 1}")
        seen[c] = n + 1
    return out


def write(con, df, table, if_exists, src_file, src_sheet):
    df = df.dropna(how="all")
    df.columns = unique_cols(df.columns)
    df["_source_file"] = src_file
    df["_source_sheet"] = src_sheet
    if if_exists == "append":
        existing = {r[1] for r in con.execute(f'PRAGMA table_info("{table}")')}
        for c in df.columns:
            if existing and c not in existing:
                con.execute(f'ALTER TABLE "{table}" ADD COLUMN "{c}"')
    df.to_sql(table, con, if_exists=if_exists, index=False)
    con.execute("INSERT INTO _load_log VALUES (?,?,?,?,?)",
                (src_file, src_sheet, table, len(df), datetime.now().isoformat(timespec="seconds")))
    return len(df)


def main():
    ap = argparse.ArgumentParser(description="Excel/CSV folder -> SQLite")
    ap.add_argument("--folder", default="data_in")
    ap.add_argument("--db", default="data.db")
    ap.add_argument("--table", help="load everything into this one table")
    ap.add_argument("--if-exists", choices=["replace", "append", "fail"], default="replace")
    ap.add_argument("--chunksize", type=int, default=50000)
    a = ap.parse_args()

    files = sorted(p for p in Path(a.folder).iterdir()
                   if p.suffix.lower() in (".xlsx", ".xlsm", ".xls", ".csv") and not p.name.startswith("~$"))
    if not files:
        raise SystemExit(f"No Excel/CSV files in {a.folder}")
    con = sqlite3.connect(a.db)
    con.execute("CREATE TABLE IF NOT EXISTS _load_log (file TEXT, sheet TEXT, table_name TEXT, rows INTEGER, loaded_at TEXT)")
    done_tables = set()
    total = 0
    for f in files:
        if f.suffix.lower() == ".csv":
            table = a.table or clean(f.stem)
            mode = a.if_exists if table not in done_tables else "append"
            n = 0
            for chunk in pd.read_csv(f, chunksize=a.chunksize, dtype=str, encoding="utf-8-sig"):
                n += write(con, chunk, table, mode, f.name, "")
                mode = "append"
            done_tables.add(table)
            print(f"{f.name} -> {table}: {n:,} rows")
            total += n
        else:
            for sheet, df in pd.read_excel(f, sheet_name=None).items():
                table = a.table or clean(f"{f.stem}_{sheet}" if len(pd.ExcelFile(f).sheet_names) > 1 else f.stem)
                mode = a.if_exists if table not in done_tables else "append"
                n = write(con, df, table, mode, f.name, sheet)
                done_tables.add(table)
                print(f"{f.name} [{sheet}] -> {table}: {n:,} rows")
                total += n
        con.commit()
    con.close()
    print(f"Loaded {total:,} rows into {len(done_tables)} table(s) in {a.db}")


if __name__ == "__main__":
    main()
