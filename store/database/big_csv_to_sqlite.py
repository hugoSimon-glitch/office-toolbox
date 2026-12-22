#!/usr/bin/env python3
"""Load a very large CSV (millions of rows) into SQLite in chunks, then index it (covers py_db_08).

Only --chunksize rows are in memory at a time, so a 5 GB GL dump loads on
an ordinary laptop. Steps:
  1. reads the CSV in chunks (pandas chunksize); all columns as text by
     default so codes keep their leading zeros (--numeric "Amount,Qty"
     converts the named columns to numbers; commas are removed first)
  2. appends each chunk to the table inside one transaction, with
     PRAGMA journal_mode=WAL / synchronous=OFF for speed during the load
  3. creates indexes on --index columns (e.g. "Account,Date")
  4. ANALYZE + prints rows / seconds and checks the row count
--replace drops the table first; otherwise rows are appended.
Encoding: utf-8-sig by default; use --encoding big5 or cp950 for old HK
system exports, or gb18030 for mainland ones.

Example
    python big_csv_to_sqlite.py --csv gl_2020_2026.csv --db gl.db --table gl --numeric Amount --index "Account,Date" --replace

Dependencies: sqlite3, pandas
"""
import argparse
import re
import sqlite3
import time

import pandas as pd


def clean(name):
    s = re.sub(r"[^0-9a-zA-Z\u4e00-\u9fff]+", "_", str(name)).strip("_").lower()
    return s or "col"


def main():
    ap = argparse.ArgumentParser(description="Chunked CSV -> SQLite")
    ap.add_argument("--csv", required=True)
    ap.add_argument("--db", required=True)
    ap.add_argument("--table", required=True)
    ap.add_argument("--chunksize", type=int, default=100_000)
    ap.add_argument("--numeric", default="", help="columns to store as numbers")
    ap.add_argument("--index", default="", help="columns to index, comma separated")
    ap.add_argument("--sep", default=",")
    ap.add_argument("--encoding", default="utf-8-sig")
    ap.add_argument("--replace", action="store_true")
    a = ap.parse_args()

    con = sqlite3.connect(a.db)
    con.execute("PRAGMA journal_mode=WAL")
    con.execute("PRAGMA synchronous=OFF")
    if a.replace:
        con.execute(f'DROP TABLE IF EXISTS "{a.table}"')
    numeric = {clean(c) for c in a.numeric.split(",") if c.strip()}
    t0 = time.time()
    total = 0
    reader = pd.read_csv(a.csv, chunksize=a.chunksize, dtype=str, sep=a.sep, encoding=a.encoding,
                         keep_default_na=False, on_bad_lines="warn")
    for i, chunk in enumerate(reader, start=1):
        chunk.columns = [clean(c) for c in chunk.columns]
        for c in numeric & set(chunk.columns):
            chunk[c] = pd.to_numeric(chunk[c].str.replace(",", "", regex=False).str.replace(r"^\((.*)\)$", r"-\1", regex=True),
                                     errors="coerce")
        chunk.to_sql(a.table, con, if_exists="append", index=False, chunksize=10_000)
        con.commit()
        total += len(chunk)
        el = time.time() - t0
        print(f"chunk {i}: {total:,} rows  ({total / max(el, 0.001):,.0f} rows/s)", flush=True)

    for col in [clean(c) for c in a.index.split(",") if c.strip()]:
        print(f"indexing {col} ...", flush=True)
        con.execute(f'CREATE INDEX IF NOT EXISTS "ix_{a.table}_{col}" ON "{a.table}" ("{col}")')
    con.execute("ANALYZE")
    con.execute("PRAGMA synchronous=NORMAL")
    n_db = con.execute(f'SELECT COUNT(*) FROM "{a.table}"').fetchone()[0]
    con.close()
    print(f"Loaded {total:,} rows in {time.time() - t0:.1f}s. Rows now in table: {n_db:,}")


if __name__ == "__main__":
    main()
