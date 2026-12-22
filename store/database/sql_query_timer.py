#!/usr/bin/env python3
"""SQL 查詢耗時與效能記錄器 (covers py2_db_02)

Input : --db the SQLite file, and --sql-file (repeatable) or --folder of .sql files.
        A .sql file may hold several queries separated by ";". Put
        "-- name: Monthly sales" on the line before a query to name it.
        The database is opened READ-ONLY unless you add --write, so timing a
        query can never change your data. --repeat N runs each query N times.
Output: CSV log (--log, default sql_timing_log.csv, appended each run):
          run time, file, query name, rows returned, min / avg / max seconds,
          the query plan (EXPLAIN QUERY PLAN) and any error.
        Also printed on screen, slowest first.

Example
    python sql_query_timer.py --db ledger.db --sql-file reports.sql --repeat 5
    python sql_query_timer.py --db ledger.db --folder sql_tests --log timing.csv

Dependencies: none (sqlite3, time, csv are in the standard library)
"""
import argparse
import csv
import re
import sqlite3
import time
from datetime import datetime
from pathlib import Path


def split_queries(text):
    out, name, buf = [], None, []
    for line in text.splitlines():
        m = re.match(r"\s*--\s*name:\s*(.+)", line, re.I)
        if m:
            name = m.group(1).strip()
            continue
        buf.append(line)
        if line.rstrip().endswith(";"):
            q = "\n".join(buf).strip().rstrip(";").strip()
            if q and not all(l.strip().startswith("--") for l in q.splitlines()):
                out.append((name or q.split("\n")[0][:50], q))
            buf, name = [], None
    q = "\n".join(buf).strip().rstrip(";").strip()
    if q and not all(l.strip().startswith("--") for l in q.splitlines()):
        out.append((name or q.split("\n")[0][:50], q))
    return out


def main():
    ap = argparse.ArgumentParser(description="Time SQL queries")
    ap.add_argument("--db", required=True)
    ap.add_argument("--sql-file", action="append", default=[])
    ap.add_argument("--folder")
    ap.add_argument("--repeat", type=int, default=3)
    ap.add_argument("--write", action="store_true", help="open read-write (needed for INSERT/UPDATE tests)")
    ap.add_argument("--log", default="sql_timing_log.csv")
    a = ap.parse_args()
    files = [Path(f) for f in a.sql_file]
    if a.folder:
        files += sorted(Path(a.folder).glob("*.sql"))
    if not files:
        ap.error("give --sql-file or --folder")
    uri = f"file:{Path(a.db).resolve().as_posix()}" + ("" if a.write else "?mode=ro")
    con = sqlite3.connect(uri, uri=True)
    run = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    rows = []
    for f in files:
        for name, q in split_queries(f.read_text(encoding="utf-8")):
            rec = {"Run": run, "File": f.name, "Query": name, "Rows": "", "Min s": "", "Avg s": "", "Max s": "", "Plan": "", "Error": ""}
            try:
                rec["Plan"] = " / ".join(r[-1] for r in con.execute("EXPLAIN QUERY PLAN " + q))
            except sqlite3.Error:
                pass
            times = []
            try:
                for _ in range(max(1, a.repeat)):
                    t0 = time.perf_counter()
                    cur = con.execute(q)
                    n = len(cur.fetchall())
                    times.append(time.perf_counter() - t0)
                if a.write:
                    con.rollback()
                rec.update({"Rows": n, "Min s": round(min(times), 5), "Avg s": round(sum(times) / len(times), 5),
                            "Max s": round(max(times), 5)})
            except sqlite3.Error as e:
                rec["Error"] = str(e)
            rows.append(rec)
    new = not Path(a.log).exists()
    with open(a.log, "a", newline="", encoding="utf-8-sig") as fh:
        w = csv.DictWriter(fh, fieldnames=list(rows[0].keys()) if rows else ["Run"])
        if new:
            w.writeheader()
        w.writerows(rows)
    for r in sorted(rows, key=lambda r: -(r["Avg s"] or 0) if r["Avg s"] != "" else 0):
        print(f"{r['Avg s'] if r['Avg s'] != '' else 'ERROR':>9}  {r['Rows']!s:>7} rows  {r['File']}: {r['Query']}  {r['Error']}")
    print(f"{len(rows)} queries logged -> {a.log}")


if __name__ == "__main__":
    main()
