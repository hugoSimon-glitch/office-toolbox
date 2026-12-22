#!/usr/bin/env python3
"""SQL 語句批次執行器 讀 .sql 檔 (covers py2_db_09)

Input : --db SQLite file and --folder of .sql scripts. Files run in name order
        (use 01_create.sql, 02_load.sql, ... to set the order).
        Each file runs inside its own transaction: if a statement fails, that
        whole file is rolled back. By default the run stops at the first failed
        file; --continue goes on with the next files.
        --dry-run only lists what would run. --backup copies the database to
        <db>_before_<time>.db first (recommended).
Output: run log CSV (--log, default sql_batch_log.csv, appended): time, file,
        statements, rows changed, seconds, OK / FAILED / ROLLED BACK, error.

Example
    python sql_batch_runner.py --db ledger.db --folder month_end_sql --backup
    python sql_batch_runner.py --db test.db --folder sql --continue --dry-run

Dependencies: none (sqlite3 is in the standard library)
"""
import argparse
import csv
import sqlite3
import time
from datetime import datetime
from pathlib import Path


def statements(text):
    buf, out = "", []
    for line in text.splitlines(keepends=True):
        buf += line
        if sqlite3.complete_statement(buf):
            if buf.strip():
                out.append(buf.strip())
            buf = ""
    if buf.strip() and not all(l.strip().startswith("--") or not l.strip() for l in buf.splitlines()):
        out.append(buf.strip())
    return out


def main():
    ap = argparse.ArgumentParser(description="Run all .sql files in a folder")
    ap.add_argument("--db", required=True)
    ap.add_argument("--folder", required=True)
    ap.add_argument("--continue", dest="cont", action="store_true")
    ap.add_argument("--dry-run", action="store_true")
    ap.add_argument("--backup", action="store_true")
    ap.add_argument("--log", default="sql_batch_log.csv")
    a = ap.parse_args()
    files = sorted(Path(a.folder).glob("*.sql"))
    if not files:
        raise SystemExit("no .sql files found")
    if a.dry_run:
        for f in files:
            print(f"would run {f.name}: {len(statements(f.read_text(encoding='utf-8')))} statement(s)")
        return
    if a.backup and Path(a.db).exists():
        dest = Path(a.db).with_name(f"{Path(a.db).stem}_before_{datetime.now():%Y%m%d_%H%M%S}.db")
        src, dst = sqlite3.connect(a.db), sqlite3.connect(dest)
        src.backup(dst)
        dst.close()
        src.close()
        print(f"backup -> {dest}")
    con = sqlite3.connect(a.db, isolation_level=None)
    run = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    log = []
    for f in files:
        stmts = statements(f.read_text(encoding="utf-8"))
        t0, changed = time.perf_counter(), 0
        rec = {"Run": run, "File": f.name, "Statements": len(stmts)}
        try:
            con.execute("BEGIN")
            for s in stmts:
                cur = con.execute(s)
                changed += max(cur.rowcount, 0)
            con.execute("COMMIT")
            rec.update({"Rows Changed": changed, "Seconds": round(time.perf_counter() - t0, 3), "Status": "OK", "Error": ""})
        except sqlite3.Error as e:
            if con.in_transaction:
                con.execute("ROLLBACK")
            rec.update({"Rows Changed": 0, "Seconds": round(time.perf_counter() - t0, 3), "Status": "FAILED, ROLLED BACK", "Error": str(e)})
        log.append(rec)
        print(f"{rec['Status']:<20} {f.name}  {rec['Rows Changed']} rows  {rec['Error']}")
        if rec["Status"] != "OK" and not a.cont:
            print("stopped (use --continue to run the remaining files)")
            break
    new = not Path(a.log).exists()
    with open(a.log, "a", newline="", encoding="utf-8-sig") as fh:
        w = csv.DictWriter(fh, fieldnames=["Run", "File", "Statements", "Rows Changed", "Seconds", "Status", "Error"])
        if new:
            w.writeheader()
        w.writerows(log)


if __name__ == "__main__":
    main()
