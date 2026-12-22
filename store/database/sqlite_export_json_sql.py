#!/usr/bin/env python3
"""SQLite 轉存 JSON / SQL Dump 匯出器 (covers py2_db_04)

Input : --db the SQLite file (opened read-only), --tables "a,b" (default: all
        tables), --format json | sql | both.
Output: in --out-dir (default "<db name>_export"):
          json: one <table>.json per table, a list of rows ({column: value}),
                UTF-8, Chinese kept readable; BLOB values are written as hex
          sql:  <db name>.sql with CREATE TABLE / INSERT statements for the chosen
                tables (and their indexes), which rebuilds them in any SQLite with
                sqlite3 new.db < file.sql
        A summary of rows exported per table is printed.

Example
    python sqlite_export_json_sql.py --db ledger.db --format both
    python sqlite_export_json_sql.py --db ledger.db --tables "invoices,payments" --format json --out-dir share

Dependencies: none (sqlite3, json are in the standard library)
"""
import argparse
import json
import sqlite3
from pathlib import Path


def main():
    ap = argparse.ArgumentParser(description="Export SQLite tables to JSON or SQL")
    ap.add_argument("--db", required=True)
    ap.add_argument("--tables")
    ap.add_argument("--format", choices=["json", "sql", "both"], default="json")
    ap.add_argument("--out-dir")
    a = ap.parse_args()
    db = Path(a.db)
    con = sqlite3.connect(f"file:{db.resolve().as_posix()}?mode=ro", uri=True)
    con.row_factory = sqlite3.Row
    all_tables = [r[0] for r in con.execute("SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%' ORDER BY name")]
    tables = [t.strip() for t in a.tables.split(",")] if a.tables else all_tables
    missing = [t for t in tables if t not in all_tables]
    if missing:
        raise SystemExit(f"not in database: {', '.join(missing)}")
    out = Path(a.out_dir or f"{db.stem}_export")
    out.mkdir(parents=True, exist_ok=True)
    for t in tables:
        n = con.execute(f'SELECT COUNT(*) FROM "{t}"').fetchone()[0]
        if a.format in ("json", "both"):
            rows = [{k: (v.hex() if isinstance(v, bytes) else v) for k, v in dict(r).items()} for r in con.execute(f'SELECT * FROM "{t}"')]
            (out / f"{t}.json").write_text(json.dumps(rows, ensure_ascii=False, indent=1), encoding="utf-8")
        print(f"{t}: {n} rows")
    if a.format in ("sql", "both"):
        lines = ["BEGIN TRANSACTION;"]
        for t in tables:
            ddl = con.execute("SELECT sql FROM sqlite_master WHERE type='table' AND name=?", (t,)).fetchone()[0]
            lines.append(ddl + ";")
            cols = [r[1] for r in con.execute(f'PRAGMA table_info("{t}")')]
            for r in con.execute(f'SELECT * FROM "{t}"'):
                vals = []
                for v in r:
                    if v is None:
                        vals.append("NULL")
                    elif isinstance(v, (int, float)):
                        vals.append(repr(v))
                    elif isinstance(v, bytes):
                        vals.append(f"X'{v.hex()}'")
                    else:
                        vals.append("'" + str(v).replace("'", "''") + "'")
                lines.append(f'INSERT INTO "{t}" ({", ".join(chr(34) + c + chr(34) for c in cols)}) VALUES ({", ".join(vals)});')
            for (sql,) in con.execute("SELECT sql FROM sqlite_master WHERE type='index' AND tbl_name=? AND sql IS NOT NULL", (t,)):
                lines.append(sql + ";")
        lines.append("COMMIT;")
        (out / f"{db.stem}.sql").write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(f"exported {len(tables)} table(s) -> {out}")


if __name__ == "__main__":
    main()
