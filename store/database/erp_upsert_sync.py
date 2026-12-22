#!/usr/bin/env python3
"""Sync a new ERP export into SQLite: insert new rows, update changed ones, keep an audit log (covers py_db_06).

Each run compares the new CSV/Excel export with the table in the database,
matched by a key (one or more columns, e.g. --key "Vendor Code"):
  * NEW key      -> inserted
  * changed row  -> updated; every changed field is written to audit_log
                    (table, key, column, old value, new value, time, file)
  * same row     -> left alone
  * key missing from the new file -> reported; with --mark-deleted the row
                    gets _deleted = 1 (never physically deleted)
All work is one transaction: if anything fails nothing is changed.
Use --dry-run to see the counts without writing.

Example
    python erp_upsert_sync.py --db master.db --table vendors --key "Vendor Code" --input vendor_export_20261219.csv
    python erp_upsert_sync.py --db master.db --table customers --key "Entity,Customer No" --input cust.xlsx --mark-deleted

Dependencies: sqlite3, pandas
"""
import argparse
import re
import sqlite3
from datetime import datetime
from pathlib import Path

import pandas as pd


def clean(name):
    s = re.sub(r"[^0-9a-zA-Z\u4e00-\u9fff]+", "_", str(name)).strip("_").lower()
    return s or "col"


def main():
    ap = argparse.ArgumentParser(description="Upsert ERP export into SQLite with audit log")
    ap.add_argument("--db", required=True)
    ap.add_argument("--table", required=True)
    ap.add_argument("--key", required=True, help="key column(s), comma separated (header names in the file)")
    ap.add_argument("--input", required=True)
    ap.add_argument("--mark-deleted", action="store_true")
    ap.add_argument("--dry-run", action="store_true")
    a = ap.parse_args()

    p = Path(a.input)
    new = pd.read_csv(p, dtype=str, keep_default_na=False) if p.suffix.lower() == ".csv" else \
        pd.read_excel(p, dtype=str, keep_default_na=False)
    new.columns = [clean(c) for c in new.columns]
    keys = [clean(k) for k in a.key.split(",")]
    for k in keys:
        if k not in new.columns:
            raise SystemExit(f"Key '{k}' not in file. Columns: {list(new.columns)}")
    new = new.apply(lambda s: s.str.strip())
    if new.duplicated(keys).any():
        raise SystemExit(f"File has {new.duplicated(keys).sum()} duplicate key(s) - fix the export first.")
    new["_k"] = new[keys].agg("|".join, axis=1)

    con = sqlite3.connect(a.db)
    cur = con.cursor()
    cur.execute("""CREATE TABLE IF NOT EXISTS audit_log (table_name TEXT, key TEXT, column_name TEXT,
                   old_value TEXT, new_value TEXT, change_type TEXT, changed_at TEXT, source_file TEXT)""")
    exists = cur.execute("SELECT 1 FROM sqlite_master WHERE type='table' AND name=?", (a.table,)).fetchone()
    now = datetime.now().isoformat(timespec="seconds")
    data_cols = [c for c in new.columns if c != "_k"]

    if not exists:
        print(f"Table {a.table} does not exist - creating it with {len(new)} row(s).")
        if not a.dry_run:
            out = new[data_cols].copy()
            out["_deleted"] = 0
            out["_updated_at"] = now
            out.to_sql(a.table, con, index=False)
            con.executemany("INSERT INTO audit_log VALUES (?,?,?,?,?,?,?,?)",
                            [(a.table, k, None, None, None, "INSERT", now, p.name) for k in new["_k"]])
            cur.execute(f'CREATE UNIQUE INDEX IF NOT EXISTS "ux_{a.table}_key" ON "{a.table}" ({", ".join(chr(34) + k + chr(34) for k in keys)})')
            con.commit()
        return

    old = pd.read_sql_query(f'SELECT * FROM "{a.table}"', con).astype(str).replace({"None": "", "nan": ""})
    for c in data_cols:                               # new columns in the export
        if c not in old.columns:
            print(f"New column added: {c}")
            if not a.dry_run:
                cur.execute(f'ALTER TABLE "{a.table}" ADD COLUMN "{c}" TEXT')
            old[c] = ""
    for c in ("_deleted", "_updated_at"):
        if c not in old.columns:
            if not a.dry_run:
                cur.execute(f'ALTER TABLE "{a.table}" ADD COLUMN "{c}"')
            old[c] = "0" if c == "_deleted" else ""
    old["_k"] = old[keys].agg("|".join, axis=1)
    old_idx = old.set_index("_k")

    ins, upd, logs = [], [], []
    for _, r in new.iterrows():
        k = r["_k"]
        if k not in old_idx.index:
            ins.append(r)
            logs.append((a.table, k, None, None, None, "INSERT", now, p.name))
            continue
        o = old_idx.loc[k]
        changed = {c: r[c] for c in data_cols if str(o.get(c, "")) != str(r[c])}
        if str(o.get("_deleted", "0")) in ("1", "1.0"):
            changed["_deleted"] = "0"
        if changed:
            upd.append((k, changed))
            for c, v in changed.items():
                logs.append((a.table, k, c, str(o.get(c, "")), v, "UPDATE", now, p.name))
    gone = [k for k in old_idx.index if k not in set(new["_k"]) and str(old_idx.at[k, "_deleted"]) not in ("1", "1.0")]

    print(f"Insert: {len(ins)}  Update: {len(upd)}  Missing from new file: {len(gone)}  Unchanged: {len(new) - len(ins) - len(upd)}")
    if a.dry_run:
        print("Dry run - nothing written.")
        return
    try:
        cur.execute("BEGIN")
        if ins:
            df_ins = pd.DataFrame(ins)[data_cols]
            df_ins["_deleted"] = 0
            df_ins["_updated_at"] = now
            cols = ", ".join(f'"{c}"' for c in df_ins.columns)
            cur.executemany(f'INSERT INTO "{a.table}" ({cols}) VALUES ({", ".join("?" * len(df_ins.columns))})',
                            df_ins.values.tolist())
        where = " AND ".join(f'"{k}" = ?' for k in keys)
        for k, changed in upd:
            sets = ", ".join(f'"{c}" = ?' for c in changed) + ', "_updated_at" = ?'
            cur.execute(f'UPDATE "{a.table}" SET {sets} WHERE {where}', list(changed.values()) + [now] + k.split("|"))
        if a.mark_deleted:
            for k in gone:
                cur.execute(f'UPDATE "{a.table}" SET "_deleted" = 1, "_updated_at" = ? WHERE {where}', [now] + k.split("|"))
                logs.append((a.table, k, "_deleted", "0", "1", "DELETE-MARK", now, p.name))
        cur.executemany("INSERT INTO audit_log VALUES (?,?,?,?,?,?,?,?)", logs)
        con.commit()
    except Exception:
        con.rollback()
        raise
    finally:
        con.close()
    print(f"Done. {len(logs)} audit log row(s) written.")
    if gone and not a.mark_deleted:
        print("Keys missing from the new file (not changed; use --mark-deleted):", ", ".join(gone[:20]), "..." if len(gone) > 20 else "")


if __name__ == "__main__":
    main()
