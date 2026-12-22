#!/usr/bin/env python3
"""Excel 欄位對照規則匯入 DB 自動清洗 (covers py2_db_10)

Loads CSV / Excel files that come in different layouts (e.g. statements from
different banks) into ONE table, using a JSON mapping file you keep.

Input : --rules mapping JSON, for example
          {
            "table": "bank_txn",
            "key": ["account", "txn_date", "amount", "description"],
            "columns": {"txn_date": "date", "description": "text", "amount": "money",
                        "account": "text", "source": "text"},
            "sources": [
              {"match": "hsbc_*.csv", "map": {"Date": "txn_date", "Transaction Details": "description",
                                             "Amount": "amount"},
               "date_format": "%d/%m/%Y", "constants": {"account": "HSBC 001", "source": "HSBC"}},
              {"match": "boc_*.xlsx", "map": {"交易日期": "txn_date", "摘要": "description",
                                             "存入": "+amount", "支出": "-amount"},
               "constants": {"account": "BOC 012", "source": "BOC"}}
            ]
          }
        "+col" / "-col" add / subtract a source column into one target column
        (for separate deposit and withdrawal columns). Types: text, date (stored
        YYYY-MM-DD), money (2 decimals, commas, brackets and "CR/DR" handled),
        number, integer.
        --folder holds the files; --db the SQLite file.
Output: rows inserted into the table (created if missing, with a UNIQUE key so a
        re-run never doubles rows), plus import_log.csv: file, rule, rows read,
        inserted, duplicates skipped, rows rejected and why.

Example
    python mapping_rules_import.py --rules bank_rules.json --folder statements --db finance.db
    python mapping_rules_import.py --rules rules.json --folder in --db finance.db --dry-run

Dependencies: sqlite3, pandas, json (openpyxl to read Excel files)
"""
import argparse
import csv
import fnmatch
import json
import re
import sqlite3
from pathlib import Path

import pandas as pd

TYPES = {"text": "TEXT", "date": "TEXT", "money": "REAL", "number": "REAL", "integer": "INTEGER"}


def money(v):
    if pd.isna(v) or str(v).strip() == "":
        return None
    s = str(v).strip().upper().replace(",", "").replace("HK$", "").replace("$", "")
    neg = s.startswith("(") and s.endswith(")") or s.endswith("DR") or s.startswith("-")
    s = re.sub(r"[()A-Z\s-]", "", s)
    try:
        x = round(float(s), 2)
    except ValueError:
        return "BAD"
    return -x if neg else x


def clean(v, typ, date_format=None):
    if typ == "money":
        return money(v)
    if typ in ("number", "integer"):
        x = pd.to_numeric(str(v).replace(",", ""), errors="coerce")
        return None if pd.isna(x) else (int(x) if typ == "integer" else float(x))
    if typ == "date":
        if pd.isna(v) or str(v).strip() == "":
            return None
        d = pd.to_datetime(str(v).strip(), format=date_format, errors="coerce") if date_format else \
            pd.to_datetime(v, errors="coerce", dayfirst=not re.match(r"^\d{4}-", str(v)))
        return d.strftime("%Y-%m-%d") if pd.notna(d) else "BAD"
    return None if pd.isna(v) else re.sub(r"\s+", " ", str(v)).strip()


def read_any(p):
    if p.suffix.lower() in (".csv", ".txt"):
        return pd.read_csv(p, encoding="utf-8-sig", dtype=str)
    return pd.read_excel(p, dtype=str)


def main():
    ap = argparse.ArgumentParser(description="Import files of different layouts into one table using JSON rules")
    ap.add_argument("--rules", required=True)
    ap.add_argument("--folder", required=True)
    ap.add_argument("--db", required=True)
    ap.add_argument("--dry-run", action="store_true")
    ap.add_argument("--log", default="import_log.csv")
    a = ap.parse_args()
    rules = json.loads(Path(a.rules).read_text(encoding="utf-8"))
    table, cols, key = rules["table"], rules["columns"], rules.get("key", [])
    con = sqlite3.connect(a.db)
    coldefs = ", ".join(f'"{c}" {TYPES[t]}' for c, t in cols.items())
    uniq = f', UNIQUE ({", ".join(chr(34) + k + chr(34) for k in key)})' if key else ""
    con.execute(f'CREATE TABLE IF NOT EXISTS "{table}" ({coldefs}, source_file TEXT{uniq})')
    log = []
    for p in sorted(Path(a.folder).iterdir()):
        rule = next((s for s in rules["sources"] if fnmatch.fnmatch(p.name.lower(), s["match"].lower())), None)
        if not rule or not p.is_file():
            continue
        df = read_any(p)
        df.columns = [str(c).strip() for c in df.columns]
        rows, rejects = [], []
        for n, r in df.iterrows():
            rec = {c: None for c in cols}
            for src, tgt in rule["map"].items():
                sign = 1
                if tgt[0] in "+-":
                    sign, tgt = (1 if tgt[0] == "+" else -1), tgt[1:]
                if src not in df.columns:
                    raise SystemExit(f"{p.name}: column '{src}' not found (columns: {list(df.columns)})")
                v = clean(r[src], cols[tgt], rule.get("date_format"))
                if cols[tgt] == "money" and sign == -1 and isinstance(v, float):
                    v = -abs(v)
                if cols[tgt] == "money" and rec[tgt] is not None and isinstance(v, float):
                    v = round(rec[tgt] + v, 2)
                if v is not None:
                    rec[tgt] = v
            rec.update(rule.get("constants", {}))
            bad = [c for c, v in rec.items() if v == "BAD"]
            missing = [k for k in key if rec.get(k) in (None, "")]
            if bad or missing:
                rejects.append(f"row {n + 2}: " + ("bad " + ",".join(bad) if bad else "missing " + ",".join(missing)))
                continue
            rows.append(tuple(rec[c] for c in cols) + (p.name,))
        before = con.total_changes
        if not a.dry_run:
            con.executemany(f'INSERT OR IGNORE INTO "{table}" ({", ".join(chr(34) + c + chr(34) for c in cols)}, source_file) '
                            f'VALUES ({", ".join("?" * (len(cols) + 1))})', rows)
        inserted = con.total_changes - before
        log.append({"File": p.name, "Rule": rule["match"], "Rows Read": len(df), "Inserted": inserted if not a.dry_run else "dry run",
                    "Duplicates Skipped": (len(rows) - inserted) if not a.dry_run else "", "Rejected": len(rejects),
                    "Reject Detail": "; ".join(rejects[:20])})
        print(f"{p.name}: read {len(df)}, inserted {log[-1]['Inserted']}, rejected {len(rejects)}")
    con.commit()
    with open(a.log, "w", newline="", encoding="utf-8-sig") as fh:
        w = csv.DictWriter(fh, fieldnames=["File", "Rule", "Rows Read", "Inserted", "Duplicates Skipped", "Rejected", "Reject Detail"])
        w.writeheader()
        w.writerows(log)
    print(f"{len(log)} file(s) processed -> {a.db} / {a.log}")


if __name__ == "__main__":
    main()
