#!/usr/bin/env python3
"""Run SQL queries on a SQLite database and export each result to its own Excel sheet (covers py_db_02).

Queries come from --sql "SELECT ..." (repeatable) or --sql-file report.sql.
In a .sql file separate queries with ";" and name the sheet with a comment
line just above each query:
        -- sheet: AR by customer
        SELECT customer, SUM(amount) AS total FROM ar GROUP BY customer;
        -- sheet: Big items
        SELECT * FROM gl WHERE ABS(amount) > 100000;
Parameters: write :as_at in the SQL and pass --param as_at=2026-12-31.
Output: one .xlsx; each sheet has a bold frozen header, auto widths,
        number format #,##0.00 for decimals, a filter, and a TOTAL row for
        numeric columns (--no-totals to skip). A "Queries" sheet keeps the
        SQL used, row counts and run time (audit trail).
Only SELECT / WITH statements are run (the database is opened read-only).

Example
    python sqlite_query_to_excel.py --db finance.db --sql-file month_end.sql --out MonthEnd.xlsx
    python sqlite_query_to_excel.py --db gl.db --sql "SELECT account, SUM(amount) FROM gl GROUP BY 1"

Dependencies: sqlite3, pandas, openpyxl
"""
import argparse
import re
import sqlite3
import time
from datetime import datetime
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter


def parse_sql_file(text):
    out, name = [], None
    buf = []
    for line in text.splitlines():
        m = re.match(r"\s*--\s*sheet\s*:\s*(.+)", line, re.I)
        if m and not "".join(buf).strip():
            name = m.group(1).strip()
            continue
        buf.append(line)
        if line.rstrip().endswith(";"):
            q = "\n".join(buf).strip().rstrip(";")
            if q.strip():
                out.append((name, q))
            buf, name = [], None
    rest = "\n".join(buf).strip().rstrip(";")
    if rest:
        out.append((name, rest))
    return out


def main():
    ap = argparse.ArgumentParser(description="SQLite queries -> Excel")
    ap.add_argument("--db", required=True)
    ap.add_argument("--sql", action="append", default=[])
    ap.add_argument("--sql-file")
    ap.add_argument("--param", action="append", default=[], help="name=value for :name in SQL")
    ap.add_argument("--no-totals", action="store_true")
    ap.add_argument("--out", default=f"Query_{datetime.now():%Y%m%d_%H%M}.xlsx")
    a = ap.parse_args()

    queries = [(None, q) for q in a.sql]
    if a.sql_file:
        queries += parse_sql_file(Path(a.sql_file).read_text(encoding="utf-8"))
    if not queries:
        raise SystemExit("Give --sql or --sql-file")
    params = dict(p.split("=", 1) for p in a.param)
    con = sqlite3.connect(f"file:{Path(a.db).resolve()}?mode=ro", uri=True)

    log, used = [], set()
    with pd.ExcelWriter(a.out, engine="openpyxl") as xw:
        for i, (name, q) in enumerate(queries, start=1):
            if not re.match(r"^\s*(select|with)\b", re.sub(r"^\s*--.*$", "", q, flags=re.M), re.I):
                print(f"Query {i} skipped (only SELECT / WITH allowed)")
                continue
            sheet = re.sub(r"[\\/*?:\[\]]", "_", name or f"Q{i}")[:31]
            while sheet in used:
                sheet = (sheet[:28] + f"_{i}")[:31]
            used.add(sheet)
            t0 = time.time()
            needed = {k: v for k, v in params.items() if f":{k}" in q}
            df = pd.read_sql_query(q, con, params=needed or None)
            secs = time.time() - t0
            if not a.no_totals and len(df):
                num = df.select_dtypes("number").columns
                if len(num):
                    tot = {c: df[c].sum() for c in num}
                    tot[df.columns[0]] = "TOTAL" if df.columns[0] not in num else tot.get(df.columns[0])
                    df = pd.concat([df, pd.DataFrame([tot])], ignore_index=True)
            df.to_excel(xw, sheet_name=sheet, index=False)
            log.append({"Sheet": sheet, "Rows": len(df) - (1 if not a.no_totals and len(df) and len(df.select_dtypes('number').columns) else 0),
                        "Seconds": round(secs, 2), "SQL": q})
            print(f"{sheet}: {log[-1]['Rows']:,} rows ({secs:.2f}s)")
        pd.DataFrame(log).to_excel(xw, sheet_name="Queries", index=False)
    con.close()

    wb = load_workbook(a.out)
    for ws in wb.worksheets:
        for c in ws[1]:
            c.font = Font(bold=True)
        if ws.title != "Queries":
            ws.auto_filter.ref = ws.dimensions
            if not a.no_totals and ws.max_row > 1 and ws.cell(ws.max_row, 1).value == "TOTAL":
                for c in ws[ws.max_row]:
                    c.font = Font(bold=True)
        for col in ws.columns:
            w = max(len(str(c.value)) if c.value is not None else 0 for c in col[:1000]) + 2
            ws.column_dimensions[get_column_letter(col[0].column)].width = min(max(w, 8), 60)
            for c in col[1:]:
                if isinstance(c.value, float):
                    c.number_format = "#,##0.00;[Red]-#,##0.00"
        ws.freeze_panes = "A2"
    wb.save(a.out)
    print(f"Saved: {a.out}")


if __name__ == "__main__":
    main()
