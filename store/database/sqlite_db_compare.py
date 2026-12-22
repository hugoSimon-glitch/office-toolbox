#!/usr/bin/env python3
"""兩份 SQLite 資料庫差異比較工具 (covers py2_db_01)

Input : two SQLite files, --a old.db --b new.db (both opened read-only).
        Optional --key "table=col1,col2" (repeatable) to also compare the rows of
        that table by its key columns.
Output: Excel (--out) with
          "Tables"   each table: in A / in B, row count in A and B, difference
          "Columns"  columns only in A, only in B, or with a different type
          "Indexes"  indexes only in one database
          "Rows <table>" (when --key given) rows only in A, only in B, and rows
                     whose values changed (with the changed columns listed)

Example
    python sqlite_db_compare.py --a ledger_2026_11.db --b ledger_2026_12.db
    python sqlite_db_compare.py --a old.db --b new.db --key "invoices=invoice_no" --key "lines=invoice_no,line_no"

Dependencies: sqlite3 (standard library), pandas, openpyxl
"""
import argparse
import sqlite3
from pathlib import Path

import pandas as pd

def save_excel(sheets, out, money_cols=(), pct_cols=()):
    """Write {sheet name: DataFrame} to a formatted .xlsx (bold header, frozen row 1,
    auto column width, #,##0.00 on money columns, 0.0% on percent columns)."""
    from openpyxl.styles import Font
    from openpyxl.utils import get_column_letter
    with pd.ExcelWriter(out, engine="openpyxl") as xw:
        for name, df in sheets.items():
            df.to_excel(xw, sheet_name=name[:31], index=False)
            ws = xw.sheets[name[:31]]
            for i, col in enumerate(df.columns, 1):  # text starting with "=" stays text, never a formula
                if not pd.api.types.is_numeric_dtype(df[col]) and df[col].astype(str).str.startswith("=").any():
                    for cell in ws[get_column_letter(i)][1:]:
                        if isinstance(cell.value, str) and cell.value.startswith("="):
                            cell.data_type = "s"
            for c in ws[1]:
                c.font = Font(bold=True)
            ws.freeze_panes = "A2"
            for i, col in enumerate(df.columns, 1):
                letter = get_column_letter(i)
                width = max([len(str(col))] + [len(str(v)) for v in df[col].head(500)]) + 2
                ws.column_dimensions[letter].width = min(max(width, 8), 60)
                fmt = "#,##0.00" if col in money_cols else ("0.0%" if col in pct_cols else None)
                if fmt:
                    for cell in ws[letter][1:]:
                        cell.number_format = fmt
    return out


def read_table(path, sheet=None):
    """Read .xlsx/.xls/.csv into a DataFrame with stripped column names."""
    p = Path(path)
    if p.suffix.lower() in (".csv", ".txt"):
        df = pd.read_csv(p, encoding="utf-8-sig")
    else:
        df = pd.read_excel(p, sheet_name=sheet or 0)
    df.columns = [str(c).strip() for c in df.columns]
    return df


def to_date(series):
    """Parse dates: ISO (2026-12-31) first, then day-first (31/12/2026)."""
    s = series.astype(str).str.strip()
    iso = pd.to_datetime(s.where(s.str.match(r"^\d{4}-\d{1,2}-\d{1,2}")), errors="coerce", format="%Y-%m-%d")
    iso = iso.fillna(pd.to_datetime(s.where(s.str.match(r"^\d{4}-\d{1,2}-\d{1,2}")).str[:10], errors="coerce", format="%Y-%m-%d"))
    rest = pd.to_datetime(s.where(iso.isna()), errors="coerce", dayfirst=True, format="mixed")
    return iso.fillna(rest)


def ro(path):
    return sqlite3.connect(f"file:{Path(path).resolve().as_posix()}?mode=ro", uri=True)


def schema(con):
    tables = [r[0] for r in con.execute("SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%' ORDER BY name")]
    cols = {t: {r[1]: (r[2] or "").upper() for r in con.execute(f'PRAGMA table_info("{t}")')} for t in tables}
    idx = {r[0]: r[1] for r in con.execute("SELECT name, tbl_name FROM sqlite_master WHERE type='index' AND sql IS NOT NULL")}
    counts = {t: con.execute(f'SELECT COUNT(*) FROM "{t}"').fetchone()[0] for t in tables}
    return tables, cols, idx, counts


def main():
    ap = argparse.ArgumentParser(description="Compare two SQLite databases")
    ap.add_argument("--a", required=True)
    ap.add_argument("--b", required=True)
    ap.add_argument("--key", action="append", default=[], help='"table=col1,col2"')
    ap.add_argument("--out", default="db_compare.xlsx")
    a = ap.parse_args()
    ca, cb = ro(a.a), ro(a.b)
    ta, cola, ia, na = schema(ca)
    tb, colb, ib, nb = schema(cb)
    trows = []
    for t in sorted(set(ta) | set(tb)):
        trows.append({"Table": t, "In A": t in ta, "In B": t in tb, "Rows A": na.get(t), "Rows B": nb.get(t),
                      "Difference": (nb.get(t) or 0) - (na.get(t) or 0)})
    crows = []
    for t in sorted(set(ta) & set(tb)):
        for c in sorted(set(cola[t]) | set(colb[t])):
            if c not in colb[t]:
                crows.append({"Table": t, "Column": c, "Issue": "only in A", "Type A": cola[t][c], "Type B": ""})
            elif c not in cola[t]:
                crows.append({"Table": t, "Column": c, "Issue": "only in B", "Type A": "", "Type B": colb[t][c]})
            elif cola[t][c] != colb[t][c]:
                crows.append({"Table": t, "Column": c, "Issue": "type differs", "Type A": cola[t][c], "Type B": colb[t][c]})
    irows = [{"Index": i, "Table": ia.get(i) or ib.get(i), "Issue": "only in A" if i in ia else "only in B"}
             for i in sorted(set(ia) ^ set(ib))]
    sheets = {"Tables": pd.DataFrame(trows),
              "Columns": pd.DataFrame(crows) if crows else pd.DataFrame([{"Issue": "no column differences"}]),
              "Indexes": pd.DataFrame(irows) if irows else pd.DataFrame([{"Issue": "no index differences"}])}
    for spec in a.key:
        t, keys = spec.split("=", 1)
        keys = [k.strip() for k in keys.split(",")]
        if t not in ta or t not in tb:
            print(f"skip rows of {t}: not in both databases")
            continue
        da = pd.read_sql_query(f'SELECT * FROM "{t}"', ca)
        db = pd.read_sql_query(f'SELECT * FROM "{t}"', cb)
        m = da.merge(db, on=keys, how="outer", suffixes=(" (A)", " (B)"), indicator=True)
        common = [c for c in da.columns if c in db.columns and c not in keys]
        out = []
        for _, r in m.iterrows():
            if r["_merge"] == "left_only":
                out.append({**{k: r[k] for k in keys}, "Status": "only in A"})
            elif r["_merge"] == "right_only":
                out.append({**{k: r[k] for k in keys}, "Status": "only in B"})
            else:
                changed = [c for c in common if not (pd.isna(r[f"{c} (A)"]) and pd.isna(r[f"{c} (B)"])) and r[f"{c} (A)"] != r[f"{c} (B)"]]
                if changed:
                    out.append({**{k: r[k] for k in keys}, "Status": "changed", "Columns": ", ".join(changed),
                                "A values": ", ".join(str(r[f"{c} (A)"]) for c in changed),
                                "B values": ", ".join(str(r[f"{c} (B)"]) for c in changed)})
        sheets[f"Rows {t}"[:31]] = pd.DataFrame(out) if out else pd.DataFrame([{"Status": "rows identical"}])
    save_excel(sheets, a.out)
    print(f"{len(trows)} tables, {len(crows)} column differences -> {a.out}")


if __name__ == "__main__":
    main()
