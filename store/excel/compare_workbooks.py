#!/usr/bin/env python3
"""Compare two versions of a report: columns, rows and changed cells (covers py_xl_04).

Two modes
  * --key "Invoice"  (recommended): rows are matched by a key column (or
    several: --key "Entity,Invoice"), so inserted / deleted / re-sorted
    rows do not cause false differences.
  * no --key: rows are compared by position (row 1 vs row 1 ...).
Reports
  "Summary"       column changes, row counts
  "Added rows"    rows only in NEW
  "Deleted rows"  rows only in OLD
  "Changed cells" key, column, old value, new value, difference
  "NEW marked"    the NEW sheet with changed cells yellow, added rows green
Numbers equal within --tol are treated as equal.

Example
    python compare_workbooks.py --old ar_v1.xlsx --new ar_v2.xlsx --key Invoice
    python compare_workbooks.py --old tb_nov.xlsx --new tb_dec.xlsx --sheet TB --key Account --tol 0.01

Dependencies: pandas, openpyxl
"""
import argparse
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter


def read_table(path, sheet=None):
    path = Path(path)
    if path.suffix.lower() in (".csv", ".txt"):
        return pd.read_csv(path, dtype=object)
    return pd.read_excel(path, sheet_name=sheet or 0, dtype=object)


def same(a, b, tol):
    if pd.isna(a) and pd.isna(b):
        return True
    try:
        return abs(float(a) - float(b)) <= tol
    except (TypeError, ValueError):
        return str(a).strip() == str(b).strip()


def main():
    ap = argparse.ArgumentParser(description="Compare two Excel versions")
    ap.add_argument("--old", required=True)
    ap.add_argument("--new", required=True)
    ap.add_argument("--sheet", help="sheet name in both files (default first)")
    ap.add_argument("--old-sheet")
    ap.add_argument("--new-sheet")
    ap.add_argument("--key", help="key column(s), comma separated")
    ap.add_argument("--tol", type=float, default=0.000001)
    ap.add_argument("--out", default="Compare_Result.xlsx")
    a = ap.parse_args()

    old = read_table(a.old, a.old_sheet or a.sheet)
    new = read_table(a.new, a.new_sheet or a.sheet)
    old.columns = [str(c).strip() for c in old.columns]
    new.columns = [str(c).strip() for c in new.columns]
    common = [c for c in new.columns if c in old.columns]
    summary = [("Columns only in OLD", ", ".join(c for c in old.columns if c not in new.columns) or "-"),
               ("Columns only in NEW", ", ".join(c for c in new.columns if c not in old.columns) or "-"),
               ("Rows OLD", len(old)), ("Rows NEW", len(new))]

    if a.key:
        keys = [k.strip() for k in a.key.split(",")]
        for k in keys:
            if k not in old.columns or k not in new.columns:
                raise SystemExit(f"Key column '{k}' must exist in both files.")
        mk = lambda df: df[keys].astype(str).apply(lambda r: " | ".join(v.strip().removesuffix(".0") for v in r), axis=1)
        old["_k"], new["_k"] = mk(old), mk(new)
        dup_o, dup_n = old["_k"].duplicated().sum(), new["_k"].duplicated().sum()
        if dup_o or dup_n:
            summary.append(("WARNING duplicate keys (old/new)", f"{dup_o}/{dup_n} - only first used"))
        o = old.drop_duplicates("_k").set_index("_k")
        n = new.drop_duplicates("_k").set_index("_k")
    else:
        old["_k"] = [f"row {i + 2}" for i in range(len(old))]
        new["_k"] = [f"row {i + 2}" for i in range(len(new))]
        o, n = old.set_index("_k"), new.set_index("_k")

    added = n.loc[n.index.difference(o.index, sort=False)]
    deleted = o.loc[o.index.difference(n.index, sort=False)]
    changes = []
    both = n.index.intersection(o.index, sort=False)
    for k in both:
        for c in common:
            if a.key and c in keys:
                continue
            ov, nv = o.at[k, c], n.at[k, c]
            if not same(ov, nv, a.tol):
                try:
                    diff = round(float(nv) - float(ov), 2)
                except (TypeError, ValueError):
                    diff = None
                changes.append({"Key": k, "Column": c, "Old": ov, "New": nv, "Difference": diff})
    summary += [("Rows added", len(added)), ("Rows deleted", len(deleted)), ("Cells changed", len(changes))]
    ch = pd.DataFrame(changes, columns=["Key", "Column", "Old", "New", "Difference"])

    with pd.ExcelWriter(a.out, engine="openpyxl") as xw:
        pd.DataFrame(summary, columns=["Item", "Value"]).to_excel(xw, sheet_name="Summary", index=False)
        added.reset_index(drop=True).to_excel(xw, sheet_name="Added rows", index=False)
        deleted.reset_index(drop=True).to_excel(xw, sheet_name="Deleted rows", index=False)
        ch.to_excel(xw, sheet_name="Changed cells", index=False)
        new.drop(columns="_k").to_excel(xw, sheet_name="NEW marked", index=False)

    wb = load_workbook(a.out)
    ws = wb["NEW marked"]
    yellow, green = PatternFill("solid", fgColor="FFFF00"), PatternFill("solid", fgColor="C6EFCE")
    col_idx = {c: i + 1 for i, c in enumerate(new.drop(columns="_k").columns)}
    pos = {k: i + 2 for i, k in enumerate(new["_k"])}
    for k in added.index:
        for cell in ws[pos[k]]:
            cell.fill = green
    for r in changes:
        ws.cell(pos[r["Key"]], col_idx[r["Column"]]).fill = yellow
    for w in wb.worksheets:
        for c in w[1]:
            c.font = Font(bold=True)
        for col in w.columns:
            width = max(len(str(c.value)) if c.value is not None else 0 for c in col[:500]) + 2
            w.column_dimensions[get_column_letter(col[0].column)].width = min(max(width, 8), 45)
    wb.save(a.out)

    for item, val in summary:
        print(f"{item}: {val}")
    print(f"Saved: {a.out}")


if __name__ == "__main__":
    main()
