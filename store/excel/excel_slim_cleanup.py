#!/usr/bin/env python3
"""單一 Excel 檔案瘦身與格式垃圾清理 (covers py2_xl_10)

Big file sizes usually come from formatting that runs to row 1,048,576,
thousands of unused styles, or leftover conditional formats and data
validations far below the data. This script finds the real last row and column
with data on every sheet and removes what lies beyond.

Input : --file book.xlsx. The original is never changed.
        Files with charts, pictures, pivot tables or macros are refused, because
        openpyxl (the library used) does not keep those; open them in Excel and
        use the VBA "trim used range" module instead. --report only measures.
Output: <name>_slim.xlsx and a report printed and saved as <name>_slim_report.csv:
        each sheet's used range before and after, row / column formats removed,
        conditional formats and validations removed or trimmed, file size before
        and after.

Example
    python excel_slim_cleanup.py --file bloated_tb.xlsx
    python excel_slim_cleanup.py --file bloated_tb.xlsx --report

Dependencies: openpyxl
"""
import argparse
import os
import csv
import zipfile
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter, range_boundaries

BLOCK = ("xl/drawings/", "xl/charts/", "xl/pivotTables/", "xl/pivotCache/", "xl/vbaProject.bin", "xl/media/")


def default_out(src, name):
    """Default output: PYSTORE_DATA_OUT when run from the toolbox, else next to the input."""
    return Path(os.environ.get("PYSTORE_DATA_OUT") or Path(src).parent) / name


def last_data(ws):
    lr = lc = 0
    for row in ws.iter_rows():
        for c in row:
            if c.value is not None and c.value != "":
                lr, lc = max(lr, c.row), max(lc, c.column)
    return lr, lc


def main():
    ap = argparse.ArgumentParser(description="Slim an Excel file by removing formatting beyond the data")
    ap.add_argument("--file", required=True)
    ap.add_argument("--report", action="store_true", help="measure only, do not write a new file")
    ap.add_argument("--out")
    a = ap.parse_args()
    src = Path(a.file)
    with zipfile.ZipFile(src) as z:
        blocked = sorted({b for n in z.namelist() for b in BLOCK if n.startswith(b)})
    if blocked:
        raise SystemExit(f"{src.name} has {', '.join(blocked)}; openpyxl would drop them. Use the VBA module in Excel instead.")
    wb = load_workbook(src)
    rows = []
    for ws in wb.worksheets:
        before = ws.dimensions
        lr, lc = last_data(ws)
        lr, lc = max(lr, 1), max(lc, 1)
        removed_cells = 0
        for row in list(ws.iter_rows(min_row=1)):
            for c in row:
                if c.row > lr or c.column > lc:
                    if (c.row, c.column) in ws._cells:
                        del ws._cells[(c.row, c.column)]
                        removed_cells += 1
        rd = [r for r in list(ws.row_dimensions) if r > lr]
        for r in rd:
            del ws.row_dimensions[r]
        cd = [k for k in list(ws.column_dimensions) if ws.column_dimensions[k].min and ws.column_dimensions[k].min > lc]
        for k in cd:
            del ws.column_dimensions[k]
        cf_removed = 0
        for rng in list(ws.conditional_formatting._cf_rules):
            c1, r1, c2, r2 = range_boundaries(str(rng.sqref).split()[0])
            if r1 > lr or c1 > lc:
                del ws.conditional_formatting._cf_rules[rng]
                cf_removed += 1
        dv_fixed = 0
        for dv in list(ws.data_validations.dataValidation):
            new = []
            for r in str(dv.sqref).split():
                c1, r1, c2, r2 = range_boundaries(r)
                if r1 > lr or c1 > lc:
                    continue
                new.append(f"{get_column_letter(c1)}{r1}:{get_column_letter(min(c2, lc))}{min(r2, lr)}")
            if new != str(dv.sqref).split():
                dv_fixed += 1
                if new:
                    dv.sqref = " ".join(new)
                else:
                    ws.data_validations.dataValidation.remove(dv)
        rows.append({"Sheet": ws.title, "Used Range Before": before, "Last Data Cell": f"{get_column_letter(lc)}{lr}",
                     "Empty Cells Removed": removed_cells, "Row Formats Removed": len(rd), "Column Formats Removed": len(cd),
                     "Cond. Formats Removed": cf_removed, "Validations Trimmed": dv_fixed})
    out = Path(a.out or default_out(src, src.stem + "_slim.xlsx"))
    size0 = src.stat().st_size
    if not a.report:
        wb.save(out)
        size1 = out.stat().st_size
    rep = out.with_name(src.stem + "_slim_report.csv")
    with open(rep, "w", newline="", encoding="utf-8-sig") as fh:
        w = csv.DictWriter(fh, fieldnames=list(rows[0].keys()))
        w.writeheader()
        w.writerows(rows)
    for r in rows:
        print(f"{r['Sheet']}: {r['Used Range Before']} -> A1:{r['Last Data Cell']}, {r['Empty Cells Removed']} empty formatted cells removed")
    if a.report:
        print(f"report only: {size0 / 1024:,.0f} KB now -> {rep}")
    else:
        print(f"{size0 / 1024:,.0f} KB -> {size1 / 1024:,.0f} KB  ({out})")


if __name__ == "__main__":
    main()
