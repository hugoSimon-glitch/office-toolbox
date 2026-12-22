#!/usr/bin/env python3
"""Scan a folder of Excel files for #REF!, #DIV/0!, #N/A ... (covers py_xl_09).

How it works: openpyxl reads each workbook twice
  * with data_only=True  -> the values Excel saved (shows the error results)
  * normally             -> the formulas (to show what caused the error)
It also flags formulas that contain "#REF!" in their text (a deleted range),
even if the cached value looks fine.
Note: values are the ones saved by Excel at the last save. A file created
by a script and never opened in Excel has no saved values; those cells show
as "not calculated" and only the #REF! text check applies.

Output: Formula_Errors.xlsx with File, Sheet, Cell, Error, Formula and a
        summary by file and error type. Sub-folders included with --recursive.

Example
    python scan_formula_errors.py --folder "Month end 2026-12"
    python scan_formula_errors.py --folder reports --recursive --out errors.xlsx

Dependencies: openpyxl
"""
import argparse
from collections import Counter
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

ERRORS = ("#REF!", "#DIV/0!", "#N/A", "#VALUE!", "#NAME?", "#NUM!", "#NULL!", "#SPILL!", "#CALC!", "#GETTING_DATA")


def scan(path: Path):
    found = []
    try:
        wv = load_workbook(path, data_only=True, read_only=True)
        wf = load_workbook(path, data_only=False, read_only=True)
    except Exception as e:                       # password-protected or corrupt
        return [(path, "", "", f"CANNOT OPEN: {type(e).__name__}", "")]
    for ws_v in wv.worksheets:
        ws_f = wf[ws_v.title]
        formulas = {}
        for row in ws_f.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("="):
                    formulas[c.coordinate] = c.value
        for row in ws_v.iter_rows():
            for c in row:
                v = c.value
                if isinstance(v, str) and v.strip().upper() in ERRORS:
                    found.append((path, ws_v.title, c.coordinate, v.strip().upper(), formulas.get(c.coordinate, "(constant)")))
        for coord, f in formulas.items():
            if "#REF!" in f.upper() and not any(x[1] == ws_v.title and x[2] == coord for x in found):
                found.append((path, ws_v.title, coord, "#REF! in formula", f))
    wv.close()
    wf.close()
    return found


def main():
    ap = argparse.ArgumentParser(description="Find formula errors in Excel files")
    ap.add_argument("--folder", required=True)
    ap.add_argument("--recursive", action="store_true")
    ap.add_argument("--out", default="Formula_Errors.xlsx")
    a = ap.parse_args()

    root = Path(a.folder)
    pattern = "**/*" if a.recursive else "*"
    files = sorted(p for p in root.glob(pattern) if p.suffix.lower() in (".xlsx", ".xlsm") and not p.name.startswith("~$"))
    rows = []
    for f in files:
        rows += scan(f)

    wb = Workbook()
    ws = wb.active
    ws.title = "Errors"
    ws.append(["File", "Sheet", "Cell", "Error", "Formula"])
    for p, sh, cell, err, formula in rows:
        ws.append([str(p.relative_to(root)), sh, cell, err, formula])
    ws2 = wb.create_sheet("Summary")
    ws2.append(["File", "Error", "Count"])
    for (fname, err), n in sorted(Counter((str(p.relative_to(root)), e) for p, _, _, e, _ in rows).items()):
        ws2.append([fname, err, n])
    for w in wb.worksheets:
        for c in w[1]:
            c.font = Font(bold=True)
        for col in w.columns:
            width = max(len(str(c.value)) if c.value is not None else 0 for c in col) + 2
            w.column_dimensions[get_column_letter(col[0].column)].width = min(max(width, 8), 70)
        w.freeze_panes = "A2"
    wb.save(a.out)
    print(f"Files scanned: {len(files)}  Error cells: {len(rows)}")
    for err, n in Counter(e for *_, e, _ in rows).most_common():
        print(f"  {err}: {n}")
    print(f"Saved: {a.out}")


if __name__ == "__main__":
    main()
