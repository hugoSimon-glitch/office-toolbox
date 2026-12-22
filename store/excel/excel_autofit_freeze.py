#!/usr/bin/env python3
"""Excel 批量加上/更新自動欄寬與凍結標題 (covers py2_xl_01)

Input : --folder of .xlsx files (or --file one file). For every sheet:
          * column width fitted to the longest shown value (numbers measured
            with their number format, e.g. 1,234,567.89), so no "#####"
          * the header row frozen: the first row that has text in most of its
            used cells (within the first 10 rows), or --header-row N
          * header row bold, AutoFilter on the header (--no-filter to skip)
        --max-width caps very long text columns (default 60).
Output: copies in --out-dir (default "formatted"); with --inplace the files are
        changed where they are after a .bak copy is made. Files with macros
        (.xlsm) are skipped: open those in Excel instead.
        Note: openpyxl keeps cell values, formats and formulas, but charts and
        pictures in the file may be lost, so files with charts are skipped
        unless you add --force.

Example
    python excel_autofit_freeze.py --folder month_end_reports
    python excel_autofit_freeze.py --file tb.xlsx --header-row 3 --inplace

Dependencies: openpyxl
"""
import argparse
import shutil
import zipfile
from datetime import date, datetime
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter


def shown(v, fmt):
    if v is None:
        return ""
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        sec = (fmt or "General").split(";")[0]
        if sec == "General":
            return str(v) if float(v).is_integer() else f"{v:.10g}"
        dec = sec.split(".")[1].count("0") if "." in sec else 0
        if "%" in sec:
            return f"{v * 100:.{dec}f}%"
        return f"{v:,.{dec}f}" if "," in sec else f"{v:.{dec}f}"
    if isinstance(v, (date, datetime)):
        return "2026-12-31 00:00" if isinstance(v, datetime) and (v.hour or v.minute) else "31/12/2026"
    s = str(v)
    if s.startswith("="):
        return "0" * 12
    return max(s.split("\n"), key=len)


def width_of(s):
    return sum(2 if ord(ch) > 0x2E80 else 1 for ch in s)


def header_row(ws):
    best = 1
    for r in range(1, min(ws.max_row, 10) + 1):
        vals = [c.value for c in ws[r]]
        filled = [v for v in vals if v not in (None, "")]
        if len(filled) >= 2 and sum(isinstance(v, str) for v in filled) >= 0.6 * len(filled):
            return r
    return best


def has_drawings(path):
    with zipfile.ZipFile(path) as z:
        return any(n.startswith(("xl/drawings/", "xl/charts/")) for n in z.namelist())


def process(path, dest, a):
    wb = load_workbook(path)
    for ws in wb.worksheets:
        if ws.max_row < 1 or ws.max_column < 1:
            continue
        hr = a.header_row or header_row(ws)
        widths, last_r, last_c = {}, hr, 1
        for row in ws.iter_rows():
            for c in row:
                if c.value is None:
                    continue
                last_r, last_c = max(last_r, c.row), max(last_c, c.column)
                w = width_of(shown(c.value, c.number_format))
                widths[c.column] = max(widths.get(c.column, 0), w)
        for col, w in widths.items():
            ws.column_dimensions[get_column_letter(col)].width = min(max(w + 2, 6), a.max_width)
        for c in ws[hr]:
            if c.value not in (None, ""):
                c.font = Font(name=c.font.name, size=c.font.size, bold=True, color=c.font.color)
        ws.freeze_panes = ws.cell(row=hr + 1, column=1)
        if not a.no_filter and last_r > hr:
            ws.auto_filter.ref = f"A{hr}:{get_column_letter(last_c)}{last_r}"
    wb.save(dest)


def main():
    ap = argparse.ArgumentParser(description="Autofit columns and freeze header rows in Excel files")
    ap.add_argument("--folder")
    ap.add_argument("--file")
    ap.add_argument("--header-row", type=int)
    ap.add_argument("--max-width", type=float, default=60)
    ap.add_argument("--no-filter", action="store_true")
    ap.add_argument("--inplace", action="store_true")
    ap.add_argument("--force", action="store_true", help="also process files with charts or pictures")
    ap.add_argument("--out-dir", default="formatted")
    a = ap.parse_args()
    files = [Path(a.file)] if a.file else []
    if a.folder:
        files += sorted(p for p in Path(a.folder).glob("*.xlsx") if not p.name.startswith("~$"))
    if not files:
        ap.error("give --file or --folder (.xlsx)")
    out = Path(a.out_dir)
    for f in files:
        if f.suffix.lower() != ".xlsx":
            print(f"SKIP {f.name}: only .xlsx")
            continue
        if has_drawings(f) and not a.force:
            print(f"SKIP {f.name}: has charts or pictures (add --force to process anyway)")
            continue
        if a.inplace:
            shutil.copy2(f, f.with_suffix(".xlsx.bak"))
            dest = f
        else:
            out.mkdir(parents=True, exist_ok=True)
            dest = out / f.name
        try:
            process(f, dest, a)
            print(f"done {f.name} -> {dest}")
        except Exception as e:
            print(f"SKIP {f.name}: {e}")


if __name__ == "__main__":
    main()
