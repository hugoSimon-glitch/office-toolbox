#!/usr/bin/env python3
"""Excel 工作表批量轉獨立 CSV UTF-8 BOM (covers py2_xl_04)

Input : --file workbook.xlsx (or --folder of workbooks). Formulas are exported
        as the values Excel last saved (open and save the file in Excel first
        if it was made by a program that does not calculate). Hidden sheets are
        skipped unless --include-hidden.
Output: one CSV per sheet in --out-dir (default "csv_out"), named
        <workbook>__<sheet>.csv, UTF-8 with BOM so Excel shows Chinese correctly.
        Dates are written as YYYY-MM-DD (YYYY-MM-DD HH:MM when they have a time),
        numbers without thousand separators, empty trailing rows and columns removed.

Example
    python sheets_to_csv.py --file tb_dec.xlsx
    python sheets_to_csv.py --folder exports --out-dir csv --include-hidden

Dependencies: pandas, openpyxl
"""
import argparse
import csv
import re
from datetime import date, datetime, time
from pathlib import Path

from openpyxl import load_workbook


def cell_out(v):
    if v is None:
        return ""
    if isinstance(v, datetime):
        return v.strftime("%Y-%m-%d %H:%M") if (v.hour or v.minute) else v.strftime("%Y-%m-%d")
    if isinstance(v, date):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, time):
        return v.strftime("%H:%M:%S")
    if isinstance(v, float) and v.is_integer() and abs(v) < 1e15:
        return str(int(v))
    return str(v)


def main():
    ap = argparse.ArgumentParser(description="Export every sheet to its own UTF-8 CSV")
    ap.add_argument("--file")
    ap.add_argument("--folder")
    ap.add_argument("--include-hidden", action="store_true")
    ap.add_argument("--out-dir", default="csv_out")
    a = ap.parse_args()
    files = [Path(a.file)] if a.file else []
    if a.folder:
        files += sorted(p for p in Path(a.folder).iterdir() if p.suffix.lower() in (".xlsx", ".xlsm") and not p.name.startswith("~$"))
    if not files:
        ap.error("give --file or --folder")
    out = Path(a.out_dir)
    out.mkdir(parents=True, exist_ok=True)
    for f in files:
        wb = load_workbook(f, data_only=True, read_only=True)
        for ws in wb.worksheets:
            if ws.sheet_state != "visible" and not a.include_hidden:
                print(f"skip hidden sheet {f.name}/{ws.title}")
                continue
            rows = [[cell_out(v) for v in r] for r in ws.iter_rows(values_only=True)]
            while rows and not any(rows[-1]):
                rows.pop()
            width = max((max((i + 1 for i, v in enumerate(r) if v != ""), default=0) for r in rows), default=0)
            rows = [r[:width] + [""] * (width - len(r[:width])) for r in rows]
            name = re.sub(r'[\\/:*?"<>|]+', "_", f"{f.stem}__{ws.title}") + ".csv"
            with open(out / name, "w", newline="", encoding="utf-8-sig") as fh:
                csv.writer(fh).writerows(rows)
            print(f"{f.name} / {ws.title}: {len(rows)} rows -> {out / name}")
        wb.close()


if __name__ == "__main__":
    main()
