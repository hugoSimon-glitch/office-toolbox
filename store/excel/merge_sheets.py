#!/usr/bin/env python3
"""Merge every sheet of a workbook into one table with a _SheetName column (covers py_xl_02).

Input : one .xlsx (all sheets), or --folder to merge the first sheet (or all
        sheets with --all-sheets) of every Excel/CSV file in a folder.
        Columns are lined up by header name (case / spaces ignored); a sheet
        missing a column gets blanks. Sheets whose names match --skip
        (regex) are left out, e.g. --skip "Summary|TOC".
Output: one .xlsx "Merged" (+ "Sources" with row counts per sheet/file).

Example
    python merge_sheets.py --input branches.xlsx --out merged.xlsx
    python merge_sheets.py --folder monthly_reports --all-sheets --skip "Cover|Notes"
    python merge_sheets.py --input data.xlsx --header-row 3     (headers on row 3)

Dependencies: pandas, openpyxl
"""
import argparse
import re
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter


def norm(c):
    return re.sub(r"\s+", " ", str(c)).strip()


def main():
    ap = argparse.ArgumentParser(description="Merge sheets into one table")
    ap.add_argument("--input", help="workbook to merge")
    ap.add_argument("--folder", help="merge files in this folder instead")
    ap.add_argument("--all-sheets", action="store_true", help="with --folder: every sheet, not just the first")
    ap.add_argument("--skip", default="", help="regex of sheet names to skip")
    ap.add_argument("--header-row", type=int, default=1)
    ap.add_argument("--out", default="Merged.xlsx")
    args = ap.parse_args()

    frames, sources = [], []

    def add(df, sheet, file):
        df = df.dropna(how="all")
        df.columns = [norm(c) for c in df.columns]
        df = df.loc[:, [not c.startswith("Unnamed:") for c in df.columns]]
        df.insert(0, "_SheetName", sheet)
        if file:
            df.insert(0, "_File", file)
        frames.append(df)
        sources.append({"File": file or Path(args.input).name, "Sheet": sheet, "Rows": len(df)})

    skip = re.compile(args.skip, re.I) if args.skip else None
    if args.input:
        sheets = pd.read_excel(args.input, sheet_name=None, header=args.header_row - 1)
        for name, df in sheets.items():
            if skip and skip.search(name):
                continue
            add(df, name, None)
    elif args.folder:
        for p in sorted(Path(args.folder).iterdir()):
            if p.name.startswith("~$"):
                continue
            if p.suffix.lower() == ".csv":
                add(pd.read_csv(p, header=args.header_row - 1), p.stem, p.name)
            elif p.suffix.lower() in (".xlsx", ".xlsm", ".xls"):
                sheets = pd.read_excel(p, sheet_name=None if args.all_sheets else 0, header=args.header_row - 1)
                if isinstance(sheets, pd.DataFrame):
                    sheets = {pd.ExcelFile(p).sheet_names[0]: sheets}
                for name, df in sheets.items():
                    if skip and skip.search(name):
                        continue
                    add(df, name, p.name)
    else:
        raise SystemExit("Give --input or --folder")

    if not frames:
        raise SystemExit("Nothing to merge.")
    # line up columns case-insensitively, keep first spelling seen
    canon = {}
    for f in frames:
        for c in f.columns:
            canon.setdefault(c.lower(), c)
    frames = [f.rename(columns={c: canon[c.lower()] for c in f.columns}) for f in frames]
    merged = pd.concat(frames, ignore_index=True, sort=False)

    with pd.ExcelWriter(args.out, engine="openpyxl") as xw:
        merged.to_excel(xw, sheet_name="Merged", index=False)
        pd.DataFrame(sources).to_excel(xw, sheet_name="Sources", index=False)
    wb = load_workbook(args.out)
    for ws in wb.worksheets:
        for c in ws[1]:
            c.font = Font(bold=True)
        for col in ws.columns:
            w = max(len(str(c.value)) if c.value is not None else 0 for c in col[:500]) + 2
            ws.column_dimensions[get_column_letter(col[0].column)].width = min(max(w, 8), 45)
        ws.freeze_panes = "A2"
    wb.save(args.out)
    print(f"Merged {len(sources)} sheet(s), {len(merged)} row(s), {merged.shape[1]} column(s) -> {args.out}")


if __name__ == "__main__":
    main()
