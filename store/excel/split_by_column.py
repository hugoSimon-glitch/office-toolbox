#!/usr/bin/env python3
"""Split one master sheet into one .xlsx per department / client (covers idea_excel_split, py_xl_01).

Input : Excel/CSV master table; --by is the column to split on.
Output: folder with <value>_<yyyymmdd>.xlsx for each distinct value, same
        columns, header bold, frozen, auto width, amounts formatted.
        A summary file _split_summary.csv (value, rows, file, total of --sum-col).

Example
    python split_by_column.py --input month_end.xlsx --by Department --out-dir split
    python split_by_column.py --input ar.xlsx --by Client --sum-col Amount --keep-formats

--keep-formats copies number formats / column widths from the master sheet
(Excel input only; slower). Blank values go to "_Blank".
Characters not allowed in file names are replaced with "_".

Dependencies: pandas, openpyxl
"""
import argparse
import re
from datetime import date
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter


def read_table(path, sheet=None):
    path = Path(path)
    if path.suffix.lower() in (".csv", ".txt"):
        return pd.read_csv(path)
    return pd.read_excel(path, sheet_name=sheet or 0)


def safe(s):
    s = re.sub(r'[\\/:*?"<>|\[\]\r\n\t]+', "_", str(s)).strip().strip(".")
    return (s or "_Blank")[:80]


def main():
    ap = argparse.ArgumentParser(description="Split a sheet into one workbook per value")
    ap.add_argument("--input", required=True)
    ap.add_argument("--sheet")
    ap.add_argument("--by", required=True, help="column to split on")
    ap.add_argument("--out-dir", default="split_output")
    ap.add_argument("--sum-col", help="optional amount column to total in the summary")
    ap.add_argument("--keep-formats", action="store_true")
    args = ap.parse_args()

    df = read_table(args.input, args.sheet)
    if args.by not in df.columns:
        raise SystemExit(f"Column '{args.by}' not found. Columns are: {list(df.columns)}")
    out_dir = Path(args.out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    stamp = date.today().strftime("%Y%m%d")

    fmts, widths = {}, {}
    if args.keep_formats and Path(args.input).suffix.lower().startswith(".xls"):
        wb0 = load_workbook(args.input, read_only=False)
        ws0 = wb0[args.sheet] if args.sheet else wb0.worksheets[0]
        for i, c in enumerate(ws0[2] if ws0.max_row >= 2 else ws0[1], start=1):
            fmts[i] = c.number_format
            widths[i] = ws0.column_dimensions[get_column_letter(i)].width

    key = df[args.by].fillna("").astype(str).str.strip().str.replace(r"\.0$", "", regex=True)
    summary = []
    for val, part in df.groupby(key, sort=True):
        name = safe(val if val else "_Blank")
        path = out_dir / f"{name}_{stamp}.xlsx"
        part.to_excel(path, index=False, sheet_name=name[:31])
        wb = load_workbook(path)
        ws = wb.active
        for c in ws[1]:
            c.font = Font(bold=True)
        ws.freeze_panes = "A2"
        for col in ws.columns:
            i = col[0].column
            letter = get_column_letter(i)
            if widths.get(i):
                ws.column_dimensions[letter].width = widths[i]
            else:
                w = max(len(str(c.value)) if c.value is not None else 0 for c in col) + 2
                ws.column_dimensions[letter].width = min(max(w, 8), 50)
            for c in col[1:]:
                if fmts.get(i) and fmts[i] != "General":
                    c.number_format = fmts[i]
                elif isinstance(c.value, float):
                    c.number_format = "#,##0.00;[Red]-#,##0.00"
        wb.save(path)
        total = round(pd.to_numeric(part[args.sum_col], errors="coerce").sum(), 2) if args.sum_col else None
        summary.append({"Value": val or "(blank)", "Rows": len(part), "File": path.name, "Total": total})

    pd.DataFrame(summary).to_csv(out_dir / "_split_summary.csv", index=False, encoding="utf-8-sig")
    print(f"{len(summary)} file(s) written to {out_dir}  (rows in: {len(df)}, rows out: {sum(s['Rows'] for s in summary)})")


if __name__ == "__main__":
    main()
