#!/usr/bin/env python3
"""Apply a standard accounting layout to every sheet of a workbook (covers py_xl_03).

For each worksheet (or --sheets A,B):
  * one font for the whole sheet (FONT_NAME / FONT_SIZE)
  * header row bold, light grey fill, bottom border, wrap text, frozen
  * numeric cells: #,##0.00 with negatives in red brackets, e.g. (1,234.00)
    (cells already formatted as % or dates are left alone)
  * date cells: yyyy-mm-dd
  * conditional format: any negative number in the used range shown red
  * column widths fitted to content (max MAX_WIDTH)
  * AutoFilter on the header row
Saves to a new file (<name>_formatted.xlsx) unless --in-place.

Example
    python format_accounting.py --input report.xlsx
    python format_accounting.py --input report.xlsx --header-row 3 --sheets "P&L,BS" --in-place

Dependencies: openpyxl
"""
import argparse
import os
import datetime as dt
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

FONT_NAME = "Arial"
FONT_SIZE = 10
MAX_WIDTH = 50
NUM_FMT = "#,##0.00_);[Red](#,##0.00);\"-\"_)"
DATE_FMT = "yyyy-mm-dd"


def default_out(src, name):
    """Default output: PYSTORE_DATA_OUT when run from the toolbox, else next to the input."""
    return Path(os.environ.get("PYSTORE_DATA_OUT") or Path(src).parent) / name


def main():
    ap = argparse.ArgumentParser(description="Accounting formatting")
    ap.add_argument("--input", required=True)
    ap.add_argument("--sheets", help="comma separated sheet names (default all)")
    ap.add_argument("--header-row", type=int, default=1)
    ap.add_argument("--in-place", action="store_true")
    ap.add_argument("--no-filter", action="store_true")
    args = ap.parse_args()

    wb = load_workbook(args.input)
    names = [s.strip() for s in args.sheets.split(",")] if args.sheets else wb.sheetnames
    hdr_fill = PatternFill("solid", fgColor="D9D9D9")
    thin = Side(style="thin", color="000000")
    h = args.header_row
    for name in names:
        ws = wb[name]
        if ws.max_row < 1:
            continue
        last_col = get_column_letter(ws.max_column)
        for row in ws.iter_rows():
            for c in row:
                if type(c).__name__ == "MergedCell":
                    continue
                bold = c.row == h
                c.font = Font(name=FONT_NAME, size=FONT_SIZE, bold=bold or (c.font.bold if c.font else False),
                              color=c.font.color if c.font and c.font.color else None)
                if c.row <= h:
                    continue
                if isinstance(c.value, (dt.datetime, dt.date)):
                    c.number_format = DATE_FMT
                elif isinstance(c.value, (int, float)) and not isinstance(c.value, bool):
                    if "%" not in c.number_format and "yy" not in c.number_format.lower():
                        c.number_format = NUM_FMT
                elif isinstance(c.value, str) and c.value.startswith("="):
                    if c.number_format == "General":
                        c.number_format = NUM_FMT
        for c in ws[h]:
            if type(c).__name__ == "MergedCell":
                continue
            c.fill = hdr_fill
            c.border = Border(bottom=thin)
            c.alignment = Alignment(wrap_text=True, vertical="center")
        ws.freeze_panes = ws.cell(h + 1, 1)
        rng = f"A{h + 1}:{last_col}{max(ws.max_row, h + 1)}"
        ws.conditional_formatting.add(rng, CellIsRule(operator="lessThan", formula=["0"], font=Font(color="C00000")))
        if not args.no_filter:
            ws.auto_filter.ref = f"A{h}:{last_col}{ws.max_row}"
        for col in ws.columns:
            w = 0
            for c in col[:2000]:
                v = c.value
                if v is None:
                    continue
                s = f"{v:,.2f}" if isinstance(v, (int, float)) and not isinstance(v, bool) else str(v)
                w = max(w, len(s) if c.row != h else min(len(s), 20))
            ws.column_dimensions[get_column_letter(col[0].column)].width = min(max(w + 2, 8), MAX_WIDTH)

    out = args.input if args.in_place else str(default_out(Path(args.input), Path(args.input).stem + "_formatted.xlsx"))
    wb.save(out)
    print(f"Formatted {len(names)} sheet(s) -> {out}")


if __name__ == "__main__":
    main()
