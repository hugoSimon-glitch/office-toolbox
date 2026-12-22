#!/usr/bin/env python3
"""Clean messy exported data: spaces, CHAR(160), full-width characters, text numbers (covers py_xl_05).

For every text cell (all sheets, or --sheets):
  * removes non-breaking spaces (CHAR(160)), zero-width spaces, tabs, line
    breaks, leading / trailing spaces, and squeezes double spaces
  * converts full-width characters to normal ones: ＡＢＣ１２３，．（） -> ABC123,.()
    (Chinese characters are not touched)
For columns you list in --num-cols (or every column with --all-numeric):
  * text numbers become real numbers: "1,234.50" -> 1234.5, "(1,234.50)" -> -1234.5,
    "1,234.50-" -> -1234.5, "HK$1,234" -> 1234, "12%" -> 0.12
  * text that keeps a leading zero (e.g. account 00123) is left as text
Writes <name>_clean.xlsx and prints what was changed per sheet.
Formulas are not touched.

Example
    python clean_text_numbers.py --input erp_export.xlsx --num-cols "Amount,Debit,Credit"
    python clean_text_numbers.py --input dump.xlsx --all-numeric

Dependencies: pandas, openpyxl  (openpyxl edits the cells in place so formats stay)
"""
import argparse
import os
import re
import unicodedata
from pathlib import Path

from openpyxl import load_workbook

ZW = dict.fromkeys(map(ord, "\u200b\u200c\u200d\ufeff"), None)
NUM_RE = re.compile(r"^\(?-?\s*(?:HK\$|US\$|\$|HKD|USD|RMB)?\s*-?\d[\d,]*(?:\.\d+)?\s*%?\)?-?$", re.I)


def default_out(src, name):
    """Default output: PYSTORE_DATA_OUT when run from the toolbox, else next to the input."""
    return Path(os.environ.get("PYSTORE_DATA_OUT") or Path(src).parent) / name


def clean_text(s):
    t = s.translate(ZW)
    t = unicodedata.normalize("NFKC", t)           # full-width -> half-width, NBSP -> space
    t = re.sub(r"[\t\r\n]+", " ", t)
    t = re.sub(r" {2,}", " ", t).strip()
    return t


def to_number(s):
    t = s.replace(" ", "")
    if not NUM_RE.match(t):
        return None
    if re.match(r"^0\d", t):                       # leading zero -> keep as text (codes)
        return None
    neg = (t.startswith("(") and t.endswith(")")) or t.startswith("-") or t.endswith("-")
    pct = t.endswith("%") or t.endswith("%)")
    digits = re.sub(r"[^\d.]", "", t)
    if digits.count(".") > 1 or not digits:
        return None
    v = float(digits)
    if pct:
        v = v / 100
    return -v if neg else v


def main():
    ap = argparse.ArgumentParser(description="Clean spaces / full-width / text numbers")
    ap.add_argument("--input", required=True)
    ap.add_argument("--sheets")
    ap.add_argument("--header-row", type=int, default=1)
    ap.add_argument("--num-cols", default="", help="headers of columns to convert to numbers")
    ap.add_argument("--all-numeric", action="store_true", help="try every column")
    ap.add_argument("--out")
    a = ap.parse_args()

    wb = load_workbook(a.input)
    names = [s.strip() for s in a.sheets.split(",")] if a.sheets else wb.sheetnames
    wanted = {c.strip().lower() for c in a.num_cols.split(",") if c.strip()}
    for name in names:
        ws = wb[name]
        hdr = {c.column: str(c.value).strip().lower() for c in ws[a.header_row] if c.value is not None}
        num_cols = {col for col, h in hdr.items() if a.all_numeric or h in wanted}
        n_txt = n_num = 0
        for row in ws.iter_rows():
            for c in row:
                if type(c).__name__ == "MergedCell" or not isinstance(c.value, str) or c.value.startswith("="):
                    continue
                new = clean_text(c.value)
                if c.row > a.header_row and c.column in num_cols:
                    v = to_number(new)
                    if v is not None:
                        c.value = v
                        if "%" in new:
                            c.number_format = "0.00%"
                        elif c.number_format in ("General", "@"):
                            c.number_format = "#,##0.00;[Red]-#,##0.00"
                        n_num += 1
                        continue
                if new != c.value:
                    c.value = new
                    n_txt += 1
        print(f"{name}: {n_txt} text cell(s) cleaned, {n_num} text number(s) converted")
    out = a.out or str(default_out(Path(a.input), Path(a.input).stem + "_clean.xlsx"))
    wb.save(out)
    print(f"Saved: {out}")


if __name__ == "__main__":
    main()
