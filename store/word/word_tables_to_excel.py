#!/usr/bin/env python3
"""Extract every table in Word file(s) to Excel, one sheet per table (covers py_doc_03).

Input : one .docx, or --folder (every .docx in it)
Output: <name>_tables.xlsx (one per Word file), or with --one-workbook a
        single workbook for the whole folder. Sheet names: T01, T02 ...
        (prefixed by the file name in one-workbook mode). An "Index" sheet
        lists each table with its size and the paragraph text just before it
        (usually the table caption / heading).
Cell values that look like numbers - 1,234.50  (1,234.50)  -5  12% - are
converted to real numbers (--keep-text to switch off). Merged cells are
repeated in each cell they cover. Nested tables are flattened to text.

Example
    python word_tables_to_excel.py --input audit_report.docx
    python word_tables_to_excel.py --folder contracts --one-workbook --out all_tables.xlsx

Dependencies: python-docx, pandas, openpyxl
"""
import argparse
import os
import re
from pathlib import Path

import pandas as pd
from docx import Document
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph
from openpyxl import load_workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

NUM_RE = re.compile(r"^\(?-?\s*(?:HK\$|\$)?\s*\d[\d,]*(?:\.\d+)?\s*%?\)?$")


def default_out(src, name):
    """Default output: PYSTORE_DATA_OUT when run from the toolbox, else next to the input."""
    return Path(os.environ.get("PYSTORE_DATA_OUT") or Path(src).parent) / name


def to_value(s, keep_text):
    t = s.strip()
    if keep_text or not NUM_RE.match(t) or re.match(r"^0\d", t):
        return t
    neg = t.startswith("(") or t.startswith("-")
    pct = t.endswith("%") or t.endswith("%)")
    v = float(re.sub(r"[^\d.]", "", t))
    v = v / 100 if pct else v
    return -v if neg else v


def tables_with_captions(doc):
    """Yield (table, text of the paragraph before it) in document order."""
    last_text = ""
    for el in doc.element.body.iterchildren():
        if el.tag == qn("w:p"):
            txt = Paragraph(el, doc).text.strip()
            if txt:
                last_text = txt
        elif el.tag == qn("w:tbl"):
            yield Table(el, doc), last_text


def table_to_rows(tbl, keep_text):
    rows = []
    for r in tbl.rows:
        rows.append([to_value(c.text, keep_text) for c in r.cells])
    width = max((len(r) for r in rows), default=0)
    return [r + [""] * (width - len(r)) for r in rows]


def main():
    ap = argparse.ArgumentParser(description="Word tables to Excel")
    ap.add_argument("--input")
    ap.add_argument("--folder")
    ap.add_argument("--one-workbook", action="store_true")
    ap.add_argument("--keep-text", action="store_true")
    ap.add_argument("--out")
    a = ap.parse_args()

    files = [Path(a.input)] if a.input else sorted(p for p in Path(a.folder).glob("*.docx") if not p.name.startswith("~$"))
    if not files:
        raise SystemExit("No .docx found.")

    def write(book_path, items):
        with pd.ExcelWriter(book_path, engine="openpyxl") as xw:
            idx = []
            for sheet, caption, rows, src in items:
                pd.DataFrame(rows).to_excel(xw, sheet_name=sheet, index=False, header=False)
                idx.append({"Sheet": sheet, "File": src, "Rows": len(rows), "Cols": len(rows[0]) if rows else 0, "Text before table": caption[:200]})
            pd.DataFrame(idx).to_excel(xw, sheet_name="Index", index=False)
        wb = load_workbook(book_path)
        for ws in wb.worksheets:
            for c in ws[1]:
                c.font = Font(bold=True)
            for col in ws.columns:
                w = max(len(str(c.value)) if c.value is not None else 0 for c in col) + 2
                ws.column_dimensions[get_column_letter(col[0].column)].width = min(max(w, 8), 60)
                for c in col:
                    if isinstance(c.value, float):
                        c.number_format = "#,##0.00;[Red](#,##0.00)"
        wb.move_sheet("Index", offset=-len(wb.sheetnames) + 1)
        wb.save(book_path)

    all_items = []
    for f in files:
        doc = Document(f)
        items = []
        for n, (tbl, cap) in enumerate(tables_with_captions(doc), start=1):
            rows = table_to_rows(tbl, a.keep_text)
            prefix = re.sub(r"[^\w]", "", f.stem)[:20] + "_" if a.one_workbook else ""
            items.append((f"{prefix}T{n:02d}"[:31], cap, rows, f.name))
        print(f"{f.name}: {len(items)} table(s)")
        if a.one_workbook:
            all_items += items
        elif items:
            write(a.out if (a.out and len(files) == 1) else default_out(f, f.stem + "_tables.xlsx"), items)
    if a.one_workbook and all_items:
        write(a.out or "word_tables.xlsx", all_items)


if __name__ == "__main__":
    main()
