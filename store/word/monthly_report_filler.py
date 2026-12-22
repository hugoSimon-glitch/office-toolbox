#!/usr/bin/env python3
"""Fill a Word management report with KPI figures and tables from Excel (covers py_doc_08).

Excel workbook (--data):
  * sheet "KPI" with two columns: Name | Value   (e.g. Revenue | 1234567.8)
    -> each {{Name}} in the Word template is replaced by the value
       (numbers formatted #,##0 or with --decimals; % for names ending in %)
  * any other sheet, e.g. "PL_Summary", can be inserted as a Word table by
    putting a paragraph containing only {{TABLE:PL_Summary}} in the template
Template (--template): your normal report .docx with the placeholders.
    {{Period}} and {{Report Date}} are always available.
Output: filled report .docx (formatting of the template kept), plus a list
        of placeholders that had no value.

Example
    python monthly_report_filler.py --template mgmt_report_tpl.docx --data kpi_dec.xlsx --period "December 2026"

Dependencies: python-docx, pandas
"""
import argparse
import os
import numbers
import re
from datetime import date
from pathlib import Path

import pandas as pd
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt

TABLE_RE = re.compile(r"^\s*\{\{TABLE:([^}]+)\}\}\s*$")


def default_out(src, name):
    """Default output: PYSTORE_DATA_OUT when run from the toolbox, else next to the input."""
    return Path(os.environ.get("PYSTORE_DATA_OUT") or Path(src).parent) / name


def replace_in_paragraph(p, mapping):
    for old, new in mapping.items():
        start = 0
        while True:
            full = "".join(r.text for r in p.runs)
            idx = full.find(old, start)
            if idx < 0:
                break
            pos, s_run, e_run = 0, None, None
            for i, r in enumerate(p.runs):
                ln = len(r.text)
                if s_run is None and idx < pos + ln:
                    s_run, s_off = i, idx - pos
                if s_run is not None and idx + len(old) <= pos + ln:
                    e_run, e_off = i, idx + len(old) - pos
                    break
                pos += ln
            if s_run is None or e_run is None:
                break
            runs = p.runs
            if s_run == e_run:
                runs[s_run].text = runs[s_run].text[:s_off] + new + runs[s_run].text[e_off:]
            else:
                runs[s_run].text = runs[s_run].text[:s_off] + new
                for k in range(s_run + 1, e_run):
                    runs[k].text = ""
                runs[e_run].text = runs[e_run].text[e_off:]
            start = idx + len(new)


def iter_paragraphs(container):
    for p in container.paragraphs:
        yield p
    for t in container.tables:
        for row in t.rows:
            for cell in row.cells:
                yield from iter_paragraphs(cell)


def fmt_value(name, v, decimals):
    if isinstance(v, numbers.Number) and not isinstance(v, bool) and not pd.isna(v):
        if name.strip().endswith("%"):
            return f"{v * 100:.1f}%" if abs(v) <= 1.5 else f"{v:.1f}%"
        s = f"{abs(v):,.{decimals}f}"
        return f"({s})" if v < 0 else s
    if isinstance(v, pd.Timestamp):
        return v.strftime("%d %B %Y")
    return "" if v is None or (isinstance(v, float) and pd.isna(v)) else str(v)


def insert_table_after(paragraph, df, decimals):
    tbl = paragraph.part.document.add_table(rows=1, cols=len(df.columns))
    tbl.style = "Table Grid"
    for c, h in zip(tbl.rows[0].cells, df.columns):
        c.text = str(h)
        for r in c.paragraphs[0].runs:
            r.bold = True
    for _, row in df.iterrows():
        cells = tbl.add_row().cells
        for c, v in zip(cells, row):
            c.text = fmt_value("", v, decimals)
            if isinstance(v, numbers.Number) and not isinstance(v, bool):
                c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
    for row in tbl.rows:
        for c in row.cells:
            for p in c.paragraphs:
                for r in p.runs:
                    r.font.size = Pt(9)
    paragraph._p.addnext(tbl._tbl)           # move the new table to the placeholder spot
    return tbl


def main():
    ap = argparse.ArgumentParser(description="Fill Word report from Excel KPIs")
    ap.add_argument("--template", required=True)
    ap.add_argument("--data", required=True)
    ap.add_argument("--period", default=date.today().strftime("%B %Y"))
    ap.add_argument("--decimals", type=int, default=0)
    ap.add_argument("--out")
    a = ap.parse_args()

    sheets = pd.read_excel(a.data, sheet_name=None)
    mapping = {"{{Period}}": a.period, "{{Report Date}}": date.today().strftime("%d %B %Y")}
    if "KPI" in sheets:
        kpi = sheets["KPI"]
        for _, r in kpi.iterrows():
            name = str(r.iloc[0]).strip()
            mapping["{{" + name + "}}"] = fmt_value(name, r.iloc[1], a.decimals)

    doc = Document(a.template)
    # tables first (placeholders alone in a paragraph)
    n_tables = 0
    for p in list(doc.paragraphs):
        m = TABLE_RE.match(p.text)
        if m:
            name = m.group(1).strip()
            if name in sheets:
                insert_table_after(p, sheets[name], a.decimals)
                p._p.getparent().remove(p._p)
                n_tables += 1
            else:
                print(f"WARNING no sheet '{name}' for {p.text.strip()}")
    for p in iter_paragraphs(doc):
        if "{{" in p.text:
            replace_in_paragraph(p, mapping)
    for s in doc.sections:
        for part in (s.header, s.footer):
            if not part.is_linked_to_previous:
                for p in iter_paragraphs(part):
                    replace_in_paragraph(p, mapping)
    left = sorted({m for p in iter_paragraphs(doc) for m in re.findall(r"\{\{[^{}]+\}\}", p.text)})
    period_tag = re.sub(r"[^\w]+", "_", a.period)
    out = a.out or str(default_out(Path(a.template), f"Report_{period_tag}.docx"))
    doc.save(out)
    print(f"{len(mapping)} value(s), {n_tables} table(s) inserted -> {out}")
    if left:
        print("Placeholders with no value:", ", ".join(left))


if __name__ == "__main__":
    main()
