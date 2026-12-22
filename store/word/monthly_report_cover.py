#!/usr/bin/env python3
"""自動產生月度工作報告 Word 封面與目錄 (covers py2_doc_02)

Input : --company, --title (default "Monthly Management Report"), --month YYYY-MM,
        --department, --prepared-by, --sections "Overview,Financial Results,..."
        Optional --data Excel: each sheet becomes a table under the section with
        the same name (or under "Appendix" when no section matches).
        Optional --logo image for the cover.
Output: .docx (--out, default "<department>_<month>_report.docx") with
          cover page (logo, company, title, department, month in words,
          prepared by, date, "CONFIDENTIAL"), then a table of contents
          (press F9 in Word, or right-click > Update Field, to fill page numbers),
          then each section as Heading 1 with a placeholder paragraph,
          tables with grid borders, bold header row, numbers right-aligned
          with thousand separators, page numbers "Page X of Y" in the footer.

Example
    python monthly_report_cover.py --company "ABC Limited" --month 2026-12 --department Finance --prepared-by Hugo
    python monthly_report_cover.py --company "ABC Limited" --month 2026-12 --department Finance --sections "Overview,Cash,AR,AP" --data dec_tables.xlsx

Dependencies: python-docx (pandas and openpyxl only for --data)
"""
import argparse
from datetime import date

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor


def field(paragraph, instr):
    run = paragraph.add_run()
    for kind, text in (("begin", None), (None, instr), ("separate", None), (None, "1"), ("end", None)):
        if kind:
            el = OxmlElement("w:fldChar")
            el.set(qn("w:fldCharType"), kind)
        else:
            el = OxmlElement("w:instrText" if text == instr else "w:t")
            el.set(qn("xml:space"), "preserve")
            el.text = text
        run._r.append(el)


def borders(table):
    tblPr = table._tbl.tblPr
    b = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        e = OxmlElement(f"w:{edge}")
        e.set(qn("w:val"), "single")
        e.set(qn("w:sz"), "4")
        e.set(qn("w:color"), "808080")
        b.append(e)
    tblPr.append(b)


def add_df(doc, df):
    t = doc.add_table(rows=1, cols=len(df.columns))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    borders(t)
    for i, c in enumerate(df.columns):
        cell = t.rows[0].cells[i]
        cell.text = str(c)
        cell.paragraphs[0].runs[0].bold = True
    for _, r in df.iterrows():
        cells = t.add_row().cells
        for i, v in enumerate(r):
            if isinstance(v, (int, float)) and v == v:
                cells[i].text = f"{v:,.2f}" if isinstance(v, float) else f"{v:,}"
                cells[i].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
            else:
                cells[i].text = "" if v != v else str(v)
    doc.add_paragraph()


def main():
    ap = argparse.ArgumentParser(description="Monthly report cover, contents and styles")
    ap.add_argument("--company", required=True)
    ap.add_argument("--title", default="Monthly Management Report")
    ap.add_argument("--month", required=True, help="YYYY-MM")
    ap.add_argument("--department", default="Finance")
    ap.add_argument("--prepared-by", default="")
    ap.add_argument("--sections", default="Executive Summary,Financial Results,Cash Flow,Receivables and Payables,Key Issues,Appendix")
    ap.add_argument("--data")
    ap.add_argument("--logo")
    ap.add_argument("--font", default="Arial")
    ap.add_argument("--out")
    a = ap.parse_args()
    y, m = (int(x) for x in a.month.split("-"))
    month_words = date(y, m, 1).strftime("%B %Y")
    doc = Document()
    st = doc.styles["Normal"]
    st.font.name, st.font.size = a.font, Pt(10.5)
    st.element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "Microsoft JhengHei")
    for n, size in ((1, 16), (2, 13), (3, 11)):
        h = doc.styles[f"Heading {n}"]
        h.font.name, h.font.size, h.font.color.rgb = a.font, Pt(size), RGBColor(0x1F, 0x3A, 0x5F)
    sec = doc.sections[0]
    sec.top_margin = sec.bottom_margin = Cm(2.2)
    sec.left_margin = sec.right_margin = Cm(2.2)
    sec.different_first_page_header_footer = True
    for _ in range(4):
        doc.add_paragraph()
    if a.logo:
        doc.add_picture(a.logo, width=Cm(4))
        doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
    for text, size, bold in ((a.company, 20, True), (a.title, 26, True), (a.department, 14, False),
                             (month_words, 16, False)):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(text)
        r.font.size, r.bold = Pt(size), bold
    for _ in range(6):
        doc.add_paragraph()
    info = doc.add_paragraph()
    info.alignment = WD_ALIGN_PARAGRAPH.CENTER
    info.add_run(f"Prepared by: {a.prepared_by}\n" if a.prepared_by else "").font.size = Pt(10)
    info.add_run(f"Date: {date.today():%d %B %Y}\n").font.size = Pt(10)
    c = info.add_run("CONFIDENTIAL")
    c.bold, c.font.size = True, Pt(10)
    doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
    doc.add_heading("Contents", level=1)
    field(doc.add_paragraph(), 'TOC \\o "1-3" \\h \\z \\u')
    doc.add_paragraph("(Right-click the contents and choose Update Field to show page numbers.)").runs[0].italic = True
    data = {}
    if a.data:
        import pandas as pd
        data = pd.read_excel(a.data, sheet_name=None)
    sections = [s.strip() for s in a.sections.split(",") if s.strip()]
    used = set()
    for s in sections:
        doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
        doc.add_heading(s, level=1)
        doc.add_paragraph("[Write this section here.]")
        for name, df in data.items():
            if name.strip().lower() == s.lower():
                add_df(doc, df)
                used.add(name)
    left = [n for n in data if n not in used]
    if left:
        doc.add_heading("Appendix tables", level=1)
        for n in left:
            doc.add_heading(n, level=2)
            add_df(doc, data[n])
    fp = sec.footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fp.add_run(f"{a.company} | {a.title} | {month_words} | Page ")
    field(fp, "PAGE")
    fp.add_run(" of ")
    field(fp, "NUMPAGES")
    out = a.out or f"{a.department}_{a.month}_report.docx".replace(" ", "_")
    doc.save(out)
    print(f"{len(sections)} sections, {len(data)} table(s) -> {out}")


if __name__ == "__main__":
    main()
