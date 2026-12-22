#!/usr/bin/env python3
"""報表 FAQ / SOP 手冊自動由 JSON 生成 Word (covers py2_doc_09)

You keep the procedure as a JSON file; the script lays it out the same way
every time.

Input : --json sop.json. Make a starter file with --sample. Structure:
          {
            "title": "Month-End Closing SOP", "company": "ABC Limited",
            "owner": "Finance", "version": "1.0", "effective": "2027-01-01",
            "purpose": "...", "scope": "...",
            "sections": [
              {"heading": "Bank reconciliation",
               "steps": [
                 {"step": "Download bank statements", "who": "AP clerk", "when": "WD1",
                  "detail": "...", "tip": "...", "warning": "...", "check": "..."}
               ],
               "faq": [{"q": "...", "a": "..."}]}
            ],
            "history": [{"version": "1.0", "date": "2026-12-20", "by": "Hugo", "change": "First issue"}]
          }
Output: .docx (--out, default "<title>.docx") with a title block and document
        control table (owner, version, effective date), purpose and scope,
        each section as Heading 1 with a steps table (No., step, who, when,
        details), tips, warnings in a shaded box, a sign-off checklist (☐),
        FAQ as question and answer, and the version history at the end.

Example
    python sop_from_json.py --sample > month_end_sop.json
    python sop_from_json.py --json month_end_sop.json
    python sop_from_json.py --json ap_sop.json --out AP_SOP_v2.docx

Dependencies: python-docx (json is in the standard library)
"""
import argparse
import json
import sys

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor

SAMPLE = {
    "title": "Month-End Closing SOP", "company": "ABC Limited", "owner": "Finance", "version": "1.0",
    "effective": "2027-01-01", "purpose": "Close the books by working day 5 with every balance sheet account reconciled.",
    "scope": "All Hong Kong entities.",
    "sections": [
        {"heading": "Bank reconciliation",
         "steps": [{"step": "Download bank statements", "who": "AP clerk", "when": "WD1", "detail": "Save PDF to the month folder.",
                    "check": "All bank accounts downloaded"},
                   {"step": "Prepare reconciliation", "who": "Accountant", "when": "WD2",
                    "detail": "Match GL to bank; list outstanding cheques and deposits in transit.",
                    "tip": "Run the bank PDF tool first.", "warning": "Items older than 6 months need follow-up.",
                    "check": "Difference is zero"}],
         "faq": [{"q": "What if a cheque is stale?", "a": "Reverse it after 6 months and reissue if needed."}]}],
    "history": [{"version": "1.0", "date": "2026-12-20", "by": "Finance", "change": "First issue"}],
}


def shade(cell, color="F2F2F2"):
    tcPr = cell._tc.get_or_add_tcPr()
    s = OxmlElement("w:shd")
    s.set(qn("w:val"), "clear")
    s.set(qn("w:color"), "auto")
    s.set(qn("w:fill"), color)
    tcPr.append(s)


def kv_table(doc, pairs):
    t = doc.add_table(rows=0, cols=2)
    t.style = "Table Grid"
    for k, v in pairs:
        c = t.add_row().cells
        c[0].text, c[1].text = k, str(v)
        c[0].paragraphs[0].runs[0].bold = True
        shade(c[0])
    doc.add_paragraph()


def box(doc, label, text, color):
    t = doc.add_table(rows=1, cols=1)
    t.style = "Table Grid"
    c = t.rows[0].cells[0]
    shade(c, color)
    r = c.paragraphs[0].add_run(f"{label}: ")
    r.bold = True
    c.paragraphs[0].add_run(text)


def main():
    ap = argparse.ArgumentParser(description="Build an SOP / FAQ Word manual from JSON")
    ap.add_argument("--json")
    ap.add_argument("--sample", action="store_true", help="print a starter JSON")
    ap.add_argument("--out")
    a = ap.parse_args()
    if a.sample:
        sys.stdout.reconfigure(encoding="utf-8")
        print(json.dumps(SAMPLE, ensure_ascii=False, indent=2))
        return
    if not a.json:
        ap.error("give --json (or --sample to get a starter file)")
    d = json.load(open(a.json, encoding="utf-8-sig"))
    doc = Document()
    st = doc.styles["Normal"]
    st.font.size = Pt(10.5)
    st.element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "Microsoft JhengHei")
    doc.add_heading(d.get("title", "SOP"), level=0)
    kv_table(doc, [("Company", d.get("company", "")), ("Owner", d.get("owner", "")), ("Version", d.get("version", "")),
                   ("Effective date", d.get("effective", ""))])
    for k in ("purpose", "scope"):
        if d.get(k):
            doc.add_heading(k.title(), level=1)
            doc.add_paragraph(d[k])
    for s in d.get("sections", []):
        doc.add_heading(s.get("heading", ""), level=1)
        steps = s.get("steps", [])
        if steps:
            t = doc.add_table(rows=1, cols=5)
            t.style = "Table Grid"
            for i, h in enumerate(("No.", "Step", "Who", "When", "Details")):
                t.rows[0].cells[i].text = h
                t.rows[0].cells[i].paragraphs[0].runs[0].bold = True
                shade(t.rows[0].cells[i], "D9E2F3")
            for n, stp in enumerate(steps, 1):
                c = t.add_row().cells
                c[0].text, c[1].text, c[2].text, c[3].text = str(n), stp.get("step", ""), stp.get("who", ""), stp.get("when", "")
                c[4].text = stp.get("detail", "")
            doc.add_paragraph()
            for n, stp in enumerate(steps, 1):
                if stp.get("tip"):
                    box(doc, f"Tip (step {n})", stp["tip"], "E2EFDA")
                    doc.add_paragraph()
                if stp.get("warning"):
                    box(doc, f"Warning (step {n})", stp["warning"], "FCE4D6")
                    doc.add_paragraph()
            checks = [stp["check"] for stp in steps if stp.get("check")]
            if checks:
                doc.add_heading("Sign-off checklist", level=2)
                for c in checks:
                    doc.add_paragraph(f"\u2610  {c}")
                doc.add_paragraph("Prepared by: ____________    Reviewed by: ____________    Date: ________")
        if s.get("faq"):
            doc.add_heading("FAQ", level=2)
            for f in s["faq"]:
                q = doc.add_paragraph()
                r = q.add_run("Q: " + f.get("q", ""))
                r.bold = True
                r.font.color.rgb = RGBColor(0x1F, 0x3A, 0x5F)
                doc.add_paragraph("A: " + f.get("a", ""))
    if d.get("history"):
        doc.add_heading("Version history", level=1)
        t = doc.add_table(rows=1, cols=4)
        t.style = "Table Grid"
        for i, h in enumerate(("Version", "Date", "By", "Change")):
            t.rows[0].cells[i].text = h
            t.rows[0].cells[i].paragraphs[0].runs[0].bold = True
        for h in d["history"]:
            c = t.add_row().cells
            c[0].text, c[1].text, c[2].text, c[3].text = (str(h.get(k, "")) for k in ("version", "date", "by", "change"))
    out = a.out or (d.get("title", "SOP").replace(" ", "_") + ".docx")
    doc.save(out)
    print(f"{len(d.get('sections', []))} section(s) -> {out}")


if __name__ == "__main__":
    main()
