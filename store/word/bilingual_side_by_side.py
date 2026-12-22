#!/usr/bin/env python3
"""雙語 中/英 合約段落並排對照表 (covers py2_doc_04)

Input : --left  English version .docx, --right Chinese version .docx
        Paragraphs are paired in order. Two ways to pair:
          --by order    (default) the n-th paragraph with the n-th paragraph
          --by number   pair by clause numbers at the start of a paragraph
                        ("1.", "1.2", "(a)", "第一條", "第1條", "Clause 3"),
                        with unnumbered paragraphs kept in order after them
        Empty paragraphs are skipped; table text is included row by row.
Output: .docx (--out) in landscape with a 2-column table (left | right),
        header row repeated on each page, and a third narrow column "Check"
        marked "?" where one side is missing or the clause numbers differ.
        A summary line shows how many paragraphs each side had.

Example
    python bilingual_side_by_side.py --left agreement_en.docx --right agreement_tc.docx
    python bilingual_side_by_side.py --left en.docx --right tc.docx --by number --out compare.docx

Dependencies: python-docx
"""
import argparse
import re

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

CN_NUM = {"一": 1, "二": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9, "十": 10}


def cn_to_int(s):
    if s.isdigit():
        return int(s)
    if s == "十":
        return 10
    if s.startswith("十"):
        return 10 + CN_NUM.get(s[1:], 0)
    if "十" in s:
        a, b = s.split("十")
        return CN_NUM.get(a, 1) * 10 + (CN_NUM.get(b, 0) if b else 0)
    return CN_NUM.get(s)


def clause_no(text):
    t = text.strip()
    m = re.match(r"(?:clause|article|section)\s+(\d+(?:\.\d+)*)", t, re.I) or re.match(r"(\d+(?:\.\d+)*)[.)]?\s", t) \
        or re.match(r"\(([a-z]|[ivx]+)\)", t, re.I)
    if m:
        return m.group(1).lower().rstrip(".")
    m = re.match(r"第([一二三四五六七八九十\d]+)[條条章節]", t)
    if m:
        n = cn_to_int(m.group(1))
        return str(n) if n else None
    m = re.match(r"[（(]([a-z]|[ivx]+)[)）]", t, re.I)
    return m.group(1).lower() if m else None


def paragraphs(path):
    doc = Document(path)
    out = []
    for el in doc.element.body.iterchildren():
        tag = el.tag.split("}")[-1]
        if tag == "p":
            t = "".join(x.text or "" for x in el.iter(qn("w:t"))).strip()
            if t:
                out.append(t)
        elif tag == "tbl":
            for tr in el.iter(qn("w:tr")):
                cells = ["".join(x.text or "" for x in tc.iter(qn("w:t"))).strip() for tc in tr.iter(qn("w:tc"))]
                if any(cells):
                    out.append(" | ".join(cells))
    return out


def pair(left, right, by):
    if by == "order":
        n = max(len(left), len(right))
        return [(left[i] if i < len(left) else "", right[i] if i < len(right) else "") for i in range(n)]
    out, ri = [], 0
    rnums = [clause_no(r) for r in right]
    used = set()
    for l in left:
        k = clause_no(l)
        j = next((i for i, n in enumerate(rnums) if n and n == k and i not in used), None) if k else None
        if j is None:
            j = ri if ri < len(right) and ri not in used and not rnums[ri] else None
        if j is not None:
            used.add(j)
            ri = j + 1
            out.append((l, right[j]))
        else:
            out.append((l, ""))
    out += [("", r) for i, r in enumerate(right) if i not in used]
    return out


def main():
    ap = argparse.ArgumentParser(description="Bilingual side-by-side table")
    ap.add_argument("--left", required=True)
    ap.add_argument("--right", required=True)
    ap.add_argument("--by", choices=["order", "number"], default="order")
    ap.add_argument("--left-title", default="English")
    ap.add_argument("--right-title", default="中文")
    ap.add_argument("--out", default="side_by_side.docx")
    a = ap.parse_args()
    L, Rr = paragraphs(a.left), paragraphs(a.right)
    pairs = pair(L, Rr, a.by)
    doc = Document()
    sec = doc.sections[0]
    sec.orientation = WD_ORIENT.LANDSCAPE
    sec.page_width, sec.page_height = sec.page_height, sec.page_width
    sec.left_margin = sec.right_margin = Cm(1.5)
    st = doc.styles["Normal"]
    st.font.size = Pt(9.5)
    st.element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "Microsoft JhengHei")
    t = doc.add_table(rows=1, cols=3)
    t.style = "Table Grid"
    hdr = t.rows[0]
    for i, h in enumerate((a.left_title, a.right_title, "Check")):
        hdr.cells[i].text = h
        hdr.cells[i].paragraphs[0].runs[0].bold = True
    trPr = hdr._tr.get_or_add_trPr()
    th = OxmlElement("w:tblHeader")
    th.set(qn("w:val"), "true")
    trPr.append(th)
    flagged = 0
    for l, r in pairs:
        c = t.add_row().cells
        c[0].text, c[1].text = l, r
        bad = (not l or not r) or (clause_no(l) and clause_no(r) and clause_no(l) != clause_no(r))
        c[2].text = "?" if bad else ""
        flagged += bool(bad)
    for row in t.rows:
        row.cells[0].width, row.cells[1].width, row.cells[2].width = Cm(12.5), Cm(12.5), Cm(1.2)
    doc.save(a.out)
    print(f"left {len(L)} paragraphs, right {len(Rr)} paragraphs, {len(pairs)} rows, {flagged} to check -> {a.out}")


if __name__ == "__main__":
    main()
