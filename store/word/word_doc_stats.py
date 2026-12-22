#!/usr/bin/env python3
"""Word report statistics: words, headings, tables, pictures (covers py_doc_09).

For each .docx (one file or a folder) reports:
  * English words and Chinese characters (counted separately - Word counts
    each Chinese character as a word, so "Word count" = both added)
  * paragraphs, empty paragraphs, headings by level (Heading 1/2/3 or
    "標題 1"...), tables (+ total rows), pictures, sections, comments
  * longest paragraph (words) - handy to spot walls of text
  * an outline of the headings (sheet "Outline")
Page count is not available without Word itself.
Output: Doc_Stats.xlsx (or --csv) + a short table on screen.

Example
    python word_doc_stats.py --folder "Board pack Dec 2026"
    python word_doc_stats.py --input report.docx

Dependencies: python-docx (pandas only for the Excel output)
"""
import argparse
import csv
import re
from pathlib import Path

from docx import Document

CJK = re.compile(r"[\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff]")
WORD = re.compile(r"[A-Za-z0-9][A-Za-z0-9'’\-.,/%$]*")


def heading_level(p):
    name = (p.style.name or "") if p.style is not None else ""
    m = re.match(r"(?:Heading|標題|标题)\s*(\d)", name, re.I)
    if m:
        return int(m.group(1))
    if name.lower() == "title":
        return 0
    return None


def stats(path):
    d = Document(path)
    paras = list(d.paragraphs)
    cells_text = []
    for t in d.tables:
        for row in t.rows:
            for c in row.cells:
                cells_text.append(c.text)
    all_text = "\n".join([p.text for p in paras] + cells_text)
    heads = {}
    outline = []
    longest = 0
    for p in paras:
        lv = heading_level(p)
        if lv is not None and p.text.strip():
            heads[lv] = heads.get(lv, 0) + 1
            outline.append((lv, p.text.strip()))
        longest = max(longest, len(WORD.findall(p.text)) + len(CJK.findall(p.text)))
    n_comments = 0
    try:
        n_comments = len(d.comments)                    # python-docx >= 1.2
    except AttributeError:
        pass
    eng = len(WORD.findall(all_text))
    cjk = len(CJK.findall(all_text))
    row = {
        "File": path.name, "Word count (Word-style)": eng + cjk, "English words": eng, "Chinese characters": cjk,
        "Paragraphs": len(paras), "Empty paragraphs": sum(1 for p in paras if not p.text.strip()),
        "Heading 1": heads.get(1, 0), "Heading 2": heads.get(2, 0), "Heading 3+": sum(v for k, v in heads.items() if k >= 3),
        "Tables": len(d.tables), "Table rows": sum(len(t.rows) for t in d.tables),
        "Pictures": len(d.inline_shapes), "Sections": len(d.sections), "Comments": n_comments,
        "Longest paragraph (words)": longest,
    }
    return row, [{"File": path.name, "Level": lv, "Heading": ("  " * max(lv - 1, 0)) + txt} for lv, txt in outline]


def main():
    ap = argparse.ArgumentParser(description="Word document statistics")
    ap.add_argument("--input")
    ap.add_argument("--folder")
    ap.add_argument("--out", default="Doc_Stats.xlsx")
    ap.add_argument("--csv", action="store_true")
    a = ap.parse_args()

    files = [Path(a.input)] if a.input else sorted(p for p in Path(a.folder).glob("*.docx") if not p.name.startswith("~$"))
    rows, outline = [], []
    for f in files:
        r, o = stats(f)
        rows.append(r)
        outline += o
        print(f"{f.name:<40} words {r['Word count (Word-style)']:>7,}  tables {r['Tables']:>3}  pictures {r['Pictures']:>3}  headings {r['Heading 1'] + r['Heading 2'] + r['Heading 3+']:>3}")
    if not rows:
        raise SystemExit("No .docx found.")
    if a.csv:
        out = a.out.rsplit(".", 1)[0] + ".csv"
        with open(out, "w", newline="", encoding="utf-8-sig") as fh:
            w = csv.DictWriter(fh, fieldnames=list(rows[0]))
            w.writeheader()
            w.writerows(rows)
    else:
        import pandas as pd
        out = a.out
        with pd.ExcelWriter(out, engine="openpyxl") as xw:
            pd.DataFrame(rows).to_excel(xw, sheet_name="Stats", index=False)
            pd.DataFrame(outline, columns=["File", "Level", "Heading"]).to_excel(xw, sheet_name="Outline", index=False)
    print(f"Saved: {out}")


if __name__ == "__main__":
    main()
