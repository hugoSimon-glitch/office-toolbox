#!/usr/bin/env python3
"""Word 文件批量轉純文字 / Markdown (covers py2_doc_01)

Input : --folder of .docx files (sub-folders too with --recursive), or --file one .docx.
        Old .doc files are not supported (save them as .docx first).
Output: one .md (or .txt with --txt) per document in --out-dir (default "md_out"):
          headings: Title -> #, Heading 1 -> ##, Heading 2 -> ### ...
          bold / italic and hyperlinks kept, bulleted and numbered lists -> "-" / "1.",
          tables -> Markdown tables, in the same order as in the document.
        Headers, footers, text boxes and tracked-change history are not included.
        A summary line per file shows paragraphs, tables and characters.

Example
    python docx_to_markdown.py --folder contracts
    python docx_to_markdown.py --file report.docx --out-dir for_ai --txt

Dependencies: python-docx
"""
import argparse
import re
from pathlib import Path

from docx import Document
from docx.table import Table
from docx.text.paragraph import Paragraph


def runs_md(p, plain):
    if plain:
        return p.text
    out = []
    for r in p.iter_inner_content():
        if hasattr(r, "url"):  # hyperlink
            t = r.text
            if t.strip():
                out.append(f"[{t}]({r.url})" if r.url else t)
            continue
        t = r.text
        if not t:
            continue
        if r.bold and t.strip():
            t = f"**{t.strip()}** " if t.endswith(" ") else f"**{t.strip()}**"
        elif r.italic and t.strip():
            t = f"*{t.strip()}*"
        out.append(t)
    return "".join(out) or p.text


def para_md(p, plain, counters):
    style = (p.style.name if p.style is not None else "") or ""
    text = runs_md(p, plain).strip()
    if not text:
        return ""
    m = re.match(r"Heading (\d)", style)
    if style == "Title":
        return text if plain else f"# {text}"
    if m:
        return text if plain else "#" * min(int(m.group(1)) + 1, 6) + " " + text
    numbered = p._p.pPr is not None and p._p.pPr.numPr is not None
    if "List Number" in style:
        counters["n"] += 1
        return f"{counters['n']}. {text}"
    counters["n"] = 0
    if "List" in style or numbered:
        return f"- {text}"
    return text


def table_md(t, plain):
    rows = [[c.text.replace("\n", " ").replace("|", "/").strip() for c in r.cells] for r in t.rows]
    if not rows:
        return ""
    if plain:
        return "\n".join("\t".join(r) for r in rows)
    w = max(len(r) for r in rows)
    rows = [r + [""] * (w - len(r)) for r in rows]
    return "\n".join(["| " + " | ".join(rows[0]) + " |", "|" + " --- |" * w] + ["| " + " | ".join(r) + " |" for r in rows[1:]])


def convert(path, plain):
    doc = Document(str(path))
    parts, counters, n_tables = [], {"n": 0}, 0
    for el in doc.element.body.iterchildren():
        tag = el.tag.split("}")[-1]
        if tag == "p":
            s = para_md(Paragraph(el, doc), plain, counters)
            if s:
                parts.append(s)
        elif tag == "tbl":
            n_tables += 1
            parts.append(table_md(Table(el, doc), plain))
    text = "\n\n".join(p for p in parts if p)
    return text, len(parts), n_tables


def main():
    ap = argparse.ArgumentParser(description="Word to Markdown / text")
    ap.add_argument("--folder")
    ap.add_argument("--file")
    ap.add_argument("--recursive", action="store_true")
    ap.add_argument("--txt", action="store_true", help="plain text instead of Markdown")
    ap.add_argument("--out-dir", default="md_out")
    a = ap.parse_args()
    files = [Path(a.file)] if a.file else []
    if a.folder:
        files += sorted((Path(a.folder).rglob if a.recursive else Path(a.folder).glob)("*.docx"))
    files = [f for f in files if not f.name.startswith("~$")]
    if not files:
        ap.error("no .docx found")
    out = Path(a.out_dir)
    out.mkdir(parents=True, exist_ok=True)
    for f in files:
        try:
            text, n, t = convert(f, a.txt)
        except Exception as e:
            print(f"SKIP {f.name}: {e}")
            continue
        dest = out / (f.stem + (".txt" if a.txt else ".md"))
        dest.write_text(text + "\n", encoding="utf-8")
        print(f"{f.name}: {n} blocks, {t} tables, {len(text):,} chars -> {dest}")


if __name__ == "__main__":
    main()
