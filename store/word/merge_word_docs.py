#!/usr/bin/env python3
"""Merge several Word files into one document, in file-name order (covers py_doc_04).

Input : --folder (all .docx, sorted by name - number them 01_, 02_ ... to
        control the order) or --files a.docx b.docx c.docx
Output: merged .docx. Each file starts on a new page (--no-page-break to
        run them on). Paragraphs, tables, pictures, bold/italic, styles that
        exist in the first document are kept.
Limits of python-docx (check the result):
  * headers / footers and page setup come from the FIRST file only
  * numbering (bullets / numbered lists) may restart or change style
  * styles that exist only in later files fall back to the first file's
  * comments, footnotes and charts in later files are not carried over
For a perfect merge use Word: Insert > Object > Text from File.

Example
    python merge_word_docs.py --folder board_pack --out Board_Pack_Dec2026.docx

Dependencies: python-docx
"""
import argparse
import copy
import io
from pathlib import Path

from docx import Document
from docx.enum.text import WD_BREAK
from docx.oxml.ns import qn


def append_doc(master, sub, page_break=True):
    if page_break:
        master.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
    body = master.element.body
    sect = body.find(qn("w:sectPr"))           # keep master's final section settings last
    for el in sub.element.body.iterchildren():
        if el.tag == qn("w:sectPr"):
            continue
        new = copy.deepcopy(el)
        # re-link pictures: copy each image into the master and point to it
        for blip in new.iter(qn("a:blip")):
            rid = blip.get(qn("r:embed"))
            if rid and rid in sub.part.related_parts:
                blob = sub.part.related_parts[rid].blob
                new_rid, _ = master.part.get_or_add_image(io.BytesIO(blob))
                blip.set(qn("r:embed"), new_rid)
        # hyperlinks: copy target URL
        for h in new.iter(qn("w:hyperlink")):
            rid = h.get(qn("r:id"))
            if rid and rid in sub.part.rels:
                rel = sub.part.rels[rid]
                if rel.is_external:
                    h.set(qn("r:id"), master.part.relate_to(rel.target_ref, rel.reltype, is_external=True))
        if sect is not None:
            sect.addprevious(new)
        else:
            body.append(new)


def main():
    ap = argparse.ArgumentParser(description="Merge Word documents")
    ap.add_argument("--folder")
    ap.add_argument("--files", nargs="*")
    ap.add_argument("--out", default="Merged.docx")
    ap.add_argument("--no-page-break", action="store_true")
    a = ap.parse_args()

    files = [Path(f) for f in a.files] if a.files else sorted(
        p for p in Path(a.folder).glob("*.docx") if not p.name.startswith("~$") and p.name != Path(a.out).name)
    if len(files) < 2:
        raise SystemExit("Need at least two .docx files.")
    master = Document(files[0])
    for f in files[1:]:
        append_doc(master, Document(f), not a.no_page_break)
        print(f"added {f.name}")
    master.save(a.out)
    print(f"{len(files)} file(s) merged -> {a.out}  (first: {files[0].name})")


if __name__ == "__main__":
    main()
