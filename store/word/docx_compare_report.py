#!/usr/bin/env python3
"""兩份 Word 文件文字差異比對報告 (covers py2_doc_07)

Input : --old v1.docx --new v2.docx. Paragraph and table text are compared
        paragraph by paragraph, then word by word inside changed paragraphs
        (character by character for Chinese).
        --ignore-space treats differences in spaces only as no change.
Output: --out report.html (default "<new name>_vs_<old name>.html"):
          red strike-through = deleted, green underline = added,
          unchanged paragraphs folded to keep the report short
        and a Markdown summary .md next to it: counts of added, deleted and
        changed paragraphs, with each changed paragraph in a list.

Example
    python docx_compare_report.py --old agreement_v1.docx --new agreement_v2.docx
    python docx_compare_report.py --old a.docx --new b.docx --out changes.html --ignore-space

Dependencies: python-docx (difflib is in the standard library)
"""
import argparse
import difflib
import html
import re
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn


def paras(path):
    doc = Document(path)
    out = []
    for el in doc.element.body.iterchildren():
        tag = el.tag.split("}")[-1]
        if tag == "p":
            t = "".join(x.text or "" for x in el.iter(qn("w:t")))
            if t.strip():
                out.append(t)
        elif tag == "tbl":
            for tr in el.iter(qn("w:tr")):
                cells = ["".join(x.text or "" for x in tc.iter(qn("w:t"))).strip() for tc in tr.iter(qn("w:tc"))]
                if any(cells):
                    out.append(" | ".join(cells))
    return out


def tokens(s):
    return re.findall(r"[\u3400-\u9fff\uff00-\uffef]|[A-Za-z0-9_.,%$-]+|\s+|.", s)


def inline_diff(a, b):
    ta, tb = tokens(a), tokens(b)
    out = []
    for op, i1, i2, j1, j2 in difflib.SequenceMatcher(None, ta, tb, autojunk=False).get_opcodes():
        A, B = html.escape("".join(ta[i1:i2])), html.escape("".join(tb[j1:j2]))
        if op == "equal":
            out.append(A)
        if op in ("delete", "replace"):
            out.append(f"<del>{A}</del>")
        if op in ("insert", "replace"):
            out.append(f"<ins>{B}</ins>")
    return "".join(out)


def main():
    ap = argparse.ArgumentParser(description="Compare two Word documents")
    ap.add_argument("--old", required=True)
    ap.add_argument("--new", required=True)
    ap.add_argument("--ignore-space", action="store_true")
    ap.add_argument("--out")
    a = ap.parse_args()
    P0, P1 = paras(a.old), paras(a.new)
    key = (lambda s: re.sub(r"\s+", "", s)) if a.ignore_space else (lambda s: s)
    sm = difflib.SequenceMatcher(None, [key(p) for p in P0], [key(p) for p in P1], autojunk=False)
    body, md, counts = [], [], {"added": 0, "deleted": 0, "changed": 0}
    for op, i1, i2, j1, j2 in sm.get_opcodes():
        if op == "equal":
            n = i2 - i1
            body.append(f'<p class="same">... {n} unchanged paragraph(s) ...</p>' if n > 2 else
                        "".join(f"<p>{html.escape(p)}</p>" for p in P0[i1:i2]))
        elif op == "delete":
            for p in P0[i1:i2]:
                counts["deleted"] += 1
                body.append(f"<p><del>{html.escape(p)}</del></p>")
                md.append(f"- DELETED: {p}")
        elif op == "insert":
            for p in P1[j1:j2]:
                counts["added"] += 1
                body.append(f"<p><ins>{html.escape(p)}</ins></p>")
                md.append(f"- ADDED: {p}")
        else:
            old, new = P0[i1:i2], P1[j1:j2]
            for k in range(max(len(old), len(new))):
                o, n = (old[k] if k < len(old) else ""), (new[k] if k < len(new) else "")
                if o and n:
                    counts["changed"] += 1
                    body.append(f'<p class="chg">{inline_diff(o, n)}</p>')
                    md.append(f"- CHANGED: {o}\n  -> {n}")
                elif o:
                    counts["deleted"] += 1
                    body.append(f"<p><del>{html.escape(o)}</del></p>")
                    md.append(f"- DELETED: {o}")
                else:
                    counts["added"] += 1
                    body.append(f"<p><ins>{html.escape(n)}</ins></p>")
                    md.append(f"- ADDED: {n}")
    out = Path(a.out or f"{Path(a.new).stem}_vs_{Path(a.old).stem}.html")
    title = f"{Path(a.old).name} -> {Path(a.new).name}"
    css = ("body{font-family:Arial,'Microsoft JhengHei';max-width:900px;margin:auto;line-height:1.5}"
           "del{background:#fdd;color:#a00}ins{background:#dfd;color:#060;text-decoration:underline}"
           ".same{color:#888;font-style:italic}.chg{border-left:3px solid #e9a400;padding-left:8px}")
    summary = f"Added {counts['added']}, deleted {counts['deleted']}, changed {counts['changed']} paragraph(s)."
    out.write_text(f"<!DOCTYPE html><html><head><meta charset='utf-8'><title>{html.escape(title)}</title>"
                   f"<style>{css}</style></head><body><h2>{html.escape(title)}</h2><p><b>{summary}</b></p>"
                   + "\n".join(body) + "</body></html>", encoding="utf-8")
    out.with_suffix(".md").write_text(f"# {title}\n\n{summary}\n\n" + "\n".join(md) + "\n", encoding="utf-8")
    print(f"{summary} -> {out}")


if __name__ == "__main__":
    main()
