#!/usr/bin/env python3
"""Find & replace in every .docx of a folder - contract year, company name ... (covers py_doc_05).

Pairs come from --pair "old=>new" (repeat the option) or from a 2-column
Excel/CSV (--pairs-file, columns Find, Replace). Replacements keep the
formatting of the text (bold, font) and also work when Word has split a
word into several "runs". Body, tables, headers and footers are searched.
Originals are NOT changed: results go to --out-dir (default
<folder>/replaced) with the same file names, plus replace_log.csv with the
count per file and pair.

Example
    python word_batch_replace.py --folder contracts --pair "2025=>2026" --pair "ABC Limited=>ABC Holdings Limited"
    python word_batch_replace.py --folder letters --pairs-file replace_list.xlsx --whole-word

Matching is case-sensitive by default (safer for legal names);
--ignore-case relaxes it. --whole-word stops "2025" matching inside "20251".

Dependencies: python-docx
"""
import argparse
import os
import csv
import re
from pathlib import Path

from docx import Document


def default_out(src, name):
    """Default output: PYSTORE_DATA_OUT when run from the toolbox, else next to the input."""
    return Path(os.environ.get("PYSTORE_DATA_OUT") or Path(src).parent) / name


def iter_paragraphs(container):
    for p in container.paragraphs:
        yield p
    for t in container.tables:
        for row in t.rows:
            for cell in row.cells:
                yield from iter_paragraphs(cell)


def all_paragraphs(doc):
    yield from iter_paragraphs(doc)
    seen = set()
    for s in doc.sections:
        for part in (s.header, s.footer, s.first_page_header, s.first_page_footer, s.even_page_header, s.even_page_footer):
            if part is not None and not part.is_linked_to_previous and id(part._element) not in seen:
                seen.add(id(part._element))
                yield from iter_paragraphs(part)


def replace_regex_in_paragraph(p, pattern, new):
    """Replace every match of pattern in p, keeping run formatting. Returns count."""
    n = 0
    start = 0
    while True:
        full = "".join(r.text for r in p.runs)
        m = pattern.search(full, start)
        if not m:
            return n
        idx, end = m.start(), m.end()
        pos, s_run, e_run = 0, None, None
        for i, r in enumerate(p.runs):
            ln = len(r.text)
            if s_run is None and idx < pos + ln:
                s_run, s_off = i, idx - pos
            if s_run is not None and end <= pos + ln:
                e_run, e_off = i, end - pos
                break
            pos += ln
        if s_run is None or e_run is None:
            return n
        runs = p.runs
        if s_run == e_run:
            runs[s_run].text = runs[s_run].text[:s_off] + new + runs[s_run].text[e_off:]
        else:
            runs[s_run].text = runs[s_run].text[:s_off] + new
            for k in range(s_run + 1, e_run):
                runs[k].text = ""
            runs[e_run].text = runs[e_run].text[e_off:]
        n += 1
        start = idx + len(new)


def load_pairs(a):
    pairs = []
    for item in a.pair or []:
        if "=>" not in item:
            raise SystemExit(f"Use old=>new, got: {item}")
        old, new = item.split("=>", 1)
        pairs.append((old, new))
    if a.pairs_file:
        p = Path(a.pairs_file)
        if p.suffix.lower() == ".csv":
            with open(p, newline="", encoding="utf-8-sig") as f:
                for row in csv.DictReader(f):
                    pairs.append((row["Find"], row.get("Replace") or ""))
        else:
            from openpyxl import load_workbook
            ws = load_workbook(p, data_only=True).active
            for r in ws.iter_rows(min_row=2, values_only=True):
                if r and r[0] not in (None, ""):
                    pairs.append((str(r[0]), "" if r[1] is None else str(r[1])))
    if not pairs:
        raise SystemExit("No pairs given (--pair or --pairs-file).")
    return pairs


def main():
    ap = argparse.ArgumentParser(description="Batch find & replace in Word files")
    ap.add_argument("--folder", required=True)
    ap.add_argument("--pair", action="append")
    ap.add_argument("--pairs-file")
    ap.add_argument("--ignore-case", action="store_true")
    ap.add_argument("--whole-word", action="store_true")
    ap.add_argument("--out-dir")
    a = ap.parse_args()

    pairs = load_pairs(a)
    flags = re.IGNORECASE if a.ignore_case else 0
    pats = []
    for old, new in pairs:
        pat = re.escape(old)
        if a.whole_word:
            pat = rf"(?<!\w){pat}(?!\w)"
        pats.append((old, re.compile(pat, flags), new))
    src = Path(a.folder)
    out = Path(a.out_dir) if a.out_dir else default_out(src / "_", "replaced")
    out.mkdir(parents=True, exist_ok=True)
    log = []
    files = sorted(p for p in src.glob("*.docx") if not p.name.startswith("~$"))
    for f in files:
        doc = Document(f)
        counts = {old: 0 for old, _, _ in pats}
        for p in all_paragraphs(doc):
            for old, pat, new in pats:
                if pat.search(p.text):
                    counts[old] += replace_regex_in_paragraph(p, pat, new)
        doc.save(out / f.name)
        for old, n in counts.items():
            log.append({"file": f.name, "find": old, "count": n})
        print(f"{f.name}: {sum(counts.values())} replacement(s)")
    with open(out / "replace_log.csv", "w", newline="", encoding="utf-8-sig") as fh:
        w = csv.DictWriter(fh, fieldnames=["file", "find", "count"])
        w.writeheader()
        w.writerows(log)
    print(f"{len(files)} file(s) saved to {out}")


if __name__ == "__main__":
    main()
