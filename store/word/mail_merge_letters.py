#!/usr/bin/env python3
"""Excel list -> one Word letter / notice per row (covers py_doc_01).

Template: a normal .docx where you type placeholders {{Column Name}} using the
          exact header names of your Excel file, e.g.
              Dear {{Contact}},
              Our records show HK${{Balance}} due from {{Company}} at {{As At}}.
          Placeholders work in paragraphs, tables, headers and footers, and
          keep the formatting of the text around them (bold, font...).
Data    : Excel/CSV, row 1 = headers. Numbers are written with 2 decimals
          and thousands separators (--raw-numbers to switch off); dates as
          d Month yyyy (--date-format to change).
Output  : <out-dir>/<NNN>_<value of --name-col>.docx  (+ a merge_log.csv)
          Rows with "N" in a column called "Send" are skipped.
          Any placeholder left in a letter (typo in the header) is reported.

Example
    python mail_merge_letters.py --template reminder.docx --data customers.xlsx --name-col Company
    python mail_merge_letters.py --template notice.docx --data staff.csv --date-format "%d/%m/%Y"

Dependencies: python-docx, pandas
"""
import argparse
import csv
import re
from datetime import date, datetime
from pathlib import Path

import pandas as pd
from docx import Document

PH_RE = re.compile(r"\{\{[^{}]+\}\}")


# ---------- placeholder replacement that keeps run formatting ----------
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


def all_paragraphs(doc):
    yield from iter_paragraphs(doc)
    for s in doc.sections:
        for part in (s.header, s.footer, s.first_page_header, s.first_page_footer, s.even_page_header, s.even_page_footer):
            if part is not None and not part.is_linked_to_previous:
                yield from iter_paragraphs(part)


def fill(doc, mapping):
    for p in all_paragraphs(doc):
        if "{{" in p.text:
            replace_in_paragraph(p, mapping)
    return sorted({m for p in all_paragraphs(doc) for m in PH_RE.findall(p.text)})
# ------------------------------------------------------------------------


def fmt(v, date_fmt, raw):
    if v is None or (isinstance(v, float) and pd.isna(v)) or v is pd.NaT:
        return ""
    if isinstance(v, (pd.Timestamp, datetime, date)):
        return v.strftime(date_fmt).lstrip("0")
    if isinstance(v, float) and not raw:
        return f"{v:,.2f}"
    if isinstance(v, int) and not raw:
        return f"{v:,}"
    return str(v)


def main():
    ap = argparse.ArgumentParser(description="Word mail merge from Excel")
    ap.add_argument("--template", required=True)
    ap.add_argument("--data", required=True)
    ap.add_argument("--sheet")
    ap.add_argument("--name-col", help="column used in the file name")
    ap.add_argument("--out-dir", default="letters")
    ap.add_argument("--date-format", default="%d %B %Y")
    ap.add_argument("--raw-numbers", action="store_true")
    a = ap.parse_args()

    p = Path(a.data)
    df = pd.read_csv(p) if p.suffix.lower() == ".csv" else pd.read_excel(p, sheet_name=a.sheet or 0)
    df.columns = [str(c).strip() for c in df.columns]
    out = Path(a.out_dir)
    out.mkdir(parents=True, exist_ok=True)
    log = []
    n = 0
    for i, row in df.iterrows():
        if "Send" in df.columns and str(row["Send"]).strip().upper() == "N":
            continue
        if row.isna().all():
            continue
        mapping = {"{{" + c + "}}": fmt(row[c], a.date_format, a.raw_numbers) for c in df.columns}
        doc = Document(a.template)
        left = fill(doc, mapping)
        label = fmt(row[a.name_col], a.date_format, True) if a.name_col and a.name_col in df.columns else f"row{i + 2}"
        label = re.sub(r'[\\/:*?"<>|\r\n\t]+', "_", label).strip()[:60] or f"row{i + 2}"
        n += 1
        path = out / f"{n:03d}_{label}.docx"
        doc.save(path)
        log.append({"row": i + 2, "file": path.name, "unfilled_placeholders": " ".join(left)})
        if left:
            print(f"WARNING {path.name}: placeholders not filled: {', '.join(left)}")

    with open(out / "merge_log.csv", "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=["row", "file", "unfilled_placeholders"])
        w.writeheader()
        w.writerows(log)
    print(f"{n} letter(s) saved in {out}")


if __name__ == "__main__":
    main()
