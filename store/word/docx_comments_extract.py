#!/usr/bin/env python3
"""Word 註解 Comments 抽取出 Excel 追蹤表 (covers py2_doc_06)

Reads the .docx XML directly (no Word needed).

Input : --file one .docx or --folder of .docx files.
Output: Excel (--out, default "comments_tracker.xlsx") with
          "Comments" file, comment no., author, initials, date/time, the text the
                     comment is attached to, comment text, reply-to (for replies),
                     Done (resolved in Word 2013+), and blank "Response" and
                     "Status" columns for you to fill in
          "By author" number of comments and open comments per author
        Date/time is shown as Word stores it (usually UTC).

Example
    python docx_comments_extract.py --file audit_report_v3.docx
    python docx_comments_extract.py --folder review_round2 --out round2_comments.xlsx

Dependencies: zipfile (standard library), lxml, pandas (openpyxl to write Excel)
"""
import argparse
import zipfile
from pathlib import Path

import pandas as pd
from lxml import etree

def save_excel(sheets, out, money_cols=(), pct_cols=()):
    """Write {sheet name: DataFrame} to a formatted .xlsx (bold header, frozen row 1,
    auto column width, #,##0.00 on money columns, 0.0% on percent columns)."""
    from openpyxl.styles import Font
    from openpyxl.utils import get_column_letter
    with pd.ExcelWriter(out, engine="openpyxl") as xw:
        for name, df in sheets.items():
            df.to_excel(xw, sheet_name=name[:31], index=False)
            ws = xw.sheets[name[:31]]
            for i, col in enumerate(df.columns, 1):  # text starting with "=" stays text, never a formula
                if not pd.api.types.is_numeric_dtype(df[col]) and df[col].astype(str).str.startswith("=").any():
                    for cell in ws[get_column_letter(i)][1:]:
                        if isinstance(cell.value, str) and cell.value.startswith("="):
                            cell.data_type = "s"
            for c in ws[1]:
                c.font = Font(bold=True)
            ws.freeze_panes = "A2"
            for i, col in enumerate(df.columns, 1):
                letter = get_column_letter(i)
                width = max([len(str(col))] + [len(str(v)) for v in df[col].head(500)]) + 2
                ws.column_dimensions[letter].width = min(max(width, 8), 60)
                fmt = "#,##0.00" if col in money_cols else ("0.0%" if col in pct_cols else None)
                if fmt:
                    for cell in ws[letter][1:]:
                        cell.number_format = fmt
    return out


def read_table(path, sheet=None):
    """Read .xlsx/.xls/.csv into a DataFrame with stripped column names."""
    p = Path(path)
    if p.suffix.lower() in (".csv", ".txt"):
        df = pd.read_csv(p, encoding="utf-8-sig")
    else:
        df = pd.read_excel(p, sheet_name=sheet or 0)
    df.columns = [str(c).strip() for c in df.columns]
    return df


def to_date(series):
    """Parse dates: ISO (2026-12-31) first, then day-first (31/12/2026)."""
    s = series.astype(str).str.strip()
    iso = pd.to_datetime(s.where(s.str.match(r"^\d{4}-\d{1,2}-\d{1,2}")), errors="coerce", format="%Y-%m-%d")
    iso = iso.fillna(pd.to_datetime(s.where(s.str.match(r"^\d{4}-\d{1,2}-\d{1,2}")).str[:10], errors="coerce", format="%Y-%m-%d"))
    rest = pd.to_datetime(s.where(iso.isna()), errors="coerce", dayfirst=True, format="mixed")
    return iso.fillna(rest)

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W15 = "http://schemas.microsoft.com/office/word/2012/wordml"
NS = {"w": W, "w15": W15}


def text_of(el):
    paras = []
    for p in el.iter(f"{{{W}}}p"):
        paras.append("".join(t.text or "" for t in p.iter(f"{{{W}}}t")))
    return "\n".join(x for x in paras if x)


def anchored_text(doc_root):
    """comment id -> document text between commentRangeStart and commentRangeEnd"""
    out, open_ids = {}, set()
    for el in doc_root.iter():
        tag = etree.QName(el).localname if isinstance(el.tag, str) else ""
        if tag == "commentRangeStart":
            open_ids.add(el.get(f"{{{W}}}id"))
            out.setdefault(el.get(f"{{{W}}}id"), "")
        elif tag == "commentRangeEnd":
            open_ids.discard(el.get(f"{{{W}}}id"))
        elif tag == "t" and open_ids:
            for i in open_ids:
                out[i] += el.text or ""
    return out


def extract(path):
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
        if "word/comments.xml" not in names:
            return []
        com = etree.fromstring(z.read("word/comments.xml"))
        doc = etree.fromstring(z.read("word/document.xml"))
        ext = etree.fromstring(z.read("word/commentsExtended.xml")) if "word/commentsExtended.xml" in names else None
    anchors = anchored_text(doc)
    para_info = {}
    if ext is not None:
        for c in ext.findall("w15:commentEx", NS):
            para_info[c.get(f"{{{W15}}}paraId")] = (c.get(f"{{{W15}}}done") == "1", c.get(f"{{{W15}}}paraIdParent"))
    rows, para_to_id = [], {}
    for c in com.findall("w:comment", NS):
        cid = c.get(f"{{{W}}}id")
        ps = c.findall(".//w:p", NS)
        pid = ps[-1].get("{http://schemas.microsoft.com/office/word/2010/wordml}paraId") if ps else None
        if pid:
            para_to_id[pid] = cid
        done, parent = para_info.get(pid, (False, None))
        rows.append({"File": Path(path).name, "Comment No.": int(cid) + 1, "_id": cid, "_parent": parent,
                     "Author": c.get(f"{{{W}}}author", ""), "Initials": c.get(f"{{{W}}}initials", ""),
                     "Date": (c.get(f"{{{W}}}date") or "").replace("T", " ").replace("Z", ""),
                     "Commented Text": anchors.get(cid, "").strip(), "Comment": text_of(c), "Done": "Yes" if done else "",
                     "Response": "", "Status": ""})
    for r in rows:
        r["Reply To"] = int(para_to_id[r["_parent"]]) + 1 if r["_parent"] in para_to_id else ""
        del r["_id"], r["_parent"]
    return rows


def main():
    ap = argparse.ArgumentParser(description="Extract Word comments to an Excel tracker")
    ap.add_argument("--file")
    ap.add_argument("--folder")
    ap.add_argument("--out", default="comments_tracker.xlsx")
    a = ap.parse_args()
    files = [Path(a.file)] if a.file else []
    if a.folder:
        files += sorted(p for p in Path(a.folder).glob("*.docx") if not p.name.startswith("~$"))
    if not files:
        ap.error("give --file or --folder")
    rows = []
    for f in files:
        try:
            rows += extract(f)
        except Exception as e:
            print(f"SKIP {f.name}: {e}")
    df = pd.DataFrame(rows)
    if df.empty:
        df = pd.DataFrame([{"Comment": "no comments found"}])
        by = df
    else:
        cols = ["File", "Comment No.", "Reply To", "Author", "Initials", "Date", "Commented Text", "Comment", "Done", "Response", "Status"]
        df = df[cols]
        by = df.groupby("Author", as_index=False).agg(Comments=("Comment", "count"), Open=("Done", lambda s: int((s != "Yes").sum())))
    save_excel({"Comments": df, "By author": by}, a.out)
    print(f"{len(rows)} comment(s) from {len(files)} file(s) -> {a.out}")


if __name__ == "__main__":
    main()
