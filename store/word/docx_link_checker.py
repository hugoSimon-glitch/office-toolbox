#!/usr/bin/env python3
"""Word 內所有超連結抽出並驗證有效性 (covers py2_doc_03)

Input : --file report.docx or --folder of .docx files. --no-check only lists
        the links. Links are checked with a normal GET request (no login, no
        cookies); mailto: and internal bookmarks are listed but not checked.
Output: Excel (--out, default "docx_links.xlsx") with
          "Links"   file, display text, URL, status code, OK / BROKEN / ERROR /
                    NOT CHECKED, final URL after redirects, seconds
          "Summary" count by result per file
        Links inside headers, footers and footnotes are included.

Example
    python docx_link_checker.py --file annual_report.docx
    python docx_link_checker.py --folder reports --out link_check.xlsx

Dependencies: requests, lxml (installed with python-docx), pandas and openpyxl to write Excel
"""
import argparse
import time
import zipfile
from pathlib import Path

import pandas as pd
import requests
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
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
UA = "Mozilla/5.0 (compatible; acc-automation-script/1.0; personal use)"


def links_in(path):
    out = []
    with zipfile.ZipFile(path) as z:
        parts = [n for n in z.namelist() if n.startswith("word/") and n.endswith(".xml") and "/_rels/" not in n]
        for part in parts:
            rel_name = part.replace("word/", "word/_rels/") + ".rels"
            rels = {}
            if rel_name in z.namelist():
                for r in etree.fromstring(z.read(rel_name)):
                    rels[r.get("Id")] = r.get("Target")
            root = etree.fromstring(z.read(part))
            for h in root.iter(f"{{{W}}}hyperlink"):
                text = "".join(t.text or "" for t in h.iter(f"{{{W}}}t"))
                rid = h.get(f"{{{R}}}id")
                if rid and rid in rels:
                    out.append({"Part": part.split("/")[-1], "Text": text, "URL": rels[rid]})
                elif h.get(f"{{{W}}}anchor"):
                    out.append({"Part": part.split("/")[-1], "Text": text, "URL": "#" + h.get(f"{{{W}}}anchor")})
            for instr in root.iter(f"{{{W}}}instrText"):
                s = (instr.text or "").strip()
                if s.upper().startswith("HYPERLINK") and '"' in s:
                    out.append({"Part": part.split("/")[-1], "Text": "(field)", "URL": s.split('"')[1]})
    return out


def check(url, cache):
    if url in cache:
        return cache[url]
    if not url.lower().startswith(("http://", "https://")):
        cache[url] = {"Result": "NOT CHECKED"}
        return cache[url]
    t0 = time.perf_counter()
    try:
        r = requests.get(url, headers={"User-Agent": UA}, timeout=20, allow_redirects=True, stream=True)
        r.close()
        res = {"Status": r.status_code, "Result": "OK" if r.status_code < 400 else "BROKEN", "Final URL": r.url,
               "Seconds": round(time.perf_counter() - t0, 2)}
    except requests.RequestException as e:
        res = {"Result": "ERROR", "Note": e.__class__.__name__}
    cache[url] = res
    return res


def main():
    ap = argparse.ArgumentParser(description="List and check hyperlinks in Word files")
    ap.add_argument("--file")
    ap.add_argument("--folder")
    ap.add_argument("--no-check", action="store_true")
    ap.add_argument("--out", default="docx_links.xlsx")
    a = ap.parse_args()
    files = [Path(a.file)] if a.file else []
    if a.folder:
        files += sorted(p for p in Path(a.folder).glob("*.docx") if not p.name.startswith("~$"))
    if not files:
        ap.error("give --file or --folder")
    rows, cache = [], {}
    for f in files:
        for l in links_in(f):
            row = {"File": f.name, **l}
            row.update({"Result": "NOT CHECKED"} if a.no_check else check(l["URL"], cache))
            rows.append(row)
    df = pd.DataFrame(rows)
    if df.empty:
        print("no hyperlinks found")
        df = pd.DataFrame([{"Result": "no hyperlinks found"}])
        summ = df
    else:
        summ = df.groupby(["File", "Result"], as_index=False).size().rename(columns={"size": "Links"})
    save_excel({"Links": df, "Summary": summ}, a.out)
    bad = int((df.get("Result", pd.Series(dtype=str)).isin(["BROKEN", "ERROR"])).sum())
    print(f"{len(rows)} link(s) in {len(files)} file(s), {bad} broken/error -> {a.out}")


if __name__ == "__main__":
    main()
