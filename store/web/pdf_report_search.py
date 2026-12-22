#!/usr/bin/env python3
"""PDF 公開報告目錄與關鍵字快速檢索 (covers py2_scr_07)

Input : PDFs on your computer (--pdf, repeat or use a wildcard folder with --folder)
        and/or public PDF links (--url, repeat; robots.txt checked, no login;
        downloaded copies are kept in --download-dir).
        --keywords comma list, e.g. "稅務,撥備,provision,impairment"
        (plain text, case-insensitive; add --regex to use regular expressions)
Output: Excel (--out) with
          "Hits"      keyword, file, page number, text around the hit
          "Summary"   number of hits per keyword per file, pages listed
          "Contents"  the PDF bookmarks / outline (table of contents) with page numbers
        Scanned PDFs (pictures with no text layer) show as "no text" in Summary.

Example
    python pdf_report_search.py --pdf annual_report.pdf --keywords "稅務,撥備,going concern"
    python pdf_report_search.py --url "https://<public report>.pdf" --keywords "impairment,ECL"
    python pdf_report_search.py --folder reports --keywords "provision" --out hits.xlsx

Dependencies: requests, pypdf (pandas and openpyxl to write Excel)
"""
import argparse
import re
from pathlib import Path
from urllib.parse import urlsplit

import pandas as pd
import requests
from pypdf import PdfReader

UA = "Mozilla/5.0 (compatible; acc-automation-script/1.0; personal use)"
_robots = {}


def allowed(url):
    """True when the site's robots.txt lets this script read the URL."""
    from urllib.parse import urlsplit
    from urllib.robotparser import RobotFileParser
    parts = urlsplit(url)
    base = f"{parts.scheme}://{parts.netloc}"
    if base not in _robots:
        rp = RobotFileParser()
        try:
            r = requests.get(base + "/robots.txt", headers={"User-Agent": UA}, timeout=15)
            rp.parse(r.text.splitlines() if r.status_code == 200 else [])
        except requests.RequestException:
            rp.parse([])
        _robots[base] = rp
    return _robots[base].can_fetch(UA, url)


def polite_get(url, pause=1.0, **kw):
    """GET a public page after checking robots.txt; waits `pause` seconds first.
    Never logs in and sends no cookies or credentials."""
    import time
    if not allowed(url):
        raise PermissionError(f"robots.txt does not allow {url}")
    time.sleep(pause)
    r = requests.get(url, headers={"User-Agent": UA}, timeout=kw.pop("timeout", 30), **kw)
    r.raise_for_status()
    return r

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


def outline(reader):
    rows = []

    def walk(items, level):
        for it in items:
            if isinstance(it, list):
                walk(it, level + 1)
            else:
                try:
                    page = reader.get_destination_page_number(it) + 1
                except Exception:
                    page = None
                rows.append({"Level": level, "Title": getattr(it, "title", str(it)), "Page": page})

    try:
        walk(reader.outline, 1)
    except Exception:
        pass
    return rows


def main():
    ap = argparse.ArgumentParser(description="Search keywords in PDF reports")
    ap.add_argument("--pdf", action="append", default=[])
    ap.add_argument("--folder")
    ap.add_argument("--url", action="append", default=[])
    ap.add_argument("--keywords", required=True)
    ap.add_argument("--regex", action="store_true")
    ap.add_argument("--context", type=int, default=60, help="characters each side of a hit")
    ap.add_argument("--download-dir", default="pdf_downloads")
    ap.add_argument("--pause", type=float, default=1.5)
    ap.add_argument("--out", default="pdf_keyword_hits.xlsx")
    a = ap.parse_args()
    files = [Path(p) for p in a.pdf]
    if a.folder:
        files += sorted(Path(a.folder).glob("*.pdf"))
    for u in a.url:
        try:
            d = Path(a.download_dir)
            d.mkdir(parents=True, exist_ok=True)
            p = d / (Path(urlsplit(u).path).name or "download.pdf")
            p.write_bytes(polite_get(u, pause=a.pause).content)
            files.append(p)
        except Exception as e:
            print(f"SKIP {u}: {e}")
    if not files:
        ap.error("no PDF given")
    kws = [k.strip() for k in a.keywords.split(",") if k.strip()]
    pats = [(k, re.compile(k if a.regex else re.escape(k), re.I)) for k in kws]
    hits, summ, toc = [], [], []
    for f in files:
        try:
            reader = PdfReader(str(f))
        except Exception as e:
            summ.append({"File": f.name, "Keyword": "-", "Hits": 0, "Pages": f"cannot open: {e}"})
            continue
        texts = []
        for page in reader.pages:
            try:
                texts.append(page.extract_text() or "")
            except Exception:
                texts.append("")
        if not any(t.strip() for t in texts):
            summ.append({"File": f.name, "Keyword": "-", "Hits": 0, "Pages": "no text (scanned?)"})
        for k, pat in pats:
            pages = []
            for i, t in enumerate(texts, 1):
                flat = re.sub(r"\s+", " ", t)
                for m in pat.finditer(flat):
                    s, e = max(m.start() - a.context, 0), m.end() + a.context
                    hits.append({"Keyword": k, "File": f.name, "Page": i, "Context": flat[s:e]})
                    pages.append(i)
            summ.append({"File": f.name, "Keyword": k, "Hits": len(pages),
                         "Pages": ", ".join(str(p) for p in sorted(set(pages)))})
        toc += [{"File": f.name, **r} for r in outline(reader)]
    save_excel({"Hits": pd.DataFrame(hits) if hits else pd.DataFrame([{"Keyword": "no hits"}]),
                "Summary": pd.DataFrame(summ), "Contents": pd.DataFrame(toc) if toc else pd.DataFrame([{"Title": "no bookmarks"}])},
               a.out)
    print(f"{len(files)} PDF(s), {len(hits)} hit(s) -> {a.out}")


if __name__ == "__main__":
    main()
