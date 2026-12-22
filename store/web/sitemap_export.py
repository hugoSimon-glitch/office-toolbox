#!/usr/bin/env python3
"""Sitemap.xml 網站全頁清單匯出 (covers py2_scr_08)

Input : --url  a site home page (sitemaps are found from robots.txt "Sitemap:"
               lines, else /sitemap.xml) or a sitemap URL directly
        --file a sitemap .xml (or .xml.gz) saved on your computer
        Sitemap index files are followed (up to --max-sitemaps). Public only.
Output: Excel (--out) with
          "URLs"     URL, Last Modified, Change Freq, Priority, Sitemap
          "Summary"  URL count per sitemap and per top-level folder,
                     pages modified in the last 30 / 90 days

Example
    python sitemap_export.py --url "https://<your or public site>/"
    python sitemap_export.py --url "https://<site>/sitemap_index.xml" --out site_pages.xlsx
    python sitemap_export.py --file sitemap.xml

Dependencies: requests, lxml, pandas (openpyxl to write Excel)
"""
import argparse
import gzip
from pathlib import Path
from urllib.parse import urljoin, urlsplit

import pandas as pd
import requests
from lxml import etree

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


def parse(raw):
    if raw[:2] == b"\x1f\x8b":
        raw = gzip.decompress(raw)
    root = etree.fromstring(raw, parser=etree.XMLParser(recover=True, resolve_entities=False, no_network=True))
    tag = etree.QName(root).localname
    ns = {"s": root.nsmap.get(None, "http://www.sitemaps.org/schemas/sitemap/0.9")}

    def t(el, name):
        v = el.find(f"s:{name}", ns)
        return v.text.strip() if v is not None and v.text else ""

    if tag == "sitemapindex":
        return "index", [t(s, "loc") for s in root.findall("s:sitemap", ns)]
    return "urlset", [{"URL": t(u, "loc"), "Last Modified": t(u, "lastmod"), "Change Freq": t(u, "changefreq"),
                       "Priority": t(u, "priority")} for u in root.findall("s:url", ns)]


def main():
    ap = argparse.ArgumentParser(description="Export all URLs from a sitemap")
    ap.add_argument("--url")
    ap.add_argument("--file")
    ap.add_argument("--max-sitemaps", type=int, default=50)
    ap.add_argument("--pause", type=float, default=1.0)
    ap.add_argument("--out", default="sitemap_urls.xlsx")
    a = ap.parse_args()
    queue, rows, done = [], [], 0
    if a.file:
        kind, items = parse(Path(a.file).read_bytes())
        if kind == "urlset":
            rows += [{**i, "Sitemap": a.file} for i in items]
        else:
            queue += items
    elif a.url:
        if a.url.lower().split("?")[0].endswith((".xml", ".gz")):
            queue.append(a.url)
        else:
            base = f"{urlsplit(a.url).scheme}://{urlsplit(a.url).netloc}"
            try:
                robots = requests.get(base + "/robots.txt", headers={"User-Agent": UA}, timeout=15).text
                queue += [l.split(":", 1)[1].strip() for l in robots.splitlines() if l.lower().startswith("sitemap:")]
            except requests.RequestException:
                pass
            if not queue:
                queue.append(urljoin(base, "/sitemap.xml"))
    else:
        ap.error("give --url or --file")
    seen = set()
    while queue and done < a.max_sitemaps:
        sm = queue.pop(0)
        if sm in seen:
            continue
        seen.add(sm)
        try:
            kind, items = parse(polite_get(sm, pause=a.pause).content)
        except Exception as e:
            print(f"SKIP {sm}: {e}")
            continue
        done += 1
        if kind == "index":
            queue += items
        else:
            rows += [{**i, "Sitemap": sm} for i in items]
    df = pd.DataFrame(rows, columns=["URL", "Last Modified", "Change Freq", "Priority", "Sitemap"]).drop_duplicates("URL")
    lm = pd.to_datetime(df["Last Modified"].str[:10], errors="coerce", format="%Y-%m-%d")
    now = pd.Timestamp.today().normalize()
    df["Folder"] = df["URL"].map(lambda u: "/" + (urlsplit(u).path.strip("/").split("/")[0] if urlsplit(u).path.strip("/") else ""))
    summ = pd.concat([
        df.groupby("Sitemap", as_index=False).size().rename(columns={"Sitemap": "Group", "size": "URLs"}).assign(By="Sitemap"),
        df.groupby("Folder", as_index=False).size().rename(columns={"Folder": "Group", "size": "URLs"}).assign(By="Folder"),
        pd.DataFrame([{"By": "Modified", "Group": "last 30 days", "URLs": int((lm >= now - pd.Timedelta(days=30)).sum())},
                      {"By": "Modified", "Group": "last 90 days", "URLs": int((lm >= now - pd.Timedelta(days=90)).sum())},
                      {"By": "Total", "Group": "all", "URLs": len(df)}])], ignore_index=True)[["By", "Group", "URLs"]]
    save_excel({"URLs": df, "Summary": summ}, a.out)
    print(f"{len(df)} URLs from {done or 1} sitemap(s) -> {a.out}")


if __name__ == "__main__":
    main()
