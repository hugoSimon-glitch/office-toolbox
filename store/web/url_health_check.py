#!/usr/bin/env python3
"""多網頁 Batch 狀態碼與載入時間檢測 (covers py2_scr_10)

Input : --urls-file a .txt (one URL per line) or Excel/CSV with a "URL" column
        (optional "Name" column), or --url repeated. Use it for your own business
        pages and services (company site, online banking login page, e-filing,
        supplier portals). robots.txt is respected unless you add --own-sites
        for sites you run yourself. Nothing is submitted and nobody is logged in.
        --slow seconds above which a page is marked SLOW (default 3).
Output: Excel (--out) with
          "Results" Name, URL, Status Code, OK / SLOW / ERROR, seconds, final URL
                    after redirects, page title, SSL certificate error if any
          "Summary" count by result
        Exit code 1 when any page is not OK, so a scheduled task can alert you.

Example
    python url_health_check.py --urls-file business_links.xlsx
    python url_health_check.py --url "https://<your site>/" --url "https://<your site>/contact" --slow 2 --own-sites

Dependencies: requests, pandas (openpyxl to write Excel)
"""
import argparse
import re
import sys
import time
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

import pandas as pd
import requests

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


def check(name, url, own, slow):
    row = {"Name": name, "URL": url}
    try:
        if not own and not allowed(url):
            row.update({"Result": "SKIPPED", "Note": "robots.txt does not allow"})
            return row
        t0 = time.perf_counter()
        r = requests.get(url, headers={"User-Agent": UA}, timeout=30, allow_redirects=True)
        sec = round(time.perf_counter() - t0, 2)
        m = re.search(r"<title[^>]*>(.*?)</title>", r.text[:20000], re.I | re.S)
        row.update({"Status Code": r.status_code, "Seconds": sec, "Final URL": r.url,
                    "Redirects": len(r.history), "Title": re.sub(r"\s+", " ", m.group(1)).strip()[:120] if m else ""})
        row["Result"] = "ERROR" if r.status_code >= 400 else ("SLOW" if sec > slow else "OK")
    except requests.exceptions.SSLError as e:
        row.update({"Result": "ERROR", "Note": f"SSL: {e.__class__.__name__}"})
    except requests.RequestException as e:
        row.update({"Result": "ERROR", "Note": e.__class__.__name__})
    return row


def main():
    ap = argparse.ArgumentParser(description="Batch URL status and load time check")
    ap.add_argument("--urls-file")
    ap.add_argument("--url", action="append", default=[])
    ap.add_argument("--slow", type=float, default=3.0)
    ap.add_argument("--own-sites", action="store_true", help="skip robots.txt for sites you run")
    ap.add_argument("--workers", type=int, default=4)
    ap.add_argument("--out", default="url_health.xlsx")
    a = ap.parse_args()
    items = [(u, u) for u in a.url]
    if a.urls_file:
        p = Path(a.urls_file)
        if p.suffix.lower() == ".txt":
            items += [(l.strip(), l.strip()) for l in p.read_text(encoding="utf-8").splitlines() if l.strip() and not l.startswith("#")]
        else:
            df = read_table(p)
            items += [(str(n), str(u)) for n, u in zip(df["Name"] if "Name" in df else df["URL"], df["URL"])]
    if not items:
        ap.error("give --url or --urls-file")
    with ThreadPoolExecutor(max_workers=max(1, min(a.workers, 8))) as ex:
        rows = list(ex.map(lambda it: check(it[0], it[1], a.own_sites, a.slow), items))
    res = pd.DataFrame(rows)
    order = ["Name", "URL", "Result", "Status Code", "Seconds", "Final URL", "Redirects", "Title", "Note"]
    res = res[[c for c in order if c in res.columns]]
    summ = res.groupby("Result", as_index=False).size().rename(columns={"size": "Count"})
    save_excel({"Results": res, "Summary": summ}, a.out)
    bad = (res["Result"] != "OK").sum()
    print(f"{len(res)} checked, {bad} not OK -> {a.out}")
    sys.exit(1 if bad else 0)


if __name__ == "__main__":
    main()
