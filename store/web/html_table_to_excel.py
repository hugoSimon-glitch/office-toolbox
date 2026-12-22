#!/usr/bin/env python3
"""Turn every HTML table on a public web page into an Excel sheet (covers py_scr_06).

    python html_table_to_excel.py --url "https://<public page with tables>"
    python html_table_to_excel.py --url "<page>" --match "Exchange Rate" --out rates.xlsx
    python html_table_to_excel.py --file saved_page.html        (a page you saved from the browser)

--match keeps only tables that contain that text. Numbers like "1,234.50"
and "(1,234.50)" are converted to real numbers (--keep-text to switch off).
Sheet "Index" lists each table, its size and the first header cells.
robots.txt is checked; a page that needs a login cannot be read - save it
from your browser and use --file instead.

Dependencies: pandas, lxml, requests
"""
import argparse
import re
import sys
from io import StringIO
from urllib import robotparser
from urllib.parse import urljoin, urlparse

import pandas as pd
import requests

UA = "Mozilla/5.0 (compatible; acc-automation-script/1.0; personal use)"


def allowed(url):
    rp = robotparser.RobotFileParser()
    rp.set_url(urljoin(f"{urlparse(url).scheme}://{urlparse(url).netloc}", "/robots.txt"))
    try:
        rp.read()
    except Exception:
        return True
    return rp.can_fetch(UA, url)


def to_num(s):
    if not isinstance(s, str):
        return s
    t = s.strip().replace(",", "")
    m = re.fullmatch(r"\(?(-?\d+(?:\.\d+)?)\)?%?", t)
    if not m or re.match(r"^0\d", t):
        return s
    v = float(m.group(1))
    if t.endswith("%"):
        v /= 100
    return -v if t.startswith("(") else v


def main():
    ap = argparse.ArgumentParser(description="HTML tables -> Excel")
    ap.add_argument("--url")
    ap.add_argument("--file")
    ap.add_argument("--match")
    ap.add_argument("--keep-text", action="store_true")
    ap.add_argument("--out", default="web_tables.xlsx")
    a = ap.parse_args()

    if a.url:
        if not allowed(a.url):
            sys.exit("robots.txt does not allow this page.")
        r = requests.get(a.url, headers={"User-Agent": UA}, timeout=30)
        r.raise_for_status()
        r.encoding = r.apparent_encoding or r.encoding
        html = r.text
    elif a.file:
        html = open(a.file, encoding="utf-8", errors="replace").read()
    else:
        sys.exit("Give --url or --file")
    try:
        tables = pd.read_html(StringIO(html), match=a.match or ".+")
    except ValueError:
        sys.exit("No tables found" + (f" containing '{a.match}'" if a.match else "") + ".")

    idx = []
    with pd.ExcelWriter(a.out, engine="openpyxl") as xw:
        for i, t in enumerate(tables, start=1):
            t.columns = [" ".join(str(x) for x in c if "Unnamed" not in str(x)).strip() if isinstance(c, tuple) else str(c) for c in t.columns]
            if not a.keep_text:
                t = t.apply(lambda col: col.map(to_num))
            name = f"T{i:02d}"
            t.to_excel(xw, sheet_name=name, index=False)
            idx.append({"Sheet": name, "Rows": len(t), "Cols": t.shape[1], "Headers": ", ".join(map(str, t.columns[:6]))})
        pd.DataFrame(idx).to_excel(xw, sheet_name="Index", index=False)
    print(f"{len(tables)} table(s) -> {a.out}")


if __name__ == "__main__":
    main()
