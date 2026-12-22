#!/usr/bin/env python3
"""Collect announcement titles, dates and PDF links from a public listing page (covers py_scr_03).

Point it at a public page that lists announcements / reports (a company's
investor-relations page, a regulator's publication list, a search result
page you opened in your browser) and it lists every PDF link with:
    title (link text, or the row text around it), date found in the same
    row / list item, absolute PDF URL, file name
--keyword "annual report"  keeps only matching titles
--next-text "Next"         follows the "Next" link up to --max-pages pages
Output: announcements.xlsx (or .csv). Nothing is downloaded - use
web_attachment_downloader.py with the list if you want the files.

Respect the site's terms: some exchanges' / data vendors' sites forbid
automated collection - check before use. robots.txt is honoured, 2 s pause
between pages, no login.

Example
    python announcement_pdf_links.py --url "<public IR / announcement page>" --keyword "results" --max-pages 3

Dependencies: requests, beautifulsoup4 (pandas optional, only for .xlsx output)
"""
import argparse
import csv
import re
import sys
import time
from pathlib import Path
from urllib import robotparser
from urllib.parse import unquote, urljoin, urlparse

import requests
from bs4 import BeautifulSoup

UA = "Mozilla/5.0 (compatible; acc-automation-script/1.0; personal use)"
DATE_RE = re.compile(r"\b(\d{4}[-/.]\d{1,2}[-/.]\d{1,2}|\d{1,2}[-/.]\d{1,2}[-/.]\d{4}|\d{1,2}\s+[A-Za-z]{3,9}\s+\d{4}|\d{4}年\d{1,2}月\d{1,2}日)")


def allowed(url):
    rp = robotparser.RobotFileParser()
    rp.set_url(urljoin(f"{urlparse(url).scheme}://{urlparse(url).netloc}", "/robots.txt"))
    try:
        rp.read()
    except Exception:
        return True
    return rp.can_fetch(UA, url)


def main():
    ap = argparse.ArgumentParser(description="List PDF announcement links")
    ap.add_argument("--url", required=True)
    ap.add_argument("--keyword", default="")
    ap.add_argument("--next-text", default="", help="text of the next-page link, e.g. Next or 下一頁")
    ap.add_argument("--max-pages", type=int, default=1)
    ap.add_argument("--out", default="announcements.xlsx")
    a = ap.parse_args()

    url, page, rows, seen = a.url, 0, [], set()
    while url and page < a.max_pages:
        if not allowed(url):
            sys.exit(f"robots.txt does not allow {url}")
        r = requests.get(url, headers={"User-Agent": UA}, timeout=30)
        r.raise_for_status()
        r.encoding = r.apparent_encoding or r.encoding
        soup = BeautifulSoup(r.text, "html.parser")
        page += 1
        for link in soup.find_all("a", href=True):
            href = urljoin(url, link["href"])
            if not urlparse(href).path.lower().endswith(".pdf"):
                continue
            if href in seen:
                continue
            seen.add(href)
            row = link.find_parent(["tr", "li", "article", "div"])
            row_text = row.get_text(" ", strip=True) if row else ""
            title = link.get_text(" ", strip=True) or row_text[:200]
            if len(title) < 4:
                title = row_text[:200] or title
            if a.keyword and a.keyword.lower() not in (title + " " + row_text).lower():
                continue
            m = DATE_RE.search(row_text) or DATE_RE.search(title)
            rows.append({"Date": m.group(1) if m else "", "Title": title, "PDF URL": href,
                         "File name": unquote(Path(urlparse(href).path).name), "Found on page": url})
        nxt = None
        if a.next_text:
            for link in soup.find_all("a", href=True):
                if link.get_text(strip=True).lower() == a.next_text.lower():
                    nxt = urljoin(url, link["href"])
                    break
        print(f"page {page}: {url}  -> {len(rows)} PDF link(s) so far")
        url = nxt
        if url:
            time.sleep(2)

    if a.out.lower().endswith(".xlsx"):
        import pandas as pd
        pd.DataFrame(rows, columns=["Date", "Title", "PDF URL", "File name", "Found on page"]).to_excel(a.out, index=False)
    else:
        with open(a.out, "w", newline="", encoding="utf-8-sig") as f:
            w = csv.DictWriter(f, fieldnames=["Date", "Title", "PDF URL", "File name", "Found on page"])
            w.writeheader()
            w.writerows(rows)
    print(f"{len(rows)} PDF link(s) -> {a.out}")


if __name__ == "__main__":
    main()
