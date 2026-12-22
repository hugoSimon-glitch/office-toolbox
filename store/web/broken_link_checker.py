#!/usr/bin/env python3
"""Check every link on a web page (or a small site) and list the broken ones (covers py_scr_09).

    python broken_link_checker.py --url "https://<your site>/"
    python broken_link_checker.py --url "https://<your site>/" --depth 1 --same-site-only

* collects <a href>, plus <img src>, <script src>, <link href> with --assets
* each link is tested with HEAD (falls back to GET when HEAD is refused)
* status 400+ or a connection error = broken; 3xx redirects are followed
  and reported with the final URL
* --depth 1 also opens the pages on the same site linked from the start
  page and checks their links (max --max-pages pages)
* polite: robots.txt honoured for pages it opens, 0.5 s pause, 10 parallel
  checks at most, generic user agent; mailto:, tel:, javascript: skipped
Output: link_report.xlsx (or .csv) - Page, Link text, URL, Status, Final URL,
        Note; broken rows first.
Best used on your own websites - checking other
people's sites at scale may breach their terms.

Dependencies: requests, beautifulsoup4 (pandas optional for .xlsx)
"""
import argparse
import csv
import time
from concurrent.futures import ThreadPoolExecutor
from urllib import robotparser
from urllib.parse import urldefrag, urljoin, urlparse

import requests
from bs4 import BeautifulSoup

UA = "Mozilla/5.0 (compatible; acc-automation-script/1.0; link check)"
_robots = {}


def allowed(url):
    root = f"{urlparse(url).scheme}://{urlparse(url).netloc}"
    if root not in _robots:
        rp = robotparser.RobotFileParser()
        rp.set_url(urljoin(root, "/robots.txt"))
        try:
            rp.read()
        except Exception:
            rp = None
        _robots[root] = rp
    return True if _robots[root] is None else _robots[root].can_fetch(UA, url)


def links_on(page, html, assets):
    soup = BeautifulSoup(html, "html.parser")
    found = []
    tags = [("a", "href")] + ([("img", "src"), ("script", "src"), ("link", "href")] if assets else [])
    for tag, attr in tags:
        for el in soup.find_all(tag):
            v = el.get(attr)
            if not v or v.startswith(("mailto:", "tel:", "javascript:", "#", "data:")):
                continue
            url = urldefrag(urljoin(page, v))[0]
            if urlparse(url).scheme in ("http", "https"):
                found.append((el.get_text(" ", strip=True)[:80] if tag == "a" else f"<{tag}>", url))
    return found


def check(url, session):
    try:
        r = session.head(url, allow_redirects=True, timeout=20)
        if r.status_code in (403, 405, 501) or r.status_code >= 400:
            r = session.get(url, allow_redirects=True, timeout=20, stream=True)
            r.close()
        note = "redirected" if r.history else ""
        return r.status_code, r.url, note
    except requests.RequestException as e:
        return None, "", f"error: {type(e).__name__}"


def main():
    ap = argparse.ArgumentParser(description="Broken link checker")
    ap.add_argument("--url", required=True)
    ap.add_argument("--depth", type=int, default=0)
    ap.add_argument("--max-pages", type=int, default=30)
    ap.add_argument("--same-site-only", action="store_true", help="check only links on the same site")
    ap.add_argument("--assets", action="store_true")
    ap.add_argument("--out", default="link_report.xlsx")
    a = ap.parse_args()

    s = requests.Session()
    s.headers["User-Agent"] = UA
    site = urlparse(a.url).netloc
    pages, queue, seen_pages = [], [(a.url, 0)], set()
    pairs = []
    while queue and len(seen_pages) < a.max_pages:
        page, d = queue.pop(0)
        if page in seen_pages or not allowed(page):
            continue
        seen_pages.add(page)
        try:
            r = s.get(page, timeout=30)
            if "text/html" not in r.headers.get("Content-Type", ""):
                continue
        except requests.RequestException as e:
            print(f"cannot open {page}: {e}")
            continue
        found = links_on(page, r.text, a.assets)
        for text, url in found:
            if a.same_site_only and urlparse(url).netloc != site:
                continue
            pairs.append((page, text, url))
            if d < a.depth and urlparse(url).netloc == site and url not in seen_pages:
                queue.append((url, d + 1))
        print(f"page {len(seen_pages)}: {page} - {len(found)} link(s)")
        time.sleep(0.5)

    unique = sorted({u for _, _, u in pairs})
    with ThreadPoolExecutor(max_workers=10) as ex:
        results = dict(zip(unique, ex.map(lambda u: check(u, s), unique)))
    rows = []
    for page, text, url in pairs:
        st, final, note = results[url]
        broken = st is None or st >= 400
        rows.append({"Broken": "YES" if broken else "", "Page": page, "Link text": text, "URL": url,
                     "Status": st, "Final URL": final if final != url else "", "Note": note})
    rows.sort(key=lambda r: (r["Broken"] != "YES", r["Page"]))
    cols = ["Broken", "Page", "Link text", "URL", "Status", "Final URL", "Note"]
    if a.out.lower().endswith(".xlsx"):
        import pandas as pd
        pd.DataFrame(rows, columns=cols).to_excel(a.out, index=False)
    else:
        with open(a.out, "w", newline="", encoding="utf-8-sig") as f:
            w = csv.DictWriter(f, fieldnames=cols)
            w.writeheader()
            w.writerows(rows)
    nb = sum(1 for r in rows if r["Broken"])
    print(f"Pages: {len(seen_pages)}  Links: {len(rows)}  Unique URLs: {len(unique)}  Broken: {nb}")
    print(f"Saved: {a.out}")


if __name__ == "__main__":
    main()
