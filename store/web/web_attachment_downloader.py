#!/usr/bin/env python3
"""Download all PDF / Excel / Word attachments linked from a public page (covers py_scr_07).

    python web_attachment_downloader.py --url "https://<public page>" --out-dir downloads
    python web_attachment_downloader.py --url "<page>" --types pdf --keyword "2026"
    python web_attachment_downloader.py --list announcements.xlsx --url-col "PDF URL"   (from announcement_pdf_links.py)

* file types: --types "pdf,xlsx,xls,csv,docx,doc,zip" (default pdf,xlsx,xls,csv,docx)
* --keyword keeps links whose text or file name contains it
* files that already exist (same name and size) are skipped, so re-runs only
  fetch new files; names are made safe for Windows
* --max-mb skips anything bigger (default 50 MB); --pause seconds between files
* a log downloads_log.csv records URL, file, size, status
Public pages only: robots.txt honoured, no login, generic user agent.

Dependencies: requests, beautifulsoup4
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
    rp = _robots[root]
    return True if rp is None else rp.can_fetch(UA, url)


def safe_name(url, text=""):
    name = unquote(Path(urlparse(url).path).name) or re.sub(r"\W+", "_", text)[:60] or "file"
    return re.sub(r'[\\/:*?"<>|\r\n\t]+', "_", name)[:150]


def collect_links(page, types, keyword):
    if not allowed(page):
        sys.exit(f"robots.txt does not allow {page}")
    r = requests.get(page, headers={"User-Agent": UA}, timeout=30)
    r.raise_for_status()
    soup = BeautifulSoup(r.text, "html.parser")
    out = []
    for a in soup.find_all("a", href=True):
        href = urljoin(page, a["href"])
        ext = Path(urlparse(href).path).suffix.lower().lstrip(".")
        if ext in types and (not keyword or keyword.lower() in (a.get_text(" ", strip=True) + href).lower()):
            if href not in [o[0] for o in out]:
                out.append((href, a.get_text(" ", strip=True)))
    return out


def main():
    ap = argparse.ArgumentParser(description="Bulk download attachments from a page")
    ap.add_argument("--url")
    ap.add_argument("--list", help="Excel/CSV with a column of file URLs")
    ap.add_argument("--url-col", default="PDF URL")
    ap.add_argument("--types", default="pdf,xlsx,xls,csv,docx")
    ap.add_argument("--keyword", default="")
    ap.add_argument("--out-dir", default="downloads")
    ap.add_argument("--max-mb", type=float, default=50)
    ap.add_argument("--pause", type=float, default=2.0)
    a = ap.parse_args()

    types = {t.strip().lower().lstrip(".") for t in a.types.split(",")}
    if a.list:
        import pandas as pd
        df = pd.read_csv(a.list) if a.list.lower().endswith(".csv") else pd.read_excel(a.list)
        links = [(u, "") for u in df[a.url_col].dropna().astype(str)]
    elif a.url:
        links = collect_links(a.url, types, a.keyword)
    else:
        sys.exit("Give --url or --list")
    out = Path(a.out_dir)
    out.mkdir(parents=True, exist_ok=True)
    log = []
    for i, (href, text) in enumerate(links):
        dest = out / safe_name(href, text)
        status = ""
        try:
            if not allowed(href):
                raise RuntimeError("robots.txt disallows")
            with requests.get(href, headers={"User-Agent": UA}, timeout=60, stream=True) as r:
                r.raise_for_status()
                size = int(r.headers.get("Content-Length") or 0)
                if size and size > a.max_mb * 1e6:
                    status = f"skipped: {size / 1e6:.1f} MB > {a.max_mb} MB"
                elif dest.exists() and size and dest.stat().st_size == size:
                    status = "already have"
                else:
                    if dest.exists():
                        dest = dest.with_name(f"{dest.stem}_{int(time.time())}{dest.suffix}")
                    got = 0
                    with open(dest, "wb") as f:
                        for chunk in r.iter_content(65536):
                            got += len(chunk)
                            if got > a.max_mb * 1e6:
                                raise RuntimeError("file larger than --max-mb")
                            f.write(chunk)
                    status = f"downloaded {got / 1e6:.2f} MB"
        except Exception as e:
            status = f"error: {e}"
            if dest.exists() and dest.stat().st_size == 0:
                dest.unlink()
        log.append({"url": href, "file": dest.name, "status": status})
        print(f"[{i + 1}/{len(links)}] {dest.name}: {status}")
        if i < len(links) - 1:
            time.sleep(a.pause)
    with open(out / "downloads_log.csv", "a", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=["url", "file", "status"])
        if f.tell() == 0:
            w.writeheader()
        w.writerows(log)
    print(f"{sum(1 for l in log if l['status'].startswith('downloaded'))} new file(s) in {out}")


if __name__ == "__main__":
    main()
