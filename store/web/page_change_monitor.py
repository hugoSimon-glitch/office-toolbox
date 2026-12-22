#!/usr/bin/env python3
"""競爭對手服務/定價頁面變更通知 (covers py2_scr_05)

Input : --url (repeat for several pages) or --urls-file, public pages only
        (robots.txt is checked, no login). --keep-numbers lists price changes.
        Each run saves the visible text of each page as a snapshot.
Output: in --dir (default "page_snapshots"):
          <page>.txt          latest snapshot
          <page>_<date>.html  side-by-side diff (only when the text changed)
          changes_log.csv     one line per page per run: changed yes/no, lines
                              added / removed, prices that appeared or disappeared
        Exit code 1 when any page changed, so a scheduled task can alert you.

Example
    python page_change_monitor.py --url "https://<competitor>/pricing"
    python page_change_monitor.py --urls-file watch.txt --dir snapshots

Dependencies: requests (difflib and html.parser are in the standard library)
"""
import argparse
import csv
import difflib
import hashlib
import re
import sys
from datetime import datetime
from html.parser import HTMLParser
from pathlib import Path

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

PRICE = re.compile(r"(?:HK\$|US\$|\$|HKD|USD)\s?\d[\d,]*(?:\.\d+)?")


class TextOnly(HTMLParser):
    SKIP = {"script", "style", "noscript", "svg", "head"}

    def __init__(self):
        super().__init__()
        self.depth, self.out = 0, []

    def handle_starttag(self, tag, attrs):
        if tag in self.SKIP:
            self.depth += 1
        if tag in ("p", "div", "li", "tr", "br", "h1", "h2", "h3", "h4", "section"):
            self.out.append("\n")

    def handle_endtag(self, tag):
        if tag in self.SKIP and self.depth:
            self.depth -= 1

    def handle_data(self, data):
        if not self.depth:
            self.out.append(data)


def visible_text(html):
    p = TextOnly()
    p.feed(html)
    lines = [re.sub(r"\s+", " ", l).strip() for l in "".join(p.out).splitlines()]
    return "\n".join(l for l in lines if l)


def slug(url):
    s = re.sub(r"^https?://", "", url)
    return (re.sub(r"[^\w]+", "_", s).strip("_")[:60] + "_" + hashlib.md5(url.encode()).hexdigest()[:6])


def main():
    ap = argparse.ArgumentParser(description="Detect changes on public pages")
    ap.add_argument("--url", action="append", default=[])
    ap.add_argument("--urls-file")
    ap.add_argument("--dir", default="page_snapshots")
    ap.add_argument("--pause", type=float, default=1.5)
    a = ap.parse_args()
    urls = list(a.url)
    if a.urls_file:
        urls += [l.strip() for l in Path(a.urls_file).read_text(encoding="utf-8").splitlines() if l.strip() and not l.startswith("#")]
    if not urls:
        ap.error("give --url or --urls-file")
    d = Path(a.dir)
    d.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M")
    log_rows, any_change = [], False
    for u in urls:
        try:
            r = polite_get(u, pause=a.pause)
            r.encoding = r.apparent_encoding or r.encoding
        except Exception as e:
            log_rows.append({"Time": stamp, "URL": u, "Changed": "ERROR", "Note": str(e)})
            continue
        new = visible_text(r.text)
        snap = d / f"{slug(u)}.txt"
        old = snap.read_text(encoding="utf-8") if snap.exists() else None
        row = {"Time": stamp, "URL": u}
        if old is None:
            row.update({"Changed": "FIRST RUN", "Note": "snapshot saved"})
        elif old == new:
            row.update({"Changed": "no"})
        else:
            any_change = True
            ol, nl = old.splitlines(), new.splitlines()
            diff = list(difflib.unified_diff(ol, nl, lineterm="", n=0))
            added = sum(1 for l in diff if l.startswith("+") and not l.startswith("+++"))
            removed = sum(1 for l in diff if l.startswith("-") and not l.startswith("---"))
            p_old, p_new = set(PRICE.findall(old)), set(PRICE.findall(new))
            html = difflib.HtmlDiff(wrapcolumn=80).make_file(ol, nl, "previous", "now", context=True, numlines=2)
            rep = d / f"{slug(u)}_{stamp}.html"
            rep.write_text(html, encoding="utf-8")
            row.update({"Changed": "YES", "Added Lines": added, "Removed Lines": removed,
                        "New Prices": " ".join(sorted(p_new - p_old)), "Gone Prices": " ".join(sorted(p_old - p_new)),
                        "Report": str(rep)})
        snap.write_text(new, encoding="utf-8")
        log_rows.append(row)
        print(f"{row['Changed']:>9}  {u}")
    log = d / "changes_log.csv"
    fields = ["Time", "URL", "Changed", "Added Lines", "Removed Lines", "New Prices", "Gone Prices", "Report", "Note"]
    new_file = not log.exists()
    with open(log, "a", newline="", encoding="utf-8-sig") as fh:
        cw = csv.DictWriter(fh, fieldnames=fields)
        if new_file:
            cw.writeheader()
        cw.writerows(log_rows)
    sys.exit(1 if any_change else 0)


if __name__ == "__main__":
    main()
