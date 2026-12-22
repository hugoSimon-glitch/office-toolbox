#!/usr/bin/env python3
"""Watch HK Government / IRD announcement pages or RSS feeds for new tax items (covers py_scr_02).

Give one or more public sources with --source (repeat it) or a sources.txt
file (one URL per line). Each source may be:
  * an RSS / Atom feed URL (most GovHK news pages offer one - look for the
    RSS icon on the site and copy its link), or
  * a normal HTML "What's New" / press-release list page - every link on
    the page is treated as an item (filter with --keywords)
Items are filtered by --keywords (any match in the title; default covers
profits tax, salaries tax, IRD, MPF, stamp duty, BIR, tax return ...),
compared with seen_items.json from the previous run, and only NEW items
are written to:
    notices_<date>.md   (Markdown digest: title, date, link, source)
    notices_log.csv     (all new items appended)
Run it weekly (Task Scheduler) - first run lists everything currently on
the pages and marks it as seen.

Polite by design: robots.txt checked, generic user agent, 2 s pause
between sources, no login, nothing downloaded except the page itself.

Example
    python gov_notice_monitor.py --source "<IRD what's new page URL>" --source "<GovHK press release RSS URL>"
    python gov_notice_monitor.py --sources-file sources.txt --keywords "profits tax,BIR51,provisional tax"

Dependencies: requests, beautifulsoup4
"""
import argparse
import csv
import json
import re
import sys
import time
from datetime import datetime
from pathlib import Path
from urllib import robotparser
from urllib.parse import urljoin, urlparse

import requests
from bs4 import BeautifulSoup

UA = "Mozilla/5.0 (compatible; acc-automation-script/1.0; personal use)"
DEFAULT_KEYWORDS = ("tax,IRD,Inland Revenue,profits tax,salaries tax,property tax,stamp duty,MPF,BIR,"
                    "tax return,provisional tax,税,稅,稅務局,強積金,印花稅,報稅")


def allowed(url):
    rp = robotparser.RobotFileParser()
    rp.set_url(urljoin(f"{urlparse(url).scheme}://{urlparse(url).netloc}", "/robots.txt"))
    try:
        rp.read()
    except Exception:
        return True
    return rp.can_fetch(UA, url)


def fetch(url):
    r = requests.get(url, headers={"User-Agent": UA}, timeout=30)
    r.raise_for_status()
    r.encoding = r.apparent_encoding or r.encoding
    return r.text, r.headers.get("Content-Type", "")


def parse_feed(text):
    try:
        soup = BeautifulSoup(text, "xml")          # needs lxml; falls back below
    except Exception:
        soup = None
    items = []
    if soup is not None and (soup.find("item") or soup.find("entry")):
        for it in soup.find_all(["item", "entry"]):
            title = it.find("title").get_text(strip=True) if it.find("title") else ""
            link_tag = it.find("link")
            link = (link_tag.get("href") or link_tag.get_text(strip=True)) if link_tag else ""
            date = ""
            for tag in ("pubDate", "updated", "published", "dc:date"):
                if it.find(tag):
                    date = it.find(tag).get_text(strip=True)
                    break
            items.append({"title": title, "link": link, "date": date})
        return items
    for m in re.finditer(r"<item>(.*?)</item>", text, re.S | re.I):     # crude fallback without lxml
        block = m.group(1)
        g = lambda t: (re.search(rf"<{t}[^>]*>(.*?)</{t}>", block, re.S | re.I) or [None, ""])[1]
        items.append({"title": re.sub(r"<!\[CDATA\[|\]\]>", "", g("title")).strip(), "link": g("link").strip(), "date": g("pubDate").strip()})
    return items


def parse_html(text, base):
    soup = BeautifulSoup(text, "html.parser")
    items = []
    for a in soup.find_all("a", href=True):
        title = a.get_text(" ", strip=True)
        if len(title) < 8:
            continue
        row_text = a.find_parent(["tr", "li", "p", "div"]).get_text(" ", strip=True) if a.find_parent(["tr", "li", "p", "div"]) else ""
        m = re.search(r"\b(\d{1,2}[./-]\d{1,2}[./-]\d{2,4}|\d{4}-\d{2}-\d{2}|\d{1,2}\s+[A-Za-z]{3,9}\s+\d{4})\b", row_text)
        items.append({"title": title, "link": urljoin(base, a["href"]), "date": m.group(1) if m else ""})
    return items


def main():
    ap = argparse.ArgumentParser(description="Monitor government tax notices")
    ap.add_argument("--source", action="append", default=[])
    ap.add_argument("--sources-file")
    ap.add_argument("--keywords", default=DEFAULT_KEYWORDS)
    ap.add_argument("--state", default="seen_items.json")
    ap.add_argument("--out-dir", default=".")
    a = ap.parse_args()

    sources = list(a.source)
    if a.sources_file:
        sources += [l.strip() for l in Path(a.sources_file).read_text(encoding="utf-8").splitlines() if l.strip() and not l.startswith("#")]
    if not sources:
        sys.exit("Give at least one --source URL (or --sources-file).")
    kws = [k.strip().lower() for k in a.keywords.split(",") if k.strip()]
    state_path = Path(a.state)
    seen = set(json.loads(state_path.read_text(encoding="utf-8"))) if state_path.exists() else set()

    new = []
    for i, url in enumerate(sources):
        if i:
            time.sleep(2)
        if not allowed(url):
            print(f"SKIPPED (robots.txt): {url}")
            continue
        try:
            text, ctype = fetch(url)
        except Exception as e:
            print(f"ERROR {url}: {e}")
            continue
        is_feed = "xml" in ctype or text.lstrip().startswith("<?xml") or "<rss" in text[:500].lower()
        items = parse_feed(text) if is_feed else parse_html(text, url)
        hits = [it for it in items if any(k in it["title"].lower() for k in kws)]
        fresh = [it for it in hits if it["link"] not in seen]
        for it in fresh:
            it["source"] = url
            seen.add(it["link"])
        new += fresh
        print(f"{url}\n  items {len(items)}, matching {len(hits)}, new {len(fresh)}")

    out_dir = Path(a.out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    today = datetime.now().strftime("%Y-%m-%d")
    if new:
        md = [f"# New tax / government notices - {today}", ""]
        md += [f"- **{it['title']}**{' (' + it['date'] + ')' if it['date'] else ''}  \n  {it['link']}" for it in new]
        (out_dir / f"notices_{today}.md").write_text("\n".join(md) + "\n", encoding="utf-8")
        log = out_dir / "notices_log.csv"
        first = not log.exists()
        with open(log, "a", newline="", encoding="utf-8-sig") as f:
            w = csv.DictWriter(f, fieldnames=["found_on", "date", "title", "link", "source"])
            if first:
                w.writeheader()
            for it in new:
                w.writerow({"found_on": today, **it})
    state_path.write_text(json.dumps(sorted(seen), ensure_ascii=False, indent=0), encoding="utf-8")
    print(f"{len(new)} new item(s)." + (f" Digest: {out_dir / f'notices_{today}.md'}" if new else ""))


if __name__ == "__main__":
    main()
