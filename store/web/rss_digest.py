#!/usr/bin/env python3
"""Daily Markdown news digest from several RSS / Atom feeds (covers py_scr_08).

Feeds: --feed URL (repeat) or feeds.txt, one per line; a line may start with
a label:  "Tax news | https://example.org/rss.xml".
For every feed the script reads the items published in the last --hours
(default 24), optionally keeps only items matching --keywords, removes
duplicates (same link or same title) and writes:
    digest_<yyyy-mm-dd>.md   grouped by feed: title (link), time, 1-2 line summary
Paste it into e-mail / Teams / Notion, or open in any Markdown viewer.
Feeds are fetched politely (robots.txt, 1 s pause, generic user agent).

Example
    python rss_digest.py --feeds-file feeds.txt --hours 24 --keywords "tax,IFRS,HKICPA,interest rate"

Dependencies: requests, lxml
"""
import argparse
import html
import re
import time
from datetime import datetime, timedelta, timezone
from email.utils import parsedate_to_datetime
from pathlib import Path
from urllib import robotparser
from urllib.parse import urljoin, urlparse

import requests
from lxml import etree

UA = "Mozilla/5.0 (compatible; acc-automation-script/1.0; personal use)"
NS = {"atom": "http://www.w3.org/2005/Atom", "dc": "http://purl.org/dc/elements/1.1/"}


def allowed(url):
    rp = robotparser.RobotFileParser()
    rp.set_url(urljoin(f"{urlparse(url).scheme}://{urlparse(url).netloc}", "/robots.txt"))
    try:
        rp.read()
    except Exception:
        return True
    return rp.can_fetch(UA, url)


def parse_date(s):
    if not s:
        return None
    s = s.strip()
    try:
        d = parsedate_to_datetime(s)
    except (TypeError, ValueError):
        try:
            d = datetime.fromisoformat(s.replace("Z", "+00:00"))
        except ValueError:
            return None
    return d if d.tzinfo else d.replace(tzinfo=timezone.utc)


def text_of(el, path):
    found = el.find(path, NS)
    return (found.text or "").strip() if found is not None and found.text else ""


def clean(s, n=220):
    s = html.unescape(re.sub(r"<[^>]+>", " ", s or ""))
    s = re.sub(r"\s+", " ", s).strip()
    return s if len(s) <= n else s[: n - 1] + "…"


def read_feed(url):
    r = requests.get(url, headers={"User-Agent": UA}, timeout=30)
    r.raise_for_status()
    root = etree.fromstring(r.content, parser=etree.XMLParser(recover=True))
    items = []
    for it in root.iter("item"):                       # RSS 2.0
        items.append({"title": text_of(it, "title"), "link": text_of(it, "link"),
                      "date": parse_date(text_of(it, "pubDate") or text_of(it, "dc:date")),
                      "summary": clean(text_of(it, "description"))})
    for it in root.iter("{http://www.w3.org/2005/Atom}entry"):   # Atom
        link = it.find("atom:link", NS)
        items.append({"title": text_of(it, "atom:title"), "link": link.get("href") if link is not None else "",
                      "date": parse_date(text_of(it, "atom:updated") or text_of(it, "atom:published")),
                      "summary": clean(text_of(it, "atom:summary") or text_of(it, "atom:content"))})
    return items


def main():
    ap = argparse.ArgumentParser(description="RSS -> Markdown digest")
    ap.add_argument("--feed", action="append", default=[])
    ap.add_argument("--feeds-file")
    ap.add_argument("--hours", type=float, default=24)
    ap.add_argument("--keywords", default="")
    ap.add_argument("--out-dir", default=".")
    a = ap.parse_args()

    feeds = [("", f) for f in a.feed]
    if a.feeds_file:
        for line in Path(a.feeds_file).read_text(encoding="utf-8").splitlines():
            line = line.strip()
            if not line or line.startswith("#"):
                continue
            label, _, url = line.rpartition("|")
            feeds.append((label.strip(), url.strip()))
    kws = [k.strip().lower() for k in a.keywords.split(",") if k.strip()]
    since = datetime.now(timezone.utc) - timedelta(hours=a.hours)
    seen_links, seen_titles = set(), set()
    md = [f"# News digest - {datetime.now():%Y-%m-%d %H:%M}", f"_Items from the last {a.hours:g} hours" +
          (f", keywords: {', '.join(kws)}" if kws else "") + "_", ""]
    total = 0
    for i, (label, url) in enumerate(feeds):
        if i:
            time.sleep(1)
        if not allowed(url):
            md += [f"## {label or url}", "_skipped: robots.txt_", ""]
            continue
        try:
            items = read_feed(url)
        except Exception as e:
            md += [f"## {label or url}", f"_error: {e}_", ""]
            continue
        keep = []
        for it in items:
            if it["date"] and it["date"] < since:
                continue
            if kws and not any(k in (it["title"] + " " + it["summary"]).lower() for k in kws):
                continue
            tkey = it["title"].lower()
            if it["link"] in seen_links or tkey in seen_titles:
                continue
            seen_links.add(it["link"])
            seen_titles.add(tkey)
            keep.append(it)
        keep.sort(key=lambda x: x["date"] or since, reverse=True)
        md.append(f"## {label or urlparse(url).netloc} ({len(keep)})")
        for it in keep:
            when = it["date"].astimezone().strftime("%d %b %H:%M") if it["date"] else ""
            md.append(f"- [{it['title']}]({it['link']}) {('· ' + when) if when else ''}")
            if it["summary"]:
                md.append(f"  {it['summary']}")
        md.append("")
        total += len(keep)
        print(f"{label or url}: {len(items)} item(s), {len(keep)} kept")
    out = Path(a.out_dir) / f"digest_{datetime.now():%Y-%m-%d}.md"
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text("\n".join(md) + "\n", encoding="utf-8")
    print(f"{total} item(s) -> {out}")


if __name__ == "__main__":
    main()
