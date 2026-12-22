#!/usr/bin/env python3
"""網頁文字轉乾淨 Markdown 存檔 (covers py2_scr_01)

Input : one public page (--url), a list of pages (--urls-file, one URL per line),
        or a page you saved from the browser (--file page.html).
        The script checks robots.txt, waits between requests and never logs in.
Output: one .md file per page in --out-dir (default "markdown"):
          # page title, then headings, paragraphs, lists, block quotes,
          simple tables and links, in reading order.
        The main text is taken from <article> or <main> when the page has one,
        otherwise from the <body> with menus, headers, footers, scripts and
        forms removed. The source URL and date are written at the top.

Example
    python web_to_markdown.py --url "https://<public article>"
    python web_to_markdown.py --urls-file links.txt --out-dir notes --pause 2
    python web_to_markdown.py --file saved_page.html

Dependencies: requests, beautifulsoup4
"""
import argparse
import re
from datetime import date
from pathlib import Path

import requests
from bs4 import BeautifulSoup, NavigableString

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

DROP = ["script", "style", "noscript", "nav", "header", "footer", "aside", "form", "iframe", "svg", "button"]


def inline(el):
    if isinstance(el, NavigableString):
        return re.sub(r"\s+", " ", str(el))
    if el.name in ("strong", "b"):
        t = "".join(inline(c) for c in el.children).strip()
        return f"**{t}**" if t else ""
    if el.name in ("em", "i"):
        t = "".join(inline(c) for c in el.children).strip()
        return f"*{t}*" if t else ""
    if el.name == "a":
        t = "".join(inline(c) for c in el.children).strip()
        href = el.get("href", "")
        return f"[{t}]({href})" if t and href and not href.startswith("javascript") else t
    if el.name == "br":
        return "  \n"
    if el.name == "code":
        return f"`{el.get_text()}`"
    return "".join(inline(c) for c in el.children)


def table_md(tb):
    rows = [[c.get_text(" ", strip=True).replace("|", "/") for c in tr.find_all(["th", "td"])] for tr in tb.find_all("tr")]
    rows = [r for r in rows if r]
    if not rows:
        return ""
    w = max(len(r) for r in rows)
    rows = [r + [""] * (w - len(r)) for r in rows]
    out = ["| " + " | ".join(rows[0]) + " |", "|" + " --- |" * w]
    out += ["| " + " | ".join(r) + " |" for r in rows[1:]]
    return "\n".join(out)


def block(el, out):
    for c in el.children:
        if isinstance(c, NavigableString):
            t = str(c).strip()
            if t:
                out.append(t)
            continue
        n = c.name
        if n in ("h1", "h2", "h3", "h4", "h5", "h6"):
            out.append("#" * int(n[1]) + " " + c.get_text(" ", strip=True))
        elif n == "p":
            t = inline(c).strip()
            if t:
                out.append(t)
        elif n in ("ul", "ol"):
            items = []
            for i, li in enumerate(c.find_all("li", recursive=False), 1):
                mark = f"{i}." if n == "ol" else "-"
                items.append(f"{mark} {inline(li).strip()}")
            if items:
                out.append("\n".join(items))
        elif n == "blockquote":
            out.append("\n".join("> " + l for l in c.get_text("\n", strip=True).splitlines()))
        elif n == "pre":
            out.append("```\n" + c.get_text() + "\n```")
        elif n == "table":
            t = table_md(c)
            if t:
                out.append(t)
        elif n == "img":
            alt = c.get("alt", "").strip()
            if alt:
                out.append(f"![{alt}]({c.get('src', '')})")
        else:
            block(c, out)


def to_markdown(html, source):
    soup = BeautifulSoup(html, "html.parser")
    title = soup.title.get_text(strip=True) if soup.title else "Untitled"
    for t in soup(DROP):
        t.decompose()
    main = soup.find("article") or soup.find("main") or soup.body or soup
    parts = []
    block(main, parts)
    body = "\n\n".join(p for p in parts if p.strip())
    body = re.sub(r"\n{3,}", "\n\n", body)
    return title, f"# {title}\n\n> Source: {source}  \n> Saved: {date.today()}\n\n{body}\n"


def safe_name(t):
    return (re.sub(r'[\\/:*?"<>|\s]+', "_", t).strip("_") or "page")[:80]


def main():
    ap = argparse.ArgumentParser(description="Web page to Markdown")
    ap.add_argument("--url")
    ap.add_argument("--urls-file")
    ap.add_argument("--file")
    ap.add_argument("--out-dir", default="markdown")
    ap.add_argument("--pause", type=float, default=1.5)
    a = ap.parse_args()
    out = Path(a.out_dir)
    out.mkdir(parents=True, exist_ok=True)
    jobs = []
    if a.file:
        jobs.append((Path(a.file).read_text(encoding="utf-8", errors="replace"), a.file))
    urls = [a.url] if a.url else []
    if a.urls_file:
        urls += [l.strip() for l in Path(a.urls_file).read_text(encoding="utf-8").splitlines() if l.strip() and not l.startswith("#")]
    if not jobs and not urls:
        ap.error("give --url, --urls-file or --file")
    for u in urls:
        try:
            r = polite_get(u, pause=a.pause)
            r.encoding = r.apparent_encoding or r.encoding
            jobs.append((r.text, u))
        except Exception as e:  # keep going with the other pages
            print(f"SKIP {u}: {e}")
    for html, src in jobs:
        title, md = to_markdown(html, src)
        p = out / f"{safe_name(title)}.md"
        p.write_text(md, encoding="utf-8")
        print(f"saved {p} ({len(md):,} chars)")


if __name__ == "__main__":
    main()
