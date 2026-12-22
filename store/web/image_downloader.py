#!/usr/bin/env python3
"""網頁圖片批量下載與自動分類 (covers py2_scr_04)

Input : --url a public page (robots.txt is checked; no login), or --file a saved page
        with --base-url for relative links. Options: --min-kb (skip small icons),
        --types (jpg,png,gif,webp,svg), --max (number of images).
        Only download images you are allowed to reuse.
Output: images saved under --out-dir, sorted into sub-folders
          <format>/<size class>/   size class from pixel width:
          small (< 400 px), medium (400-1199 px), large (>= 1200 px), unknown
        plus "images_index.csv": file, source URL, format, width, height, KB.
        The largest image in a srcset is taken. Duplicate files (same bytes) are skipped.

Example
    python image_downloader.py --url "https://<public page>" --out-dir images
    python image_downloader.py --url "https://<public page>" --types jpg,png --min-kb 30 --max 50

Dependencies: requests, beautifulsoup4
"""
import argparse
import csv
import hashlib
import re
import struct
from pathlib import Path
from urllib.parse import urljoin, urlsplit

import requests
from bs4 import BeautifulSoup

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


def image_size(b):
    """Return (format, width, height) from the file header; no extra libraries."""
    if b[:8] == b"\x89PNG\r\n\x1a\n" and len(b) >= 24:
        w, h = struct.unpack(">II", b[16:24])
        return "png", w, h
    if b[:6] in (b"GIF87a", b"GIF89a"):
        w, h = struct.unpack("<HH", b[6:10])
        return "gif", w, h
    if b[:4] == b"RIFF" and b[8:12] == b"WEBP":
        chunk = b[12:16]
        if chunk == b"VP8X":
            return "webp", int.from_bytes(b[24:27], "little") + 1, int.from_bytes(b[27:30], "little") + 1
        if chunk == b"VP8 ":
            w, h = struct.unpack("<HH", b[26:30])
            return "webp", w & 0x3FFF, h & 0x3FFF
        if chunk == b"VP8L":
            bits = int.from_bytes(b[21:25], "little")
            return "webp", (bits & 0x3FFF) + 1, ((bits >> 14) & 0x3FFF) + 1
        return "webp", None, None
    if b[:2] == b"\xff\xd8":
        i = 2
        while i < len(b) - 9:
            if b[i] != 0xFF:
                i += 1
                continue
            marker = b[i + 1]
            if marker in (0xC0, 0xC1, 0xC2, 0xC3, 0xC5, 0xC6, 0xC7, 0xC9, 0xCA, 0xCB, 0xCD, 0xCE, 0xCF):
                h, w = struct.unpack(">HH", b[i + 5:i + 9])
                return "jpg", w, h
            seg = struct.unpack(">H", b[i + 2:i + 4])[0]
            i += 2 + seg
        return "jpg", None, None
    if b.lstrip()[:5] in (b"<?xml", b"<svg ") or b"<svg" in b[:500]:
        return "svg", None, None
    return "other", None, None


def size_class(w):
    if not w:
        return "unknown"
    return "small" if w < 400 else ("medium" if w < 1200 else "large")


def best_src(img, base):
    srcset = img.get("srcset") or img.get("data-srcset")
    if srcset:
        best, bw = None, -1
        for part in srcset.split(","):
            bits = part.strip().split()
            if not bits:
                continue
            m = re.match(r"(\d+)", bits[1]) if len(bits) > 1 else None
            w = int(m.group(1)) if m else 0
            if w > bw:
                best, bw = bits[0], w
        if best:
            return urljoin(base, best)
    src = img.get("src") or img.get("data-src")
    return urljoin(base, src) if src and not src.startswith("data:") else None


def main():
    ap = argparse.ArgumentParser(description="Download and sort images from a public page")
    ap.add_argument("--url")
    ap.add_argument("--file")
    ap.add_argument("--base-url", default="")
    ap.add_argument("--out-dir", default="images")
    ap.add_argument("--types", default="jpg,jpeg,png,gif,webp,svg")
    ap.add_argument("--min-kb", type=float, default=5)
    ap.add_argument("--max", type=int, default=200)
    ap.add_argument("--pause", type=float, default=1.0)
    a = ap.parse_args()
    if a.file:
        html, base = Path(a.file).read_text(encoding="utf-8", errors="replace"), a.base_url
    elif a.url:
        html, base = polite_get(a.url, pause=a.pause).text, a.url
    else:
        ap.error("give --url or --file")
    types = {t.strip().lower().replace("jpeg", "jpg") for t in a.types.split(",")}
    urls = []
    for img in BeautifulSoup(html, "html.parser").find_all("img"):
        u = best_src(img, base)
        if u and u not in urls:
            urls.append(u)
    out = Path(a.out_dir)
    seen, index = set(), []
    for u in urls[:a.max]:
        try:
            b = polite_get(u, pause=a.pause).content
        except Exception as e:
            print(f"SKIP {u}: {e}")
            continue
        fmt, w, h = image_size(b)
        kb = len(b) / 1024
        digest = hashlib.sha1(b).hexdigest()
        if fmt not in types or kb < a.min_kb or digest in seen:
            continue
        seen.add(digest)
        folder = out / fmt / size_class(w)
        folder.mkdir(parents=True, exist_ok=True)
        stem = re.sub(r"[^\w.-]+", "_", Path(urlsplit(u).path).stem)[:60] or "image"
        p = folder / f"{stem}_{digest[:6]}.{fmt}"
        p.write_bytes(b)
        index.append({"File": str(p), "Source": u, "Format": fmt, "Width": w, "Height": h, "KB": round(kb, 1)})
    out.mkdir(parents=True, exist_ok=True)
    with open(out / "images_index.csv", "w", newline="", encoding="utf-8-sig") as fh:
        cw = csv.DictWriter(fh, fieldnames=["File", "Source", "Format", "Width", "Height", "KB"])
        cw.writeheader()
        cw.writerows(index)
    print(f"{len(urls)} image links, {len(index)} saved -> {out}")


if __name__ == "__main__":
    main()
