#!/usr/bin/env python3
"""Track product / supplier prices on public web pages and report changes (covers py_scr_05).

Watch list (watchlist.csv, UTF-8) - one row per item:
    Item,URL,Selector
    A4 paper 5 reams,https://<shop>/a4-paper,.product-price
    Toner HP 26A,https://<supplier>/hp26a,#price
Selector = CSS selector of the element that shows the price (right-click
the price in Chrome > Inspect, then Copy > Copy selector). Leave it blank
to take the first "$123.45"-looking amount on the page.
Each run:
  * fetches every URL (robots.txt checked, 3 s pause, no login)
  * reads the price (HK$ / $ / commas handled)
  * appends to price_history.csv (date, item, price, url)
  * prints and saves price_changes_<date>.xlsx: previous price, new price,
    change, change % - sorted with the biggest moves first
Use only on sites whose terms allow automated price checks; many shops
use anti-bot protection, in which case this script will simply fail.

Example
    python price_change_tracker.py --watchlist watchlist.csv

Dependencies: requests, beautifulsoup4, pandas
"""
import argparse
import re
import time
from datetime import datetime
from pathlib import Path
from urllib import robotparser
from urllib.parse import urljoin, urlparse

import pandas as pd
import requests
from bs4 import BeautifulSoup

UA = "Mozilla/5.0 (compatible; acc-automation-script/1.0; personal use)"
PRICE_RE = re.compile(r"(?:HK\$|HKD|US\$|\$|＄)\s?(\d{1,3}(?:,\d{3})*(?:\.\d{1,2})?|\d+(?:\.\d{1,2})?)")


def allowed(url):
    rp = robotparser.RobotFileParser()
    rp.set_url(urljoin(f"{urlparse(url).scheme}://{urlparse(url).netloc}", "/robots.txt"))
    try:
        rp.read()
    except Exception:
        return True
    return rp.can_fetch(UA, url)


def read_price(html, selector):
    soup = BeautifulSoup(html, "html.parser")
    text = ""
    if selector:
        el = soup.select_one(selector)
        if el is None:
            return None, "selector not found"
        text = el.get_text(" ", strip=True) or el.get("content", "")
        m = re.search(r"\d{1,3}(?:,\d{3})*(?:\.\d{1,2})?|\d+(?:\.\d{1,2})?", text)
        return (float(m.group(0).replace(",", "")), "") if m else (None, f"no number in '{text[:40]}'")
    meta = soup.find("meta", attrs={"itemprop": "price"}) or soup.find("meta", attrs={"property": "product:price:amount"})
    if meta and meta.get("content"):
        return float(meta["content"].replace(",", "")), ""
    m = PRICE_RE.search(soup.get_text(" ", strip=True))
    return (float(m.group(1).replace(",", "")), "first price on page") if m else (None, "no price found")


def main():
    ap = argparse.ArgumentParser(description="Price change tracker")
    ap.add_argument("--watchlist", default="watchlist.csv")
    ap.add_argument("--history", default="price_history.csv")
    ap.add_argument("--pause", type=float, default=3.0)
    a = ap.parse_args()

    wl = pd.read_csv(a.watchlist, dtype=str, keep_default_na=False)
    today = datetime.now().strftime("%Y-%m-%d")
    hist_path = Path(a.history)
    hist = pd.read_csv(hist_path) if hist_path.exists() else pd.DataFrame(columns=["Date", "Item", "Price", "URL", "Note"])
    new_rows = []
    for i, r in wl.iterrows():
        if i:
            time.sleep(a.pause)
        url = r["URL"].strip()
        try:
            if not allowed(url):
                raise RuntimeError("robots.txt disallows")
            resp = requests.get(url, headers={"User-Agent": UA}, timeout=30)
            resp.raise_for_status()
            resp.encoding = resp.apparent_encoding or resp.encoding
            price, note = read_price(resp.text, r.get("Selector", "").strip())
        except Exception as e:
            price, note = None, f"error: {e}"
        new_rows.append({"Date": today, "Item": r["Item"], "Price": price, "URL": url, "Note": note})
        print(f"{r['Item']}: {price if price is not None else '-'} {note}")

    new = pd.DataFrame(new_rows)
    prev = hist[hist["Date"] < today].dropna(subset=["Price"]).sort_values("Date").groupby("Item").tail(1).set_index("Item")
    rep = []
    for _, r in new.iterrows():
        p0 = prev["Price"].get(r["Item"]) if r["Item"] in prev.index else None
        ch = None if p0 is None or r["Price"] is None else round(r["Price"] - float(p0), 2)
        rep.append({"Item": r["Item"], "Previous date": prev["Date"].get(r["Item"]) if r["Item"] in prev.index else None,
                    "Previous price": p0, "Price today": r["Price"], "Change": ch,
                    "Change %": round(ch / float(p0) * 100, 2) if ch is not None and float(p0) else None, "Note": r["Note"], "URL": r["URL"]})
    rep = pd.DataFrame(rep).sort_values("Change %", key=lambda s: pd.to_numeric(s, errors="coerce").abs(),
                                        ascending=False, na_position="last")
    hist = pd.concat([hist[hist["Date"] != today], new], ignore_index=True)
    hist.to_csv(hist_path, index=False, encoding="utf-8-sig")
    rep.to_excel(f"price_changes_{today}.xlsx", index=False)
    moved = rep[pd.to_numeric(rep["Change"], errors="coerce").fillna(0) != 0]
    print(f"\n{len(moved)} item(s) changed price. Report: price_changes_{today}.xlsx  History: {hist_path}")


if __name__ == "__main__":
    main()
