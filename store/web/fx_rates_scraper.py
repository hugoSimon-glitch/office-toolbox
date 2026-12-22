#!/usr/bin/env python3
"""Fetch daily FX rates from a public web page and append them to a history file (covers py_scr_01).

Works with any public page that shows rates in an HTML table (e.g. your
bank's public "exchange rates" page). You tell the script:
    --url          the page
    --match        a word that appears in the table you want (e.g. "USD")
    --ccy-col      header (or 0-based number) of the currency column
    --rate-cols    header(s) of the rate column(s) to keep, e.g. "Buy,Sell"
    --currencies   only keep these, e.g. "USD,EUR,GBP,JPY,CNY"
Each run appends today's rates (with the fetch time and source URL) to
fx_history.xlsx (or .csv), skipping a currency already stored for the date
- so it is safe to run more than once a day or from Task Scheduler.

Good manners built in: checks robots.txt, identifies itself, one request
per run, no login. Use only pages whose terms allow automated reading;
many banks / data vendors forbid it - check first.

Example
    python fx_rates_scraper.py --url "https://<public rate page>" --match USD --ccy-col Currency --rate-cols "Buying,Selling" --currencies "USD,EUR,CNY"

Dependencies: requests, beautifulsoup4, pandas (+ lxml or html5lib for pandas.read_html; falls back to bs4)
"""
import argparse
import re
import sys
import time
from datetime import datetime
from io import StringIO
from pathlib import Path
from urllib import robotparser
from urllib.parse import urljoin, urlparse

import pandas as pd
import requests
from bs4 import BeautifulSoup

UA = "Mozilla/5.0 (compatible; acc-automation-script/1.0; personal use)"


def allowed(url):
    rp = robotparser.RobotFileParser()
    rp.set_url(urljoin(f"{urlparse(url).scheme}://{urlparse(url).netloc}", "/robots.txt"))
    try:
        rp.read()
    except Exception:
        return True                       # no robots.txt reachable -> treat as allowed
    return rp.can_fetch(UA, url)


def fetch(url):
    if not allowed(url):
        sys.exit(f"robots.txt does not allow fetching {url} - stopped.")
    r = requests.get(url, headers={"User-Agent": UA}, timeout=30)
    r.raise_for_status()
    r.encoding = r.apparent_encoding or r.encoding
    return r.text


def tables_from_html(html):
    try:
        return pd.read_html(StringIO(html))
    except Exception:
        soup = BeautifulSoup(html, "html.parser")
        out = []
        for t in soup.find_all("table"):
            rows = [[c.get_text(" ", strip=True) for c in tr.find_all(["th", "td"])] for tr in t.find_all("tr")]
            rows = [r for r in rows if r]
            if len(rows) > 1:
                w = max(len(r) for r in rows)
                rows = [r + [""] * (w - len(r)) for r in rows]
                out.append(pd.DataFrame(rows[1:], columns=rows[0]))
        return out


def pick_col(df, spec):
    if spec.isdigit():
        return df.columns[int(spec)]
    for c in df.columns:
        if spec.lower() in str(c).lower():
            return c
    raise SystemExit(f"Column '{spec}' not found. Columns: {list(df.columns)}")


def main():
    ap = argparse.ArgumentParser(description="Scrape FX rates into a history file")
    ap.add_argument("--url", required=True)
    ap.add_argument("--match", default="USD", help="text that identifies the right table")
    ap.add_argument("--ccy-col", default="0")
    ap.add_argument("--rate-cols", required=True, help="comma separated headers (partial match ok)")
    ap.add_argument("--currencies", default="", help="keep only these codes")
    ap.add_argument("--history", default="fx_history.xlsx")
    a = ap.parse_args()

    html = fetch(a.url)
    tables = [t for t in tables_from_html(html) if a.match.lower() in t.to_string().lower()]
    if not tables:
        raise SystemExit(f"No table containing '{a.match}' found on the page.")
    t = tables[0]
    t.columns = [" ".join(map(str, c)) if isinstance(c, tuple) else str(c) for c in t.columns]
    ccy = pick_col(t, a.ccy_col)
    rate_cols = [pick_col(t, c.strip()) for c in a.rate_cols.split(",")]
    out = pd.DataFrame({"Date": datetime.now().strftime("%Y-%m-%d"),
                        "Currency": t[ccy].astype(str).str.extract(r"\b([A-Z]{3})\b", expand=False).fillna(t[ccy].astype(str))})
    for c in rate_cols:
        out[c] = pd.to_numeric(t[c].astype(str).str.replace(",", "").str.extract(r"(-?\d+(?:\.\d+)?)", expand=False), errors="coerce")
    if a.currencies:
        keep = {c.strip().upper() for c in a.currencies.split(",")}
        out = out[out["Currency"].str.upper().isin(keep)]
    out = out.dropna(subset=rate_cols, how="all")
    out["Fetched at"] = datetime.now().strftime("%Y-%m-%d %H:%M")
    out["Source"] = a.url

    hist_path = Path(a.history)
    if hist_path.exists():
        hist = pd.read_csv(hist_path) if hist_path.suffix == ".csv" else pd.read_excel(hist_path)
        key = set(zip(hist["Date"].astype(str), hist["Currency"].astype(str)))
        out = out[[(d, c) not in key for d, c in zip(out["Date"], out["Currency"])]]
        hist = pd.concat([hist, out], ignore_index=True)
    else:
        hist = out
    (hist.to_csv(hist_path, index=False, encoding="utf-8-sig") if hist_path.suffix == ".csv" else hist.to_excel(hist_path, index=False))
    print(out.drop(columns=["Source"]).to_string(index=False) if len(out) else "Nothing new for today.")
    print(f"History: {hist_path} ({len(hist)} rows)")
    time.sleep(1)


if __name__ == "__main__":
    main()
