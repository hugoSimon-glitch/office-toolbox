#!/usr/bin/env python3
"""Collect closing prices and dividend history for a list of stock codes (covers py_scr_04).

Data source: any public CSV or JSON download URL that takes the stock code
in the address. You give the address pattern with {symbol} in it:
    --price-url "https://<data provider>/download?symbol={symbol}&interval=d"
    --div-url   "https://<data provider>/dividends?symbol={symbol}"   (optional)
The script works out the columns itself (Date + Close / Adj Close, and
Date + Dividend / Amount) from CSV or from a JSON list of records.
Pick a provider whose terms allow this use (many free sites do not allow
automated downloads or redistribution) - no provider is hard-coded.
Codes: --symbols "0005.HK,0700.HK,2800.HK" or --symbols-file codes.txt
Output: stock_prices.xlsx
          "Close"      one column per code, one row per date
          "Dividends"  code, ex-date, amount
          "Summary"    last close, change vs --since date, dividends in period,
                       simple dividend yield (dividends in last 12 months / last close)

Example
    python stock_price_history.py --symbols "0005.HK,0700.HK" --price-url "https://<provider>/{symbol}.csv" --since 2026-01-01

Dependencies: requests, pandas
"""
import argparse
import io
import sys
import time
from datetime import datetime, timedelta
from pathlib import Path
from urllib import robotparser
from urllib.parse import urljoin, urlparse

import pandas as pd
import requests

UA = "Mozilla/5.0 (compatible; acc-automation-script/1.0; personal use)"


def allowed(url):
    rp = robotparser.RobotFileParser()
    rp.set_url(urljoin(f"{urlparse(url).scheme}://{urlparse(url).netloc}", "/robots.txt"))
    try:
        rp.read()
    except Exception:
        return True
    return rp.can_fetch(UA, url)


def load(url):
    if not allowed(url):
        raise RuntimeError("robots.txt disallows this URL")
    r = requests.get(url, headers={"User-Agent": UA}, timeout=30)
    r.raise_for_status()
    text = r.text.strip()
    if text.startswith("[") or text.startswith("{"):
        data = r.json()
        if isinstance(data, dict):                    # find the first list of records inside
            for v in data.values():
                if isinstance(v, list):
                    data = v
                    break
        return pd.json_normalize(data)
    return pd.read_csv(io.StringIO(text))


def find_col(df, names):
    low = {str(c).lower().replace(" ", "").replace("_", ""): c for c in df.columns}
    for n in names:
        if n in low:
            return low[n]
    for key, c in low.items():
        if any(n in key for n in names):
            return c
    return None


def main():
    ap = argparse.ArgumentParser(description="Stock closing prices and dividends")
    ap.add_argument("--symbols", default="")
    ap.add_argument("--symbols-file")
    ap.add_argument("--price-url", required=True, help="address with {symbol}")
    ap.add_argument("--div-url", help="address with {symbol} (optional)")
    ap.add_argument("--since", default=(datetime.now() - timedelta(days=365)).strftime("%Y-%m-%d"))
    ap.add_argument("--pause", type=float, default=2.0, help="seconds between requests")
    ap.add_argument("--out", default="stock_prices.xlsx")
    a = ap.parse_args()

    syms = [s.strip() for s in a.symbols.split(",") if s.strip()]
    if a.symbols_file:
        syms += [l.strip() for l in Path(a.symbols_file).read_text(encoding="utf-8").splitlines() if l.strip()]
    if not syms:
        sys.exit("Give --symbols or --symbols-file")
    since = pd.Timestamp(a.since)
    closes, divs, summary = {}, [], []
    for i, s in enumerate(syms):
        if i:
            time.sleep(a.pause)
        try:
            df = load(a.price_url.format(symbol=s))
            dc, cc = find_col(df, ["date", "time", "timestamp"]), find_col(df, ["adjclose", "close", "price", "last"])
            if dc is None or cc is None:
                raise RuntimeError(f"cannot find date/close columns in {list(df.columns)}")
            ser = pd.Series(pd.to_numeric(df[cc], errors="coerce").values, index=pd.to_datetime(df[dc], errors="coerce")).dropna()
            ser = ser[ser.index >= since].sort_index()
            closes[s] = ser
        except Exception as e:
            print(f"{s}: price download failed - {e}")
            continue
        d12 = 0.0
        if a.div_url:
            time.sleep(a.pause)
            try:
                dv = load(a.div_url.format(symbol=s))
                dc2, ac = find_col(dv, ["exdate", "date"]), find_col(dv, ["dividend", "amount", "value", "cash"])
                dv = pd.DataFrame({"Code": s, "Ex-date": pd.to_datetime(dv[dc2], errors="coerce"), "Amount": pd.to_numeric(dv[ac], errors="coerce")}).dropna()
                divs.append(dv[dv["Ex-date"] >= since])
                d12 = dv[dv["Ex-date"] >= pd.Timestamp.now() - pd.Timedelta(days=365)]["Amount"].sum()
            except Exception as e:
                print(f"{s}: dividend download failed - {e}")
        last = ser.iloc[-1] if len(ser) else None
        first = ser.iloc[0] if len(ser) else None
        summary.append({"Code": s, "First date": ser.index[0].date() if len(ser) else None, "First close": first,
                        "Last date": ser.index[-1].date() if len(ser) else None, "Last close": last,
                        "Change %": round((last / first - 1) * 100, 2) if first else None,
                        "Dividends last 12m": round(d12, 4), "Dividend yield %": round(d12 / last * 100, 2) if last else None})
        print(f"{s}: {len(ser)} price rows, last close {last}")

    with pd.ExcelWriter(a.out, engine="openpyxl") as xw:
        pd.DataFrame(summary).to_excel(xw, sheet_name="Summary", index=False)
        if closes:
            tbl = pd.DataFrame(closes)
            tbl.index.name = "Date"
            tbl.reset_index().assign(Date=lambda x: x["Date"].dt.date).to_excel(xw, sheet_name="Close", index=False)
        (pd.concat(divs) if divs else pd.DataFrame(columns=["Code", "Ex-date", "Amount"])).to_excel(xw, sheet_name="Dividends", index=False)
    print(f"Saved: {a.out}")


if __name__ == "__main__":
    main()
