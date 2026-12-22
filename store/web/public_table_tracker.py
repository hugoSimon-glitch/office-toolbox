#!/usr/bin/env python3
"""物業/租金成交價公開資料追蹤 (covers py2_scr_02)

Keeps a history of a public table of property sale or rent records and
compares each run with the last one. No website is built in: choose a public
source whose terms allow automated reading (for example a government open-data
CSV, or a page that publishes a plain HTML table). The script checks robots.txt
and never logs in.

Input : --url  a public page with an HTML table, or a direct .csv / .json link
        --file the same saved on your computer
        --match text that appears in the table you want (when the page has several)
        --key-cols  columns that identify one record (e.g. "Estate,Block,Floor,Flat,Date")
        --price-col and --area-col (saleable area, sq ft) to add price per sq ft
        --group-col column to summarise by (e.g. District or Estate)
Output: history workbook (--history, default property_history.xlsx) with
          "History"  every record ever seen, with First Seen date
          "New"      records that are new in this run
          "Summary"  by group and run date: count, median price, median $/sq ft,
                     and change vs the previous run

Example
    python public_table_tracker.py --url "https://<open data>/transactions.csv" --key-cols "Estate,Flat,Date" --price-col Price --area-col Area --group-col District
    python public_table_tracker.py --file rent_page.html --match "Monthly Rent" --price-col "Rent" --area-col "Saleable Area" --group-col Estate

Dependencies: requests, beautifulsoup4, pandas (openpyxl to write Excel)
"""
import argparse
import io
import re
from datetime import date
from pathlib import Path

import pandas as pd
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

def save_excel(sheets, out, money_cols=(), pct_cols=()):
    """Write {sheet name: DataFrame} to a formatted .xlsx (bold header, frozen row 1,
    auto column width, #,##0.00 on money columns, 0.0% on percent columns)."""
    from openpyxl.styles import Font
    from openpyxl.utils import get_column_letter
    with pd.ExcelWriter(out, engine="openpyxl") as xw:
        for name, df in sheets.items():
            df.to_excel(xw, sheet_name=name[:31], index=False)
            ws = xw.sheets[name[:31]]
            for i, col in enumerate(df.columns, 1):  # text starting with "=" stays text, never a formula
                if not pd.api.types.is_numeric_dtype(df[col]) and df[col].astype(str).str.startswith("=").any():
                    for cell in ws[get_column_letter(i)][1:]:
                        if isinstance(cell.value, str) and cell.value.startswith("="):
                            cell.data_type = "s"
            for c in ws[1]:
                c.font = Font(bold=True)
            ws.freeze_panes = "A2"
            for i, col in enumerate(df.columns, 1):
                letter = get_column_letter(i)
                width = max([len(str(col))] + [len(str(v)) for v in df[col].head(500)]) + 2
                ws.column_dimensions[letter].width = min(max(width, 8), 60)
                fmt = "#,##0.00" if col in money_cols else ("0.0%" if col in pct_cols else None)
                if fmt:
                    for cell in ws[letter][1:]:
                        cell.number_format = fmt
    return out


def read_table(path, sheet=None):
    """Read .xlsx/.xls/.csv into a DataFrame with stripped column names."""
    p = Path(path)
    if p.suffix.lower() in (".csv", ".txt"):
        df = pd.read_csv(p, encoding="utf-8-sig")
    else:
        df = pd.read_excel(p, sheet_name=sheet or 0)
    df.columns = [str(c).strip() for c in df.columns]
    return df


def to_date(series):
    """Parse dates: ISO (2026-12-31) first, then day-first (31/12/2026)."""
    s = series.astype(str).str.strip()
    iso = pd.to_datetime(s.where(s.str.match(r"^\d{4}-\d{1,2}-\d{1,2}")), errors="coerce", format="%Y-%m-%d")
    iso = iso.fillna(pd.to_datetime(s.where(s.str.match(r"^\d{4}-\d{1,2}-\d{1,2}")).str[:10], errors="coerce", format="%Y-%m-%d"))
    rest = pd.to_datetime(s.where(iso.isna()), errors="coerce", dayfirst=True, format="mixed")
    return iso.fillna(rest)


def html_tables(html, match=None):
    soup = BeautifulSoup(html, "html.parser")
    out = []
    for tb in soup.find_all("table"):
        if match and match not in tb.get_text(" "):
            continue
        rows = [[c.get_text(" ", strip=True) for c in tr.find_all(["th", "td"])] for tr in tb.find_all("tr")]
        rows = [r for r in rows if r]
        if len(rows) < 2:
            continue
        w = max(len(r) for r in rows)
        rows = [r + [""] * (w - len(r)) for r in rows]
        out.append(pd.DataFrame(rows[1:], columns=[h or f"Col{i + 1}" for i, h in enumerate(rows[0])]))
    return out


def load(a):
    if a.file:
        raw = Path(a.file).read_bytes()
        name = a.file.lower()
    else:
        r = polite_get(a.url, pause=a.pause)
        raw, name = r.content, a.url.lower().split("?")[0]
    if name.endswith(".csv"):
        return pd.read_csv(io.BytesIO(raw), encoding="utf-8-sig")
    if name.endswith(".json"):
        return pd.json_normalize(pd.read_json(io.BytesIO(raw)).to_dict("records"))
    tables = html_tables(raw.decode("utf-8", errors="replace"), a.match)
    if not tables:
        raise SystemExit("no matching table found")
    return max(tables, key=len)


def num(s):
    return pd.to_numeric(s.astype(str).str.replace(r"[^\d.\-]", "", regex=True), errors="coerce")


def main():
    ap = argparse.ArgumentParser(description="Track a public property price / rent table")
    ap.add_argument("--url")
    ap.add_argument("--file")
    ap.add_argument("--match")
    ap.add_argument("--key-cols", required=True)
    ap.add_argument("--price-col", required=True)
    ap.add_argument("--area-col")
    ap.add_argument("--group-col")
    ap.add_argument("--history", default="property_history.xlsx")
    ap.add_argument("--pause", type=float, default=1.5)
    a = ap.parse_args()
    if not (a.url or a.file):
        ap.error("give --url or --file")
    df = load(a)
    df.columns = [str(c).strip() for c in df.columns]
    keys = [k.strip() for k in a.key_cols.split(",")]
    df["Price (num)"] = num(df[a.price_col])
    if a.area_col:
        df["Area (num)"] = num(df[a.area_col])
        df["Price per sq ft"] = (df["Price (num)"] / df["Area (num)"]).round(2)
    df["_key"] = df[keys].astype(str).agg("|".join, axis=1)
    today = str(date.today())
    hist_path = Path(a.history)
    if hist_path.exists():
        hist = pd.read_excel(hist_path, sheet_name="History")
        old_summary = pd.read_excel(hist_path, sheet_name="Summary")
    else:
        hist, old_summary = pd.DataFrame(columns=list(df.columns) + ["First Seen"]), pd.DataFrame()
    seen = set(hist["_key"].astype(str)) if "_key" in hist else set()
    new = df[~df["_key"].isin(seen)].copy()
    new["First Seen"] = today
    hist = pd.concat([hist, new], ignore_index=True)
    g = a.group_col or "All"
    if g == "All":
        df["All"] = "All"
    agg = {"Records": ("Price (num)", "count"), "Median Price": ("Price (num)", "median")}
    if a.area_col:
        agg["Median $/sq ft"] = ("Price per sq ft", "median")
    summ = df.groupby(g, as_index=False).agg(**agg)
    summ.insert(0, "Run Date", today)
    if len(old_summary):
        last = old_summary[old_summary["Run Date"].astype(str) != today]
        if len(last):
            prev = last[last["Run Date"] == last["Run Date"].max()][[g, "Median Price"]].rename(columns={"Median Price": "Prev Median"})
            summ = summ.merge(prev, on=g, how="left")
            summ["Change %"] = ((summ["Median Price"] / summ["Prev Median"] - 1) * 100).round(2)
        old_summary = old_summary[old_summary["Run Date"].astype(str) != today]
    summary = pd.concat([old_summary, summ], ignore_index=True)
    save_excel({"History": hist, "New": new, "Summary": summary}, hist_path,
               money_cols=("Price (num)", "Price per sq ft", "Median Price", "Median $/sq ft", "Prev Median"))
    print(f"{len(df)} records read, {len(new)} new, history {len(hist)} -> {hist_path}")


if __name__ == "__main__":
    main()
