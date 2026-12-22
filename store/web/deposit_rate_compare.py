#!/usr/bin/env python3
"""公開銀行定期存款利率比較表 (covers py2_scr_06)

No bank is built in. You list the public rate pages you want in a source file;
the script reads each page's rate table (robots.txt checked, no login) and lines
the rates up by tenor. Pages that load their rates with JavaScript cannot be read
this way: type those rates into the source file directly (Rate % column).

Input : --sources Excel/CSV with columns
          Bank       name to show
          URL        public page with an HTML rate table (blank if typed by hand)
          Match      a word inside the right table, e.g. "HKD" or "港元" (optional)
          Tenor      for hand-typed rows only, e.g. "3 months"
          Rate %     for hand-typed rows only
        --min-amount (optional) is only a note in the output; check each bank's
        minimum deposit and promotional conditions yourself.
Output: Excel (--out) with
          "Rates"   Bank, Tenor (normalised to months), Rate %, Source
          "Compare" tenor x bank table, best rate per tenor highlighted in "Best"
          "Raw"     every table row read, for checking

Example
    python deposit_rate_compare.py --sources fd_sources.xlsx
    python deposit_rate_compare.py --sources fd_sources.csv --tenors 1,3,6,12 --out fd_2026_12.xlsx

Dependencies: requests, beautifulsoup4, pandas (openpyxl to write Excel)
"""
import argparse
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

CN = {"一": 1, "兩": 2, "二": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9, "十": 10, "十二": 12, "十八": 18, "二十四": 24}


def tenor_months(text):
    t = str(text).lower().replace("個", "")
    m = re.search(r"(\d+)\s*(day|days|日|天)", t)
    if m:
        return round(int(m.group(1)) / 30, 2)
    m = re.search(r"(\d+)\s*(week|weeks|星期|週)", t)
    if m:
        return round(int(m.group(1)) * 7 / 30, 2)
    m = re.search(r"(\d+)\s*(month|months|mth|mths|m\b|月)", t)
    if m:
        return float(m.group(1))
    m = re.search(r"(\d+)\s*(year|years|yr|年)", t)
    if m:
        return float(m.group(1)) * 12
    for k in sorted(CN, key=len, reverse=True):
        if k + "月" in t:
            return float(CN[k])
        if k + "年" in t:
            return float(CN[k] * 12)
    return None


def rate_of(cells):
    for c in cells:
        m = re.search(r"(\d{1,2}\.\d{1,4})\s*%?", c)
        if m and float(m.group(1)) < 30:
            return float(m.group(1))
    return None


def read_rates(html, match):
    soup = BeautifulSoup(html, "html.parser")
    rows = []
    for tb in soup.find_all("table"):
        if match and match not in tb.get_text(" "):
            continue
        for tr in tb.find_all("tr"):
            cells = [c.get_text(" ", strip=True) for c in tr.find_all(["th", "td"])]
            if len(cells) < 2:
                continue
            tm = tenor_months(cells[0])
            r = rate_of(cells[1:])
            rows.append({"Cells": " | ".join(cells), "Tenor (months)": tm, "Rate %": r})
    return rows


def main():
    ap = argparse.ArgumentParser(description="Compare public fixed deposit rates")
    ap.add_argument("--sources", required=True)
    ap.add_argument("--tenors", default="1,3,6,12", help="months to compare")
    ap.add_argument("--pause", type=float, default=2.0)
    ap.add_argument("--out", default=f"fd_rates_{date.today()}.xlsx")
    a = ap.parse_args()
    src = read_table(a.sources)
    want = [float(x) for x in a.tenors.split(",")]
    rates, raw = [], []
    for _, s in src.iterrows():
        bank = str(s.get("Bank", "")).strip()
        url = str(s.get("URL", "") or "").strip()
        if url and url.lower() != "nan":
            try:
                r = polite_get(url, pause=a.pause)
                r.encoding = r.apparent_encoding or r.encoding
                match = s.get("Match")
                rows = read_rates(r.text, None if pd.isna(match) else str(match))
            except Exception as e:
                print(f"SKIP {bank}: {e}")
                continue
            for row in rows:
                raw.append({"Bank": bank, **row})
                if row["Tenor (months)"] in want and row["Rate %"] is not None:
                    rates.append({"Bank": bank, "Tenor (months)": row["Tenor (months)"], "Rate %": row["Rate %"], "Source": url})
        elif not pd.isna(s.get("Rate %")):
            tm = tenor_months(s.get("Tenor", ""))
            rates.append({"Bank": bank, "Tenor (months)": tm, "Rate %": float(s["Rate %"]), "Source": "typed by hand"})
    rt = pd.DataFrame(rates)
    if rt.empty:
        raise SystemExit("no rates found; check the Match words or type the rates in")
    rt = rt.sort_values(["Tenor (months)", "Rate %"], ascending=[True, False]).drop_duplicates(["Bank", "Tenor (months)"])
    cmp_ = rt.pivot_table(index="Tenor (months)", columns="Bank", values="Rate %", aggfunc="max")
    cmp_["Best"] = cmp_.idxmax(axis=1)
    cmp_["Best Rate %"] = cmp_.drop(columns="Best").max(axis=1)
    save_excel({"Rates": rt, "Compare": cmp_.reset_index(), "Raw": pd.DataFrame(raw)}, a.out)
    print(f"{len(rt)} rates from {rt['Bank'].nunique()} banks -> {a.out}")


if __name__ == "__main__":
    main()
