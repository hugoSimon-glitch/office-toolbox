#!/usr/bin/env python3
"""招聘網站會計/財務職位薪酬市場抓取 (covers py2_scr_03)

Collects job ads from a public job-search results page you choose and sums up
salary ranges, years of experience and skills asked for. No site is built in.
Many job boards forbid automated reading in their terms or robots.txt: the
script stops when robots.txt says no, and you should only use it on a site
whose terms allow it. It never logs in.

Input : --url        a public search-results page, e.g. accountant jobs in HK
        --card       CSS selector for one job card on that page (e.g. "article")
        --title / --company / --salary / --link   CSS selectors inside a card
        --next       CSS selector of the "next page" link (optional), --pages N
        --detail     also open each job's own page to read the full text for skills
        --skills     words to count, default: Excel,SAP,Oracle,Xero,HKFRS,IFRS,
                     audit,tax,payroll,VBA,Python,Power BI,CPA,HKICPA,ACCA,Cantonese,Mandarin
Output: Excel (--out) with
          "Jobs"    title, company, salary text, min / max monthly HKD, years, link
          "Salary"  count, median min, median max, by job title keyword
          "Skills"  how many ads mention each skill
        Salary text like "HK$25,000 - 35,000/month", "$30K-$40K", "HKD 480,000 p.a."
        is turned into monthly HKD (annual / 12).

Example
    python job_salary_scraper.py --url "https://<job site>/search?q=accountant" --card "article" --title "h2" --company ".company" --salary ".salary" --link "a"
    python job_salary_scraper.py --file saved_results.html --card ".job" --title ".title" --salary ".pay"

Dependencies: requests, beautifulsoup4, pandas (openpyxl to write Excel)
"""
import argparse
import re
from pathlib import Path
from urllib.parse import urljoin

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

SKILLS = "Excel,SAP,Oracle,Xero,HKFRS,IFRS,audit,tax,payroll,VBA,Python,Power BI,CPA,HKICPA,ACCA,Cantonese,Mandarin"


def parse_salary(text):
    t = str(text).upper().replace(",", "")
    nums = []
    for n, k in re.findall(r"(\d+(?:\.\d+)?)\s*(K)?", t):
        v = float(n) * (1000 if k else 1)
        if v >= 1000:
            nums.append(v)
    if not nums:
        return None, None
    lo, hi = min(nums[:2]), max(nums[:2])
    if re.search(r"P\.?A\.?|ANNUM|YEAR|ANNUAL|年薪", t) or lo > 200000:
        lo, hi = lo / 12, hi / 12
    elif re.search(r"HOUR|時薪", t):
        return None, None
    return round(lo), round(hi)


def years(text):
    m = re.search(r"(\d+)\s*\+?\s*(?:-\s*\d+\s*)?(?:years?|yrs?|年)", str(text), re.I)
    return int(m.group(1)) if m else None


def pick(card, sel):
    if not sel:
        return ""
    el = card.select_one(sel)
    return el.get_text(" ", strip=True) if el else ""


def main():
    ap = argparse.ArgumentParser(description="Job ads salary and skills summary")
    ap.add_argument("--url")
    ap.add_argument("--file")
    ap.add_argument("--card", required=True)
    ap.add_argument("--title", required=True)
    ap.add_argument("--company")
    ap.add_argument("--salary")
    ap.add_argument("--link", default="a")
    ap.add_argument("--next")
    ap.add_argument("--pages", type=int, default=1)
    ap.add_argument("--detail", action="store_true")
    ap.add_argument("--skills", default=SKILLS)
    ap.add_argument("--pause", type=float, default=2.0)
    ap.add_argument("--out", default="job_salary.xlsx")
    a = ap.parse_args()
    if not (a.url or a.file):
        ap.error("give --url or --file")
    pages = [(Path(a.file).read_text(encoding="utf-8", errors="replace"), a.url or "")] if a.file else []
    url = a.url
    while not a.file and url and len(pages) < a.pages:
        r = polite_get(url, pause=a.pause)
        pages.append((r.text, url))
        nxt = BeautifulSoup(r.text, "html.parser").select_one(a.next) if a.next else None
        url = urljoin(url, nxt["href"]) if nxt and nxt.get("href") else None
    rows = []
    for html, base in pages:
        for card in BeautifulSoup(html, "html.parser").select(a.card):
            link_el = card.select_one(a.link) if a.link else None
            link = urljoin(base, link_el["href"]) if link_el and link_el.get("href") else ""
            text = card.get_text(" ", strip=True)
            if a.detail and link:
                try:
                    text = BeautifulSoup(polite_get(link, pause=a.pause).text, "html.parser").get_text(" ", strip=True)
                except Exception as e:
                    print(f"detail skipped {link}: {e}")
            sal = pick(card, a.salary)
            lo, hi = parse_salary(sal)
            rows.append({"Title": pick(card, a.title), "Company": pick(card, a.company), "Salary Text": sal,
                         "Min Monthly HKD": lo, "Max Monthly HKD": hi, "Years": years(text), "Link": link,
                         "_text": text.lower()})
    jobs = pd.DataFrame(rows)
    if jobs.empty:
        raise SystemExit("no job cards found: check --card")
    skills = [s.strip() for s in a.skills.split(",") if s.strip()]
    sk = pd.DataFrame([{"Skill": s, "Ads": int(jobs["_text"].str.contains(re.escape(s.lower())).sum())} for s in skills])
    sk["% of ads"] = (sk["Ads"] / len(jobs)).round(3)
    jobs["Level"] = jobs["Title"].str.extract(r"(?i)(senior|junior|assistant|manager|director|controller|officer|clerk|accountant)",
                                              expand=False).str.title().fillna("Other")
    sal = jobs.groupby("Level", as_index=False).agg(Ads=("Title", "count"), With_Salary=("Min Monthly HKD", "count"),
                                                     Median_Min=("Min Monthly HKD", "median"),
                                                     Median_Max=("Max Monthly HKD", "median"),
                                                     Median_Years=("Years", "median"))
    save_excel({"Jobs": jobs.drop(columns="_text"), "Salary": sal, "Skills": sk.sort_values("Ads", ascending=False)},
               a.out, money_cols=("Min Monthly HKD", "Max Monthly HKD", "Median_Min", "Median_Max"),
               pct_cols=("% of ads",))
    print(f"{len(jobs)} ads, {jobs['Min Monthly HKD'].notna().sum()} with salary -> {a.out}")


if __name__ == "__main__":
    main()
