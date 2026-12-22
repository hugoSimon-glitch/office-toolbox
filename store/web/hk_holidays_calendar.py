#!/usr/bin/env python3
"""公開假期 / 交易日曆自動同步 CSV (covers py2_scr_09)

Reads the Hong Kong general holidays published by the government (1823) as
open data on data.gov.hk, and builds a working-day calendar.
  Source (checked 2026-12-19): https://www.1823.gov.hk/common/ical/en.json
  Chinese names: https://www.1823.gov.hk/common/ical/tc.json  (use --lang tc)
  The JSON covers the current year, the year before and the year after.

Input : nothing (downloads the official JSON), or --file a saved copy of it.
        --year (default: every year in the file); --saturday-working if
        Saturdays are working days for you; --extra-holidays a CSV of company
        days off (Date, Name) to add.
Output: in --out-dir (default "hk_calendar"):
          hk_holidays_<years>.csv     Date, Weekday, Holiday name
          hk_workdays_<years>.csv     every date: Weekday, Is Holiday, Is Working Day,
                                      Working Day No. in month
          hk_workdays_per_month.csv   working days per month
        Files are UTF-8 with BOM so Excel shows Chinese correctly.

Example
    python hk_holidays_calendar.py --year 2027
    python hk_holidays_calendar.py --lang tc --saturday-working --extra-holidays company_days.csv

Dependencies: requests, pandas
"""
import argparse
import json
from pathlib import Path

import pandas as pd
import requests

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

SRC = {"en": "https://www.1823.gov.hk/common/ical/en.json", "tc": "https://www.1823.gov.hk/common/ical/tc.json",
       "sc": "https://www.1823.gov.hk/common/ical/sc.json"}


def holidays_from(data):
    cal = data["vcalendar"][0] if isinstance(data.get("vcalendar"), list) else data["vcalendar"]
    rows = []
    for ev in cal.get("vevent", []):
        start = ev["dtstart"][0] if isinstance(ev["dtstart"], list) else ev["dtstart"]
        end = ev.get("dtend", [start])[0] if isinstance(ev.get("dtend"), list) else ev.get("dtend", start)
        d0, d1 = pd.to_datetime(str(start)[:8], format="%Y%m%d"), pd.to_datetime(str(end)[:8], format="%Y%m%d")
        for d in pd.date_range(d0, max(d0, d1 - pd.Timedelta(days=1))):
            rows.append({"Date": d, "Holiday": ev.get("summary", "")})
    return pd.DataFrame(rows)


def main():
    ap = argparse.ArgumentParser(description="Hong Kong general holidays and working-day calendar")
    ap.add_argument("--lang", choices=["en", "tc", "sc"], default="en")
    ap.add_argument("--file", help="saved copy of the 1823 JSON")
    ap.add_argument("--year", type=int, action="append")
    ap.add_argument("--saturday-working", action="store_true")
    ap.add_argument("--extra-holidays", help="CSV with Date, Name")
    ap.add_argument("--out-dir", default="hk_calendar")
    a = ap.parse_args()
    if a.file:
        raw = Path(a.file).read_bytes()
    else:
        raw = polite_get(SRC[a.lang], pause=0).content
    data = json.loads(raw.decode("utf-8-sig"))
    hol = holidays_from(data)
    if a.extra_holidays:
        ex = pd.read_csv(a.extra_holidays, encoding="utf-8-sig")
        hol = pd.concat([hol, pd.DataFrame({"Date": pd.to_datetime(ex["Date"]), "Holiday": ex["Name"].astype(str) + " (company)"})])
    hol = hol.drop_duplicates("Date").sort_values("Date")
    years = a.year or sorted(hol["Date"].dt.year.unique())
    hol = hol[hol["Date"].dt.year.isin(years)]
    out = Path(a.out_dir)
    out.mkdir(parents=True, exist_ok=True)
    tag = f"{min(years)}" if len(years) == 1 else f"{min(years)}-{max(years)}"
    h = hol.assign(Weekday=hol["Date"].dt.day_name(), Date=hol["Date"].dt.strftime("%Y-%m-%d"))[["Date", "Weekday", "Holiday"]]
    h.to_csv(out / f"hk_holidays_{tag}.csv", index=False, encoding="utf-8-sig")
    days = pd.DataFrame({"Date": pd.date_range(f"{min(years)}-01-01", f"{max(years)}-12-31")})
    days["Weekday"] = days["Date"].dt.day_name()
    names = dict(zip(hol["Date"], hol["Holiday"]))
    days["Holiday"] = days["Date"].map(names).fillna("")
    days["Is Holiday"] = days["Holiday"] != ""
    off = days["Date"].dt.weekday.isin([6] if a.saturday_working else [5, 6])
    days["Is Working Day"] = ~(off | days["Is Holiday"])
    days["Month"] = days["Date"].dt.strftime("%Y-%m")
    days["Working Day No."] = days.groupby("Month")["Is Working Day"].cumsum().where(days["Is Working Day"], "")
    per = days.groupby("Month", as_index=False).agg(Calendar_Days=("Date", "count"),
                                                    Working_Days=("Is Working Day", "sum"),
                                                    Holidays=("Is Holiday", "sum"))
    days["Date"] = days["Date"].dt.strftime("%Y-%m-%d")
    days.to_csv(out / f"hk_workdays_{tag}.csv", index=False, encoding="utf-8-sig")
    per.to_csv(out / "hk_workdays_per_month.csv", index=False, encoding="utf-8-sig")
    print(f"{len(h)} holidays in {tag}, {int(per['Working_Days'].sum())} working days -> {out}")


if __name__ == "__main__":
    main()
