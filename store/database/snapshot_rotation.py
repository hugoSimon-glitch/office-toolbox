#!/usr/bin/env python3
"""資料庫歷史快照自動滾動清理 (covers py2_db_07)

Keeps: every snapshot from the last --keep-days days (default 30), plus the
last snapshot of each month (month-end copy) for --keep-months months (default
24; 0 = keep all month-ends). Everything else is "old".

Input : --folder with backup files, --pattern (default "*.db"). The snapshot date
        is read from the file name (20261219, 2026-12-19, 2026_12_19); files
        without a date in the name use their last-modified date.
Output: a plan printed on screen and saved as rotation_plan.csv in the folder:
        file, date, KEEP / OLD and the reason.
        Nothing is changed unless you add --apply. With --apply the OLD files
        are MOVED into a sub-folder "_old_snapshots" (not deleted), so you can
        check them and delete that folder yourself.

Example
    python snapshot_rotation.py --folder D:\\Backups\\ledger
    python snapshot_rotation.py --folder backups --pattern "ledger_*.db" --keep-days 14 --keep-months 12 --apply

Dependencies: none (pathlib, datetime are in the standard library)
"""
import argparse
import csv
import re
import shutil
from datetime import date, datetime, timedelta
from pathlib import Path

DATE_RE = re.compile(r"(20\d{2})[-_.]?(0[1-9]|1[0-2])[-_.]?(0[1-9]|[12]\d|3[01])")


def snap_date(p):
    m = DATE_RE.search(p.name)
    if m:
        try:
            return date(int(m.group(1)), int(m.group(2)), int(m.group(3))), "name"
        except ValueError:
            pass
    return datetime.fromtimestamp(p.stat().st_mtime).date(), "modified"


def main():
    ap = argparse.ArgumentParser(description="Rotate snapshot backups")
    ap.add_argument("--folder", required=True)
    ap.add_argument("--pattern", default="*.db")
    ap.add_argument("--keep-days", type=int, default=30)
    ap.add_argument("--keep-months", type=int, default=24)
    ap.add_argument("--today", help="YYYY-MM-DD (for testing)")
    ap.add_argument("--apply", action="store_true", help="move OLD files into _old_snapshots")
    a = ap.parse_args()
    folder = Path(a.folder)
    today = date.fromisoformat(a.today) if a.today else date.today()
    files = [p for p in folder.glob(a.pattern) if p.is_file()]
    info = [(p, *snap_date(p)) for p in files]
    last_in_month = {}
    for p, d, _ in info:
        k = (d.year, d.month)
        if k not in last_in_month or d > last_in_month[k][1] or (d == last_in_month[k][1] and p.name > last_in_month[k][0].name):
            last_in_month[k] = (p, d)
    month_keys = sorted(last_in_month, reverse=True)
    keep_month = set(month_keys if a.keep_months == 0 else month_keys[:a.keep_months])
    cutoff = today - timedelta(days=a.keep_days)
    plan = []
    for p, d, src in sorted(info, key=lambda x: x[1]):
        if d >= cutoff:
            act, why = "KEEP", f"within {a.keep_days} days"
        elif last_in_month[(d.year, d.month)][0] == p and (d.year, d.month) in keep_month:
            act, why = "KEEP", "month-end copy"
        elif last_in_month[(d.year, d.month)][0] == p:
            act, why = "OLD", f"month-end copy older than {a.keep_months} months"
        else:
            act, why = "OLD", "older and not a month-end copy"
        plan.append({"File": p.name, "Date": d.isoformat(), "Date From": src, "Action": act, "Reason": why})
    with open(folder / "rotation_plan.csv", "w", newline="", encoding="utf-8-sig") as fh:
        w = csv.DictWriter(fh, fieldnames=["File", "Date", "Date From", "Action", "Reason"])
        w.writeheader()
        w.writerows(plan)
    old = [r for r in plan if r["Action"] == "OLD"]
    for r in plan:
        print(f"{r['Action']:<4} {r['Date']}  {r['File']}  ({r['Reason']})")
    if a.apply and old:
        dest = folder / "_old_snapshots"
        dest.mkdir(exist_ok=True)
        for r in old:
            shutil.move(str(folder / r["File"]), str(dest / r["File"]))
        print(f"moved {len(old)} file(s) to {dest}")
    else:
        print(f"{len(plan) - len(old)} keep, {len(old)} old" + ("" if a.apply else "  (dry run: add --apply to move the old files)"))


if __name__ == "__main__":
    main()
