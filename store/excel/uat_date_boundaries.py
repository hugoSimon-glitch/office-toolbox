#!/usr/bin/env python3
"""月尾年尾日期邊界資料集 (covers n300_py_020)

產生閏年、月尾、財政年度交界同跨年交易日期，配合預期會計期間供測試。

Input :
    --from-year  開始年份（預設 2026）
    --years      幾多年（預設 2）
    --fy-start   財政年度開始月份（1 至 12）（預設 4）
Output:
    UAT_Dates.xlsx，每個日期附類型、財政年度同會計期間
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python uat_date_boundaries.py

Dependencies: pandas, openpyxl
"""
import argparse
import datetime as dt
import os
import re
import sys
from pathlib import Path

import pandas as pd

def fail(msg):
    print(f"❌ {msg}")
    sys.exit(1)


def out_path(out, src, name):
    """輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。"""
    base = Path(src or ".")
    p = Path(out) if out else Path(os.environ.get("PYSTORE_DATA_OUT") or (base if base.is_dir() else base.parent)) / name
    p.parent.mkdir(parents=True, exist_ok=True)
    n, first = 2, p
    while p.exists():
        p = first.with_name(f"{first.stem} ({n}){first.suffix}")
        n += 1
    return p


def save(sheets, out, src, name, widths=60):
    """寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。"""
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    p = out_path(out, src, name)
    red, amber = PatternFill("solid", fgColor="FFC7CE"), PatternFill("solid", fgColor="FFEB9C")
    with pd.ExcelWriter(p, engine="openpyxl", datetime_format="yyyy-mm-dd") as xw:
        for title, df in sheets.items():
            df = df if isinstance(df, pd.DataFrame) else pd.DataFrame(df)
            title = re.sub(r"[\\/*?:\[\]]", "-", title)[:31]
            df = df.map(lambda v: re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", v) if isinstance(v, str) else v)
            df.to_excel(xw, sheet_name=title, index=False)
            ws = xw.sheets[title]
            ws.freeze_panes = "A2"
            for i, col in enumerate(df.columns, 1):
                size = len(str(col))
                for cell in ws[get_column_letter(i)]:
                    v = cell.value
                    if cell.row == 1:
                        cell.font = Font(bold=True)
                        continue
                    if isinstance(v, str):
                        if cell.data_type == "f":
                            cell.data_type = "s"
                        if v.startswith(("❌", "⚠")):
                            cell.fill = red if v.startswith("❌") else amber
                        if "\n" in v:
                            cell.alignment = Alignment(wrap_text=True, vertical="top")
                        size = max(size, max((sum(2 if ord(c) > 255 else 1 for c in line) for line in v.split("\n")), default=0))
                    elif isinstance(v, float):
                        cell.number_format = "#,##0.00"
                        size = max(size, len(f"{v:,.2f}"))
                    elif v is not None:
                        size = max(size, 10)
                ws.column_dimensions[get_column_letter(i)].width = min(max(size + 2, 9), widths)
            if len(df.columns) and len(df):
                ws.auto_filter.ref = ws.dimensions
    return p


def run(a):
    y0, n, fy = int(a.from_year), int(a.years), int(a.fy_start)
    if not 1 <= fy <= 12:
        fail("--fy-start 要喺 1 至 12 之間")
    D = {}
    def add(d, why):
        D.setdefault(d, []).append(why)
    for y in range(y0, y0 + n):
        for m in range(1, 13):
            first = dt.date(y, m, 1)
            add(first, "月初")
            add((first.replace(day=28) + dt.timedelta(days=4)).replace(day=1) - dt.timedelta(days=1), "月尾")
        add(dt.date(y, fy, 1), "財政年度第一日")
        add(dt.date(y, fy, 1) - dt.timedelta(days=1), "財政年度最後一日")
        add(dt.date(y, 12, 31), "年尾")
        add(dt.date(y, 1, 1), "元旦")
    leap = next(y for y in range(y0, y0 + 9) if y % 4 == 0 and (y % 100 or y % 400 == 0))
    add(dt.date(leap, 2, 29), "閏年 2 月 29 日")
    add(dt.date(leap, 3, 1), "閏日翌日")
    add(dt.date(1900, 1, 1), "系統預設日期，通常應拒絕")
    add(dt.date(9999, 12, 31), "極遠日期，通常應拒絕")
    rows = []
    for d in sorted(D):
        start = d.year if d.month >= fy else d.year - 1
        rows.append({"日期": d.isoformat(), "類型": "；".join(dict.fromkeys(D[d])), "星期": "一二三四五六日"[d.weekday()], "週末": "係" if d.weekday() > 4 else "", "財政年度": f"FY{start}" if fy == 1 else f"FY{start}/{(start + 1) % 100:02d}", "期間": (d.month - fy) % 12 + 1, "System 期間": "", "Result": ""})
    p = save({"Dates": rows, "Invalid": [{"輸入": v, "Expected": "拒絕"} for v in (f"{y0}-02-30", "31/04/2026", "2026-13-01", "00/00/0000", f"{leap + 1}-02-29", "abc")]}, a.out, ".", "UAT_Dates.xlsx")
    print(f"✅ {len(rows)} 個邊界日期同 6 個無效輸入 -> {p}")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='月尾年尾日期邊界資料集')
    ap.add_argument("--from-year", default='2026', help='開始年份')
    ap.add_argument("--years", default='2', help='幾多年')
    ap.add_argument("--fy-start", default='4', help='財政年度開始月份（1 至 12）')
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    run(a)


if __name__ == "__main__":
    main()
