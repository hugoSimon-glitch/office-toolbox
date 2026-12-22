#!/usr/bin/env python3
"""信貸額度測試情景資料產生器 (covers n300_py_027)

產生剛好到額、超額、過期同凍結客戶情景，每項附預期批核或阻擋結果。

Input :
    --limit      信貸額度（預設 100000）
    --grace      容許超出百分比（預設 0）
    --overdue-days 逾期幾多日就要阻擋（預設 60）
Output:
    UAT_Credit_Limit.xlsx，每個情景附客戶結欠、今次訂單同預期結果
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python uat_credit_limit_cases.py

Dependencies: pandas, openpyxl
"""
import argparse
import os
import re
import sys
from decimal import ROUND_HALF_EVEN, ROUND_HALF_UP, Decimal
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
    lim, g, od = Decimal(a.limit), Decimal(a.grace), int(a.overdue_days)
    if lim <= 0 or g < 0:
        fail("額度要大過 0，容許百分比唔可以係負數")
    top, c = (lim * (1 + g / 100)).quantize(Decimal("0.01")), Decimal("0.01")
    S = [("遠低於額度", lim / 2, lim / 10, 0, "Active", 1), ("剛好到上限", lim / 2, top - lim / 2, 0, "Active", 1), ("超出一仙", lim / 2, top - lim / 2 + c, 0, "Active", 0), ("單一訂單已超額", Decimal(0), top + c, 0, "Active", 0), ("已超額再落單", top + 1, c, 0, "Active", 0),
         (f"逾期 {od - 1} 日", lim / 10, lim / 10, od - 1, "Active", 1), (f"剛好逾期 {od} 日", lim / 10, lim / 10, od, "Active", 0), ("客戶凍結", Decimal(0), lim / 10, 0, "Blocked", 0), ("額度為零（現金客戶）", Decimal(0), c, 0, "Active", 0), ("有貸方結餘", -lim / 10, top + lim / 10, 0, "Active", 1)]
    rows = []
    for i, (name, bal, order, days, status, ok) in enumerate(S, 1):
        limit = Decimal(0) if "零" in name else lim
        rows.append({"Case ID": f"CL-{i:03d}", "Customer": f"TESTCR{i:03d}", "情景": name, "Credit Limit": float(limit), "現有結欠": round(float(bal), 2), "今次訂單": round(float(order), 2), "落單後": round(float(bal + order), 2), "最長逾期日數": days, "Status": status, "Expected": "接受訂單" if ok else "阻擋或者交上級批核", "Result": ""})
    p = save({"Credit Cases": rows}, a.out, ".", "UAT_Credit_Limit.xlsx")
    print(f"✅ {len(rows)} 個信貸額度情景（可用上限 {top:,.2f}） -> {p}")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='信貸額度測試情景資料產生器')
    ap.add_argument("--limit", default='100000', help='信貸額度')
    ap.add_argument("--grace", default='0', help='容許超出百分比')
    ap.add_argument("--overdue-days", default='60', help='逾期幾多日就要阻擋')
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    run(a)


if __name__ == "__main__":
    main()
