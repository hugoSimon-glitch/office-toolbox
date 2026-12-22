#!/usr/bin/env python3
"""UAT 銷售與採購交易鏈資料產生器 (covers n300_py_017)

產生互相對得上嘅報價、訂單、送貨同發票資料，並可加入部分送貨、多次開單等情況。

Input :
    --count      銷售鏈數量（預設 20）
    --side       sales 係銷售鏈，purchase 係採購鏈（預設 sales）
    --seed       隨機種子（預設 1）
    --start      第一張單日期（預設 2026-01-05）
Output:
    UAT_Chain.xlsx，工作表：Quotes、Orders、Deliveries、Invoices、Check；包括分批送貨、部分開單同取消
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python uat_transaction_chain.py

Dependencies: pandas, openpyxl
"""
import argparse
import os
import random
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
    n, rnd, d0 = int(a.count), random.Random(int(a.seed)), pd.Timestamp(a.start)
    if a.side not in ("sales", "purchase"):
        fail("--side 只可以係 sales 或者 purchase")
    q, o, g, v, chk = [], [], [], [], []
    pre = ("SQ", "SO", "DN", "SI") if a.side == "sales" else ("PQ", "PO", "GR", "PI")
    party = "Customer" if a.side == "sales" else "Vendor"
    kinds = ["一次過", "分批送貨", "部分送貨", "分批開單", "取消"]
    for i in range(1, n + 1):
        kind, qty, price = kinds[(i - 1) % 5], rnd.randrange(4, 100), Decimal(rnd.randrange(100, 99999)) / 100
        d, who, item = d0 + pd.Timedelta(days=i), f"TEST-{party[0]}{rnd.randrange(1, 11):03d}", f"TEST-ITEM-{rnd.randrange(1, 21):03d}"
        amt = lambda x: float((price * x).quantize(Decimal("0.01"), ROUND_HALF_UP))
        base = {party: who, "Item": item}
        q.append({"Quote No": f"{pre[0]}{i:05d}", "Date": d, **base, "Qty": qty, "Unit Price": float(price), "Amount": amt(qty), "情景": kind})
        o.append({"Order No": f"{pre[1]}{i:05d}", "Quote No": f"{pre[0]}{i:05d}", "Date": d + pd.Timedelta(days=2), **base, "Qty": qty, "Unit Price": float(price), "Amount": amt(qty), "Status": "Cancelled" if kind == "取消" else "Open"})
        half = qty // 2
        ship = {"一次過": [qty], "分批送貨": [half, qty - half], "部分送貨": [half], "分批開單": [qty], "取消": []}[kind]
        bill = {"分批開單": [half, qty - half]}.get(kind, ship)
        for k, x in enumerate(ship, 1):
            g.append({"Delivery No": f"{pre[2]}{i:05d}-{k}", "Order No": f"{pre[1]}{i:05d}", "Date": d + pd.Timedelta(days=3 + k * 2), **base, "Qty": x})
        for k, x in enumerate(bill, 1):
            v.append({"Invoice No": f"{pre[3]}{i:05d}-{k}", "Order No": f"{pre[1]}{i:05d}", "Date": d + pd.Timedelta(days=6 + k * 2), **base, "Qty": x, "Unit Price": float(price), "Amount": amt(x)})
        chk.append({"Order No": f"{pre[1]}{i:05d}", "情景": kind, "訂單數量": qty, "已送": sum(ship), "已開單": sum(bill), "預期未送": 0 if kind == "取消" else qty - sum(ship), "預期已送未開單": sum(ship) - sum(bill)})
    p = save({"Quotes": q, "Orders": o, "Deliveries": g, "Invoices": v, "Check": chk}, a.out, ".", "UAT_Chain.xlsx")
    print(f"✅ {n} 條{'銷售' if a.side == 'sales' else '採購'}鏈：送貨 {len(g)} 張、發票 {len(v)} 張 -> {p}")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='UAT 銷售與採購交易鏈資料產生器')
    ap.add_argument("--count", default='20', help='銷售鏈數量')
    ap.add_argument("--side", default='sales', help='sales 係銷售鏈，purchase 係採購鏈')
    ap.add_argument("--seed", default='1', help='隨機種子')
    ap.add_argument("--start", default='2026-01-05', help='第一張單日期')
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    run(a)


if __name__ == "__main__":
    main()
