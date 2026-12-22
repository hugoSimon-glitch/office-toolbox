#!/usr/bin/env python3
"""UAT 供應商主檔假資料產生器 (covers n300_py_016)

產生指定數量嘅虛構供應商，包括編號、名稱、付款條款、幣別同明顯屬測試用嘅戶口號碼，可設固定種子重現。

Input :
    --count      要產生幾多個供應商（預設 50）
    --seed       隨機種子，同一個數字會產生同一批資料（預設 1）
    --prefix     供應商編號字首（預設 TESTV）
Output:
    UAT_Vendors.xlsx，全部名稱有 TEST 字眼，電郵用 example.com，戶口以 000 開頭
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python uat_fake_vendors.py

Dependencies: pandas, openpyxl
"""
import argparse
import os
import random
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
    n, rnd = int(a.count), random.Random(int(a.seed))
    if not 1 <= n <= 100000:
        fail("--count 要喺 1 至 100000 之間")
    A, B = ["晨光", "海港", "百川", "天合", "新域", "嘉禾", "遠航", "明德"], ["貿易", "物流", "科技", "工程", "印刷", "餐飲", "顧問", "設備"]
    E, G = ["Sunrise", "Harbour", "Rivers", "Unity", "Newfield", "Harvest", "Voyage", "Bright"], ["Trading", "Logistics", "Technology", "Engineering", "Printing", "Catering", "Consulting", "Equipment"]
    rows = []
    for i in range(1, n + 1):
        x, y = rnd.randrange(8), rnd.randrange(8)
        rows.append({"Vendor Code": f"{a.prefix}{i:05d}", "Name EN": f"TEST {E[x]} {G[y]} {i} Limited", "Name ZH": f"測試{A[x]}{B[y]}{i}有限公司", "Currency": rnd.choices(["HKD", "USD", "CNY", "EUR"], [6, 2, 1, 1])[0],
                     "Payment Terms": rnd.choice(["NET7", "NET30", "NET45", "EOM30", "COD"]), "Bank Account": f"000-{rnd.randrange(10**6):06d}-{i % 1000:03d}", "Email": f"vendor{i}@example.com",
                     "Tax Code": rnd.choice(["T0", "T1"]), "Status": rnd.choices(["Active", "Blocked"], [9, 1])[0]})
    p = save({"Vendors": rows}, a.out, ".", "UAT_Vendors.xlsx")
    print(f"✅ 產生 {n} 個虛構供應商（種子 {a.seed}） -> {p}")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='UAT 供應商主檔假資料產生器')
    ap.add_argument("--count", default='50', help='要產生幾多個供應商')
    ap.add_argument("--seed", default='1', help='隨機種子，同一個數字會產生同一批資料')
    ap.add_argument("--prefix", default='TESTV', help='供應商編號字首')
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    run(a)


if __name__ == "__main__":
    main()
