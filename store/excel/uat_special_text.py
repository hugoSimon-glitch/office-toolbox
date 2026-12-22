#!/usr/bin/env python3
"""特殊字元與中英混合文字測試包 (covers n300_py_021)

產生繁簡中文、全形半形、表情符號、引號、換行同超長文字，用嚟測試畫面同匯入檔處理。

Input :
    --field      要測試嘅欄位名稱（可留空）
    --max        欄位最長字數（預設 50）
Output:
    UAT_Special_Text.xlsx 同 UAT_Special_Text.csv，每列有測試文字、Unicode 編碼同檢查重點
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python uat_special_text.py

Dependencies: pandas, openpyxl
"""
import argparse
import csv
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
    m = int(a.max)
    T = [("繁體中文", "測試有限公司"), ("簡體中文", "测试有限公司"), ("香港字", "嘅咗喺啲嚟瞓"), ("罕用字", "堃喆𨋢𠝹"), ("中英混合", "ABC 測試 Ltd."), ("全形字", "ＡＢＣ１２３"), ("表情符號", "OK 👍🏽 😀"), ("日文韓文", "テスト 테스트"),
         ("重音字母", "Café Zoë Ñandú"), ("單引號", "O'Brien"), ("雙引號", 'He said "OK"'), ("逗號", "A, B, C"), ("分號與直線", "A;B|C"), ("Tab", "A\tB"), ("換行", "Line 1\nLine 2"), ("前後空格", "  ABC  "), ("不換行空格", "A\u00a0B"),
         ("零寬字元", "A\u200bB"), ("反斜線", "C:\\Temp\\new"), ("HTML 標籤", "<b>test</b>"), ("HTML 符號", "A & B &amp; C"), ("公式開頭", "=1+1"), ("加減號開頭", "+852 1234"), ("前置零", "000123"), ("科學記數法", "1E10"), ("似日期", "1-2"),
         ("NULL 字眼", "NULL"), ("百分號", "50% off"), ("右至左文字", "שלום"), ("剛好最長", "測" * m), ("超出一字", "測" * (m + 1)), ("表情佔位", "😀" * (m // 2))]
    rows = [{"Case ID": f"TX-{i:03d}", "Field": a.field or "", "類型": k, "測試文字": v, "字數": len(v), "UTF-8 bytes": len(v.encode()), "Unicode": " ".join(f"U+{ord(c):04X}" for c in v[:12]),
             "Expected": "拒絕或提示太長" if k == "超出一字" else "儲存、顯示同匯出後同輸入一樣；唔可以執行公式或 HTML", "Result": ""} for i, (k, v) in enumerate(T, 1)]
    p = save({"Special Text": rows}, a.out, ".", "UAT_Special_Text.xlsx")
    c = out_path(None, p, p.stem + ".csv")
    with open(c, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(["Case ID", "Value"])
        w.writerows([r["Case ID"], r["測試文字"]] for r in rows)
    print(f"✅ {len(rows)} 個特殊文字個案 -> {p}\n匯入用 CSV -> {c}")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='特殊字元與中英混合文字測試包')
    ap.add_argument("--field", help='要測試嘅欄位名稱（可留空）')
    ap.add_argument("--max", default='50', help='欄位最長字數')
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    run(a)


if __name__ == "__main__":
    main()
