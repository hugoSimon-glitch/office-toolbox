#!/usr/bin/env python3
"""折扣與稅額捨入測試資料矩陣 (covers n300_py_029)

產生容易出現一仙差額嘅數量、單價、折扣同稅率組合，並列出逐行同整單捨入結果。

Input :
    --tax        稅率（百分比），用 ; 分隔（預設 5;8.25;10）
    --discount   折扣（百分比），用 ; 分隔（預設 0;3;7.5）
    --lines      每張單幾多行（預設 3）
    --count      試算幾多張單去搵差額（預設 200）
    --seed       隨機種子（預設 1）
Output:
    UAT_Rounding.xlsx，工作表：Invoices（逐行同整單捨入結果）、Lines
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python uat_rounding_matrix.py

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


def txt(v):
    """儲存格轉文字：空白變空字串，1.0 變 1。"""
    if v is None or (not isinstance(v, (list, tuple, dict)) and pd.isna(v)):
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()


def many(v):
    """將 A;B,C 或者換行分隔文字拆成清單。"""
    return [x.strip() for x in re.split(r"[;,、，；\n]+", txt(v)) if x.strip()]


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
    rnd, c = random.Random(int(a.seed)), Decimal("0.01")
    T, D, L, inv, lines = [Decimal(x) for x in many(a.tax)], [Decimal(x) for x in many(a.discount)], int(a.lines), [], []
    r2 = lambda v: v.quantize(c, ROUND_HALF_UP)
    for i in range(1, int(a.count) + 1):
        t, no, net_exact, net_sum, tax_line = T[(i - 1) % len(T)], f"RND{i:04d}", Decimal(0), Decimal(0), Decimal(0)
        for k in range(1, L + 1):
            q, u, disc = rnd.randrange(1, 40), Decimal(rnd.randrange(1, 9999)) / 100, rnd.choice(D)
            exact = q * u * (1 - disc / 100)
            net, tax = r2(exact), r2(r2(exact) * t / 100)
            net_exact, net_sum, tax_line = net_exact + exact, net_sum + net, tax_line + tax
            lines.append({"Invoice": no, "Line": k, "Qty": q, "Unit Price": float(u), "Discount %": float(disc), "Net": float(net), "Tax %": float(t), "Tax（逐行）": float(tax)})
        tax_total = r2(net_sum * t / 100)
        inv.append({"Invoice": no, "Tax %": float(t), "Net": float(net_sum), "Net（最後先捨入）": float(r2(net_exact)), "Tax（逐行捨入）": float(tax_line), "Tax（整單捨入）": float(tax_total), "稅額差": float(tax_line - tax_total), "淨額差": float(net_sum - r2(net_exact)), "System Tax": "", "System 用邊種": ""})
    f = pd.DataFrame(inv)
    f["x"] = f["稅額差"].abs() + f["淨額差"].abs()
    f = f.sort_values("x", ascending=False, kind="stable").drop(columns="x")
    p = save({"Invoices": f, "Lines": lines}, a.out, ".", "UAT_Rounding.xlsx")
    print(f"✅ {len(f)} 張單，{int((f['稅額差'] != 0).sum())} 張稅額會因捨入方法唔同，排喺最頂 -> {p}")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='折扣與稅額捨入測試資料矩陣')
    ap.add_argument("--tax", default='5;8.25;10', help='稅率（百分比），用 ; 分隔')
    ap.add_argument("--discount", default='0;3;7.5', help='折扣（百分比），用 ; 分隔')
    ap.add_argument("--lines", default='3', help='每張單幾多行')
    ap.add_argument("--count", default='200', help='試算幾多張單去搵差額')
    ap.add_argument("--seed", default='1', help='隨機種子')
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    run(a)


if __name__ == "__main__":
    main()
