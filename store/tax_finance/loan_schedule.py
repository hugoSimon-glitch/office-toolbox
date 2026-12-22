#!/usr/bin/env python3
"""貸款還款表與提早還款比較 (covers n300_py_146)

按本金、利率同年期產生還款表，比較額外還款後節省利息同縮短期數。

Input :
    --principal  本金（必填）
    --rate       年利率（百分比），例如 4.5（必填）
    --years      年期（必填）
    --start      首次還款日（預設 2026-01-31）
    --extra      每月額外還款（預設 0）
    --lump       一次過額外還款（預設 0）
    --lump-at    第幾期做一次過還款（預設 12）
Output:
    Loan_Schedule.xlsx，工作表：Compare、Original、With Extra；每月等額還款，尾期會調整捨入差額
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python loan_schedule.py --principal principal --rate rate --years years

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
    c = Decimal("0.01")
    try:
        P, r, n, ex, lump = Decimal(a.principal.replace(",", "")), Decimal(a.rate) / 1200, int(round(float(a.years) * 12)), Decimal(a.extra), Decimal(a.lump)
    except ArithmeticError:
        fail("本金、利率同額外還款要係數字")
    if P <= 0 or r < 0 or n < 1 or ex < 0 or lump < 0:
        fail("本金同年期要大過 0，利率同額外還款唔可以係負數")
    s0, at = pd.Timestamp(a.start), int(a.lump_at)
    r2 = lambda v: v.quantize(c, ROUND_HALF_UP)
    pay = r2(P * r / (1 - (1 + r) ** -n)) if r else r2(P / n)
    if pay <= r2(P * r):
        fail("每月還款唔夠付利息")
    def plan(extra, one):
        bal, rows, i = P, [], 0
        while bal > 0:
            i += 1
            it = r2(bal * r)
            x = min(pay, bal + it) if i < n else bal + it
            cap = x - it
            more = min(extra + (one if i == at else 0), bal - cap)
            rows.append({"期數": i, "日期": s0 + pd.DateOffset(months=i - 1), "期初結欠": float(bal), "每月還款": float(x), "利息": float(it), "本金": float(cap), "額外還款": float(more), "期末結欠": float(bal - cap - more)})
            bal -= cap + more
        return rows
    A = plan(Decimal(0), Decimal(0))
    B = plan(ex, lump) if ex or lump else A
    def summ(z):
        return {"期數": len(z), "總利息": round(sum(q["利息"] for q in z), 2), "總還款": round(sum(q["每月還款"] + q["額外還款"] for q in z), 2), "最後還款日": z[-1]["日期"].strftime("%Y-%m-%d")}
    x, y = summ(A), summ(B)
    S = [{"項目": "每月還款", "原計劃": float(pay), "額外還款後": float(pay + ex), "差異": float(ex)}] + [{"項目": k, "原計劃": x[k], "額外還款後": y[k], "差異": round(y[k] - x[k], 2) if k != "最後還款日" else ""} for k in x]
    p = save({"Compare": S, "Original": A, **({"With Extra": B} if B is not A else {})}, a.out, ".", "Loan_Schedule.xlsx")
    print(f"✅ 每月還款 {pay:,.2f}，共 {len(A)} 期，總利息 {x['總利息']:,.2f}" + (f"\n額外還款後：節省利息 {x['總利息'] - y['總利息']:,.2f}，縮短 {len(A) - len(B)} 期" if B is not A else "") + f" -> {p}\n假設利率不變，冇計提早還款罰款或者按日計息。")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='貸款還款表與提早還款比較')
    ap.add_argument("--principal", help='本金（必填）')
    ap.add_argument("--rate", help='年利率（百分比），例如 4.5（必填）')
    ap.add_argument("--years", help='年期（必填）')
    ap.add_argument("--start", default='2026-01-31', help='首次還款日')
    ap.add_argument("--extra", default='0', help='每月額外還款')
    ap.add_argument("--lump", default='0', help='一次過額外還款')
    ap.add_argument("--lump-at", default='12', help='第幾期做一次過還款')
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--principal', a.principal), ('--rate', a.rate), ('--years', a.years),):
        if not value:
            fail(f"請填寫 {flag}")
    run(a)


if __name__ == "__main__":
    main()
