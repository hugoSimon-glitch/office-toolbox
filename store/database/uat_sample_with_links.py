#!/usr/bin/env python3
"""正式資料抽樣並保留關聯關係 (covers n300_py_026)

由多張表抽取少量客戶同相關單據，保留主從關係並替換識別資料，輸出小型測試集。

Input :
    --book       多張表嘅 Excel，每張工作表一個資料表（必填）
    --root       起點表名，例如 Customers（必填）
    --links      關聯，格式 子表.欄=父表.欄，用 ; 分隔，例如 Invoices.CustID=Customers.CustID（必填）
    --count      起點表抽幾多列（預設 20）
    --mask       要替換嘅欄，格式 表.欄，用 ; 分隔
    --seed       隨機種子（預設 1）
Output:
    UAT_Sample.xlsx，保留全部關聯資料；同一個原值會變同一個替代值
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python uat_sample_with_links.py --book book.xlsx --root root.xlsx --links links.xlsx

Dependencies: pandas, openpyxl
"""
import argparse
import os
import re
import sys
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


def key(series):
    return series.map(txt)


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
    if not Path(a.book).is_file():
        fail(f"搵唔到檔案：{a.book}")
    B = {k: v.dropna(how="all").reset_index(drop=True) for k, v in pd.read_excel(a.book, sheet_name=None, dtype=object).items()}
    def col(ref):
        t, _, c = ref.strip().partition(".")
        if t not in B or c not in B[t].columns:
            fail(f"搵唔到「{ref}」，請檢查表名同欄名")
        return t, c
    if a.root not in B:
        fail(f"搵唔到起點表 {a.root}，現有：{'、'.join(B)}")
    L = [(col(x.split("=")[0]), col(x.split("=")[1])) for x in many(a.links) if x.count("=") == 1]
    if not L:
        fail("--links 格式要係 子表.欄=父表.欄")
    n = min(int(a.count), len(B[a.root]))
    keep = {t: set() for t in B}
    keep[a.root] = set(B[a.root].sample(n, random_state=int(a.seed)).index)
    vals = lambda t, c: {txt(v) for v in B[t].loc[sorted(keep[t]), c]} - {""}
    down, changed = {a.root}, True
    while changed:  # 由起點向下搵子資料
        changed = False
        for (ct, cc), (pt, pc) in L:
            if pt in down:
                add = set(B[ct].index[key(B[ct][cc]).isin(vals(pt, pc))]) - keep[ct]
                if add or ct not in down:
                    keep[ct] |= add
                    down.add(ct)
                    changed = True
    changed = True
    while changed:  # 補返所有子資料需要嘅父資料
        changed = False
        for (ct, cc), (pt, pc) in L:
            add = set(B[pt].index[key(B[pt][pc]).isin(vals(ct, cc))]) - keep[pt]
            if add:
                keep[pt] |= add
                changed = True
    out = {t: d.loc[sorted(keep[t])].copy() for t, d in B.items() if keep[t]}
    fake = {}
    masks = [col(x) for x in many(a.mask)]
    masks += [y for l in L for x, y in (l, l[::-1]) if x in masks and y not in masks]
    for t, c in masks:
        if t in out:
            out[t][c] = [None if not txt(v) else fake.setdefault(txt(v), f"MASK{len(fake) + 1:05d}") for v in out[t][c]]
    bad = sum(len(set(key(out[ct][cc])) - {""} - set(key(out[pt][pc]))) for (ct, cc), (pt, pc) in L if ct in out and pt in out)
    info = [{"表": t, "原有列": len(d), "抽取列": len(keep[t])} for t, d in B.items()]
    p = save({**out, "_Info": info}, a.out, a.book, "UAT_Sample.xlsx")
    print(f"{'✅' if not bad else '⚠'} 抽出 {sum(map(len, keep.values()))} 列，斷開關聯 {bad} 個，替換 {len(fake)} 個值 -> {p}\n未列入 --mask 嘅欄位會保留原值，分享前請先檢查。")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='正式資料抽樣並保留關聯關係')
    ap.add_argument("--book", help='多張表嘅 Excel，每張工作表一個資料表（必填）')
    ap.add_argument("--root", help='起點表名，例如 Customers（必填）')
    ap.add_argument("--links", help='關聯，格式 子表.欄=父表.欄，用 ; 分隔，例如 Invoices.CustID=Customers.CustID（必填）')
    ap.add_argument("--count", default='20', help='起點表抽幾多列')
    ap.add_argument("--mask", help='要替換嘅欄，格式 表.欄，用 ; 分隔')
    ap.add_argument("--seed", default='1', help='隨機種子')
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--book', a.book), ('--root', a.root), ('--links', a.links),):
        if not value:
            fail(f"請填寫 {flag}")
    run(a)


if __name__ == "__main__":
    main()
