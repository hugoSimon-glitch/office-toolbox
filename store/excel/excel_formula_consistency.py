#!/usr/bin/env python3
"""Excel 同列公式一致性檢查 (covers n300_py_130)

將公式轉成相對位置格式，搵出同一欄入面突然唔同或者被數值覆蓋嘅儲存格。

Input :
    --file       要檢查嘅 Excel 檔（xlsx / xlsm）（必填）
    --min        同一欄最少要有幾多條公式先檢查（預設 4）
Output:
    Formula_Consistency.xlsx，列出同一欄入面突然唔同或者被數值覆蓋嘅儲存格；原檔冇改動
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python excel_formula_consistency.py --file file.xlsx

Dependencies: pandas, openpyxl
"""
import argparse
import collections
import datetime as dt
import os
import re
import sys
from pathlib import Path

import pandas as pd
from openpyxl import Workbook, load_workbook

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


def show(v):
    """報告用文字：日期只顯示日子。"""
    return f"{v:%Y-%m-%d}" if isinstance(v, (dt.datetime, pd.Timestamp)) and not pd.isna(v) and v == v.normalize() else txt(v)


def run(a):
    from openpyxl.formula import Tokenizer
    from openpyxl.utils import column_index_from_string, get_column_letter
    if not Path(a.file).is_file():
        fail(f"搵唔到檔案：{a.file}")
    try:
        wb = load_workbook(a.file)
    except Exception as e:
        fail(f"打唔開（{type(e).__name__}），可能有密碼或者唔係 xlsx")
    REF = re.compile(r"(\$?)([A-Z]{1,3})(\$?)(\d+)")
    def rel(f, r, c):
        out = []
        for t in Tokenizer(f).items:
            v = t.value
            if t.type == "OPERAND" and t.subtype == "RANGE":
                sheet, bang, ref = v.rpartition("!")
                v = sheet + bang + REF.sub(lambda m: (f"R{m[4]}" if m[3] else f"R[{int(m[4]) - r}]") + (f"C{m[2]}" if m[1] else f"C[{column_index_from_string(m[2]) - c}]"), ref)
            out.append(v.upper() if t.type != "OPERAND" else v)
        return "".join(out)
    rows, n = [], 0
    for ws in wb.worksheets:
        col = {}
        for r in ws.iter_rows():
            for c in r:
                if c.value is not None:
                    col.setdefault(c.column, {})[c.row] = c
        for k, cells in col.items():
            F = {r: rel(c.value, r, k) for r, c in cells.items() if c.data_type == "f" and isinstance(c.value, str)}
            n += len(F)
            if len(F) < int(a.min):
                continue
            block, blocks = [], []
            for r in range(min(F), max(F) + 1):  # 用空格或文字分開每一段
                c = cells.get(r)
                if c is None or (r not in F and not isinstance(c.value, (int, float))):
                    blocks, block = blocks + [block], []
                else:
                    block.append(r)
            for b in [*blocks, block]:
                fs = collections.Counter(F[r] for r in b if r in F)
                if sum(fs.values()) < int(a.min):
                    continue
                top, m = fs.most_common(1)[0]
                if m < sum(fs.values()) * .6:
                    continue
                eg = next(r for r in b if F.get(r) == top)
                for r in b:
                    if F.get(r) == top:
                        continue
                    last = r == b[-1] and r in F and re.search(r"(?i)SUM|SUBTOTAL", F[r])
                    rows.append({"工作表": ws.title, "儲存格": f"{get_column_letter(k)}{r}", "問題": "⚠ 可能係總計列" if last else "❌ 公式同上下唔同" if r in F else "❌ 公式被數值覆蓋", "現有內容": show(cells[r].value), "同欄常見寫法": f"{get_column_letter(k)}{eg}：{cells[eg].value}"})
    p = save({"Findings": rows or [{"結果": "全部一致"}]}, a.out, a.file, "Formula_Consistency.xlsx")
    print(f"✅ 檢查 {n} 條公式，{sum(r['問題'].startswith('❌') for r in rows)} 個儲存格有問題 -> {p}")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='Excel 同列公式一致性檢查')
    ap.add_argument("--file", help='要檢查嘅 Excel 檔（xlsx / xlsm）（必填）')
    ap.add_argument("--min", default='4', help='同一欄最少要有幾多條公式先檢查')
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--file', a.file),):
        if not value:
            fail(f"請填寫 {flag}")
    run(a)


if __name__ == "__main__":
    main()
