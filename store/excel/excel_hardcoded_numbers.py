#!/usr/bin/env python3
"""Excel 硬編碼數字公式檢查 (covers n300_py_129)

搵出公式入面直接打入嘅數字，例如稅率或匯率，列出位置供改成參數格。

Input :
    --file       要檢查嘅 Excel 檔（xlsx / xlsm）（必填）
    --allow      正常會出現嘅數字，用 ; 分隔（預設 0;1;-1;2;12;100;365）
Output:
    Hardcoded_Numbers.xlsx，工作表：Findings、By Number；原檔冇改動
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python excel_hardcoded_numbers.py --file file.xlsx

Dependencies: pandas, openpyxl
"""
import argparse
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
    from openpyxl.formula import Tokenizer
    if not Path(a.file).is_file():
        fail(f"搵唔到檔案：{a.file}")
    try:
        wb = load_workbook(a.file)
    except Exception as e:
        fail(f"打唔開（{type(e).__name__}），可能有密碼或者唔係 xlsx")
    OK, rows, n = {float(x) for x in many(a.allow)}, [], 0
    SKIP = {"ROUND(": (1,), "ROUNDUP(": (1,), "ROUNDDOWN(": (1,), "VLOOKUP(": (2, 3), "HLOOKUP(": (2, 3), "INDEX(": (1, 2), "MATCH(": (2,), "XLOOKUP(": (4, 5), "LEFT(": (1,), "RIGHT(": (1,), "MID(": (1, 2), "SUBTOTAL(": (0,), "AGGREGATE(": (0, 1), "EDATE(": (1,), "EOMONTH(": (1,), "DATE(": (0, 1, 2), "OFFSET(": (1, 2, 3, 4), "CHOOSE(": (0,), "LARGE(": (1,), "SMALL(": (1,), "WEEKDAY(": (1,), "TEXT(": ()}
    for ws in wb.worksheets:
        for r in ws.iter_rows():
            for c in r:
                v = c.value.text if hasattr(c.value, "text") else c.value
                if not (isinstance(v, str) and v.startswith("=")) or c.data_type != "f" and not hasattr(c.value, "text"):
                    continue
                n += 1
                T, st, prev = [t for t in Tokenizer(v).items if t.type != "WHITE-SPACE"], [], None
                for i, t in enumerate(T):
                    if t.subtype == "OPEN":
                        st.append([t.value.upper().replace("_XLFN.", ""), 0])
                    elif t.subtype == "CLOSE":
                        st and st.pop()
                    elif t.type == "SEP" and t.subtype == "ARG" and st:
                        st[-1][1] += 1
                    elif t.type == "OPERAND" and t.subtype == "NUMBER":
                        x = float(t.value) * (-1 if prev is not None and prev.type == "OPERATOR-PREFIX" and prev.value == "-" else 1)
                        pct = i + 1 < len(T) and T[i + 1].type == "OPERATOR-POSTFIX"
                        sole = bool(st) and T[i - 1].subtype in ("OPEN", "ARG") or prev is not None and prev.type == "OPERATOR-PREFIX"
                        if (x in OK and not pct) or (st and sole and st[-1][1] in SKIP.get(st[-1][0], ())):
                            prev = t
                            continue
                        hint = "可能係稅率或百分比" if pct or 0 < abs(x) < 1 else "可能係匯率" if 1 < x < 20 and x != int(x) else ""
                        rows.append({"工作表": ws.title, "儲存格": c.coordinate, "數字": t.value + ("%" if pct else ""), "公式": v, "提示": hint})
                    prev = t
    g = {}
    for r in rows:
        g.setdefault(r["數字"], []).append(f"{r['工作表']}!{r['儲存格']}")
    B = [{"數字": k, "出現次數": len(v), "例子": "; ".join(v[:5]), "建議": "重複出現，建議改做參數格" if len(v) > 1 else ""} for k, v in sorted(g.items(), key=lambda z: -len(z[1]))]
    p = save({"Findings": rows or [{"結果": "冇硬編碼數字"}], "By Number": B or [{"結果": "冇"}]}, a.out, a.file, "Hardcoded_Numbers.xlsx")
    print(f"✅ 檢查 {n} 條公式，{len({(r['工作表'], r['儲存格']) for r in rows})} 條有硬編碼數字，涉及 {len(g)} 個唔同數字 -> {p}")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='Excel 硬編碼數字公式檢查')
    ap.add_argument("--file", help='要檢查嘅 Excel 檔（xlsx / xlsm）（必填）')
    ap.add_argument("--allow", default='0;1;-1;2;12;100;365', help='正常會出現嘅數字，用 ; 分隔')
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--file', a.file),):
        if not value:
            fail(f"請填寫 {flag}")
    run(a)


if __name__ == "__main__":
    main()
