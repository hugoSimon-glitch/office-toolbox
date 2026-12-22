#!/usr/bin/env python3
"""Excel 隱藏工作表與隱藏資料稽核 (covers n300_py_128)

列出隱藏或深度隱藏工作表、隱藏列欄、備註同已命名範圍，對外發送前檢查。

Input :
    --file       要檢查嘅 Excel 檔（xlsx / xlsm）（必填）
Output:
    Hidden_Audit.xlsx，列出隱藏工作表、列、欄、備註、命名範圍、白色字同外部連結；原檔冇改動
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python excel_hidden_audit.py --file file.xlsx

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
    from openpyxl.utils import get_column_letter
    if not Path(a.file).is_file():
        fail(f"搵唔到檔案：{a.file}")
    try:
        wb = load_workbook(a.file, keep_links=True)
    except Exception as e:
        fail(f"打唔開（{type(e).__name__}），可能有密碼或者唔係 xlsx")
    rows = []
    def add(kind, sheet, where, what=""):
        rows.append({"類型": kind, "工作表": sheet, "位置": where, "內容": str(what)[:300]})
    def spans(xs):
        xs, out = sorted(xs), []
        for x in xs:
            if out and x == out[-1][1] + 1:
                out[-1][1] = x
            else:
                out.append([x, x])
        return out
    for ws in wb.worksheets:
        if ws.sheet_state != "visible":
            add("❌ 深度隱藏工作表" if ws.sheet_state == "veryHidden" else "⚠ 隱藏工作表", ws.title, "整張", f"{ws.max_row} 列 × {ws.max_column} 欄")
        used = {(c.row, c.column) for r in ws.iter_rows() for c in r if c.value is not None}
        has_r, has_c = {r for r, _ in used}, {c for _, c in used}
        for x, y in spans([i for i, d in ws.row_dimensions.items() if d.hidden]):
            n = sum(x <= r <= y for r in has_r)
            add("⚠ 隱藏列", ws.title, f"{x}:{y}", f"{n} 列有資料" + ("（可能係篩選造成）" if ws.auto_filter.ref else "")) if n else None
        for d in ws.column_dimensions.values():
            if d.hidden:
                x, y = d.min, min(d.max, ws.max_column)
                n = sum(x <= c <= y for c in has_c)
                add("⚠ 隱藏欄", ws.title, f"{get_column_letter(x)}:{get_column_letter(max(x, y))}", f"{n} 欄有資料") if n else None
        for r in ws.iter_rows():
            for c in r:
                if c.comment:
                    add("⚠ 備註", ws.title, c.coordinate, c.comment.text)
                if c.value is not None:
                    rgb, fill = c.font.color.rgb if c.font and c.font.color and c.font.color.type == "rgb" else None, c.fill.fgColor.rgb if c.fill and c.fill.fill_type == "solid" else None
                    if (isinstance(rgb, str) and rgb[-6:].upper() == "FFFFFF" and (not isinstance(fill, str) or fill[-6:].upper() == "FFFFFF") and not (c.fill and c.fill.fill_type)) or c.number_format == ";;;":
                        add("❌ 睇唔到嘅文字", ws.title, c.coordinate, show(c.value))
    for name, d in [*wb.defined_names.items(), *[(f"{ws.title}!{k}", v) for ws in wb.worksheets for k, v in ws.defined_names.items()]]:
        if not name.split("!")[-1].startswith("_xlnm"):
            add("❌ 失效命名範圍" if "#REF!" in (d.attr_text or "") else "⚠ 隱藏命名範圍" if d.hidden else "命名範圍", "", name, d.attr_text)
    for k in getattr(wb, "_external_links", []):
        add("❌ 外部連結", "", "", k.file_link.Target if k.file_link is not None else "")
    pr = wb.properties
    for k, v in (("作者", pr.creator), ("最後修改人", pr.lastModifiedBy), ("公司備註", pr.description), ("關鍵字", pr.keywords)):
        if v and v != "openpyxl":
            add("⚠ 文件屬性", "", k, v)
    c = collections.Counter(r["類型"] for r in rows)
    p = save({"Audit": rows or [{"結果": "冇發現"}], "Summary": [{"類型": k, "數量": n} for k, n in c.most_common()] or [{"結果": "冇發現"}]}, a.out, a.file, "Hidden_Audit.xlsx")
    print(f"✅ 發現 {len(rows)} 項：" + "、".join(f"{k.strip('❌⚠ ')} {n}" for k, n in c.most_common()) + f" -> {p}")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='Excel 隱藏工作表與隱藏資料稽核')
    ap.add_argument("--file", help='要檢查嘅 Excel 檔（xlsx / xlsm）（必填）')
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--file', a.file),):
        if not value:
            fail(f"請填寫 {flag}")
    run(a)


if __name__ == "__main__":
    main()
