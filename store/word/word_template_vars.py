#!/usr/bin/env python3
"""Word 範本變數檢查器 (covers n300_py_134)

搵出 Word 範本所有變數標記，對照 Excel 欄名，列出未填、拼錯同多餘變數。

Input :
    --template   Word 範本檔 (.docx)（必填）
    --data       資料表，用嚟對照欄名
    --style      變數標記：{{}}、[]、<<>> 或 «»（預設 {{}}）
    --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
Output:
    Template_Vars.xlsx，工作表：Variables、Unused Columns
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python word_template_vars.py --template template.xlsx

Dependencies: pandas, openpyxl, python-docx
"""
import argparse
import difflib
import os
import re
import sys
from pathlib import Path

import pandas as pd
from docx import Document

ALIAS = {
    "Case ID": "個案編號|測試個案編號|Test Case ID|TC ID|Case No", "ID": "編號|Req ID|需求編號|Requirement ID", "Description": "描述|內容|說明",
    "Requirement ID": "需求編號|Req ID", "Module": "模組|功能模組", "Role": "角色", "Status": "狀態", "Result": "結果|測試結果", "Steps": "步驟|測試步驟",
    "Expected": "預期結果|Expected Result", "Actual": "實際結果|Actual Result", "Title": "標題|名稱|Summary", "Tester": "測試員|Tested By", "Date": "日期",
    "Defect ID": "缺陷編號|Bug ID|Issue Key", "Severity": "嚴重程度", "Priority": "優先級|優先次序", "Owner": "負責人|Assignee", "Amount": "金額",
    "Currency": "幣別|貨幣", "Account": "科目|科目編號", "User": "用戶|使用者", "Permission": "權限", "Round": "輪次|Cycle", "Precondition": "前置條件",
    "Created": "開單日期|Created Date", "Closed": "關閉日期|Closed Date", "Due Date": "到期日", "Vendor": "供應商", "Customer": "客戶", "Company": "公司",
    "Invoice": "發票編號|Invoice No", "Department": "部門", "Name": "姓名|名稱", "Type": "類型", "Hours": "時數|工時", "Version": "版本",
}


MAP = {}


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


def read(path, cols="", sheet=None, header=0):
    """讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。"""
    p = Path(path or "")
    if not p.is_file():
        fail(f"搵唔到檔案：{path}")
    if p.suffix.lower() in (".csv", ".txt"):
        for enc in ("utf-8-sig", "cp950", "gb18030"):
            try:
                df = pd.read_csv(p, dtype=str, encoding=enc, header=header)
                break
            except UnicodeDecodeError:
                continue
        else:
            fail(f"讀唔到 {p.name} 嘅文字編碼，請另存為 UTF-8 CSV")
    else:
        book = pd.ExcelFile(p)
        if sheet and sheet not in book.sheet_names:
            fail(f"{p.name} 冇工作表「{sheet}」，現有：{'、'.join(book.sheet_names)}")
        df = book.parse(sheet or 0, dtype=object, header=header)
        book.close()
    df = df.dropna(how="all").reset_index(drop=True)
    if header is None:
        return df
    df.columns = [txt(c) for c in df.columns]
    low = {c.casefold(): c for c in reversed(df.columns)}
    missing = []
    for want in [c.strip() for c in cols.split(",") if c.strip()]:
        name, optional = want.rstrip("?"), want.endswith("?")
        options = [MAP[name]] if name in MAP else [name, *ALIAS.get(name, "").split("|")]
        hit = next((low[o.casefold()] for o in options if o.casefold() in low), None)
        if hit is None and optional:
            df[name] = None
        elif hit is None:
            missing.append(name)
        elif hit != name:
            if name in df.columns:
                df = df.drop(columns=name)
            df[name] = df[hit] if hit in MAP.values() else df.pop(hit)
    if missing:
        fail(f"{p.name} 欠缺欄位：{'、'.join(missing)}。現有欄位：{'、'.join(df.columns)}。欄名唔同可以用 --map \"{missing[0]}=你嘅欄名\"")
    return df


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
    if not Path(a.template).is_file():
        fail(f"搵唔到範本：{a.template}")
    L = {"{{}}": r"\{\{\s*([^{}]+?)\s*\}\}", "[]": r"\[([^\[\]]+?)\]", "<<>>": r"<<\s*([^<>]+?)\s*>>", "«»": r"«\s*([^«»]+?)\s*»"}
    if a.style not in L:
        fail("--style 只可以係 " + "、".join(L))
    rx, V, broken = re.compile(L[a.style]), {}, []
    op, cl = {"{{}}": ("{{", "}}"), "[]": ("[", "]"), "<<>>": ("<<", ">>"), "«»": ("«", "»")}[a.style]
    def blocks(part, where):
        for i, q in enumerate(part.paragraphs, 1):
            yield f"{where}段落 {i}", q.text
        for i, t in enumerate(part.tables, 1):
            for j, r in enumerate(t.rows, 1):
                for c in dict.fromkeys(r.cells):
                    yield from blocks(c, f"{where}表格 {i} 第 {j} 列 ")
    doc = Document(a.template)
    src = list(blocks(doc, ""))
    for i, s in enumerate(doc.sections, 1):
        src += [*blocks(s.header, f"第 {i} 節頁首 "), *blocks(s.footer, f"第 {i} 節頁尾 ")]
    for where, text in src:
        for m in rx.finditer(text):
            V.setdefault(m[1].strip(), []).append(where)
        if text.count(op) != text.count(cl):
            broken.append({"變數": text.strip()[:80], "次數": 1, "位置": where, "狀態": "❌ 標記唔成對"})
    cols = list(read(a.data).columns) if a.data else None
    low, rows = {c.casefold(): c for c in cols or []}, []
    for v, w in V.items():
        st = "" if cols is None else "可以填寫" if v in cols else f"⚠ 大小寫唔同，資料欄係「{low[v.casefold()]}」" if v.casefold() in low else None
        if st is None:
            near = difflib.get_close_matches(v.casefold(), list(low), 1, .7)
            st = f"❌ 可能拼錯，最似「{low[near[0]]}」" if near else "❌ 資料表冇呢欄"
        rows.append({"變數": v, "次數": len(w), "位置": "; ".join(dict.fromkeys(w))[:300], "狀態": st})
    un = [{"資料欄": c, "狀態": "⚠ 範本冇用到"} for c in cols or [] if c.casefold() not in {v.casefold() for v in V}]
    p = save({"Variables": rows + broken or [{"結果": "搵唔到變數"}], "Unused Columns": un or [{"結果": "冇"}]}, a.out, a.template, "Template_Vars.xlsx")
    print(f"✅ {len(V)} 個變數，{sum(r['狀態'].startswith('❌') for r in rows + broken)} 個有問題" + (f"，{len(un)} 個資料欄冇用到" if cols else "") + f" -> {p}")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='Word 範本變數檢查器')
    ap.add_argument("--template", help='Word 範本檔 (.docx)（必填）')
    ap.add_argument("--data", help='資料表，用嚟對照欄名')
    ap.add_argument("--style", default='{{}}', help='變數標記：{{}}、[]、<<>> 或 «»')
    ap.add_argument("--map", default="", help="欄名對照，例如 Case ID=個案號碼;Status=結果")
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--template', a.template),):
        if not value:
            fail(f"請填寫 {flag}")
    MAP.update(x.split("=", 1) for x in a.map.split(";") if "=" in x)
    run(a)


if __name__ == "__main__":
    main()
