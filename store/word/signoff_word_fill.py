#!/usr/bin/env python3
"""UAT 簽收 Word 批量填寫 (covers n300_py_112)

將各部門測試結果、已知問題同範圍填入統一簽收範本，輸出待簽文件。

Input :
    --data       簽收資料表，每列一份文件，欄名對應範本變數（必填）
    --template   Word 範本檔，用 {{欄名}} 做變數（留空就用內置格式）
    --name-col   用邊一欄做檔名（預設 Module）
    --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
Output:
    UAT_Signoff 資料夾，每列一份 docx；簽署人同日期會留空俾人簽
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python signoff_word_fill.py --data data.xlsx

Dependencies: pandas, openpyxl, python-docx
"""
import argparse
import collections
import datetime as dt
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


def show(v):
    """報告用文字：日期只顯示日子。"""
    return f"{v:%Y-%m-%d}" if isinstance(v, (dt.datetime, pd.Timestamp)) and not pd.isna(v) and v == v.normalize() else txt(v)


def add_table(doc, head, rows):
    """喺 Word 加有格線同粗體標題嘅表。"""
    t = doc.add_table(rows=1, cols=len(head))
    t.style = "Table Grid"
    for c, h in zip(t.rows[0].cells, head):
        c.text = ""
        c.paragraphs[0].add_run(str(h)).bold = True
    for r in rows:
        for c, v in zip(t.add_row().cells, r):
            c.text = show(v)
    return t


def run(a):
    d = read(a.data, a.name_col)
    if d.empty:
        fail("資料表冇內容")
    VAR, miss, made = re.compile(r"\{\{\s*(.+?)\s*\}\}"), collections.Counter(), []
    low = {c.casefold(): c for c in d.columns}
    def fill(par, r):
        text = "".join(x.text for x in par.runs)
        if "{{" not in text:
            return
        def one(m):
            c = low.get(m[1].casefold())
            if c is None:
                miss[m[1]] += 1
                return m[0]
            return show(r[c]) or "【待補充】"
        for x in par.runs:  # 變數完整喺一個 run 入面就保留格式
            x.text = VAR.sub(one, x.text)
        if VAR.search("".join(x.text for x in par.runs)) and any(low.get(k.casefold()) for k in VAR.findall("".join(x.text for x in par.runs))):
            new = VAR.sub(one, "".join(x.text for x in par.runs))
            par.runs[0].text = new
            for x in par.runs[1:]:
                x.text = ""
    def every(doc):
        def cells(tables):
            for t in tables:
                for row in t.rows:
                    for c in row.cells:
                        yield from c.paragraphs
                        yield from cells(c.tables)
        yield from doc.paragraphs
        yield from cells(doc.tables)
        for s in doc.sections:
            for z in (s.header, s.footer):
                yield from z.paragraphs
                yield from cells(z.tables)
    def plain(r):
        doc = Document()
        doc.add_heading("UAT 簽收表", 0)
        add_table(doc, ["項目", "內容"], [[c, show(r[c]) or "【待補充】"] for c in d.columns])
        doc.add_paragraph()
        doc.add_paragraph("本部門已按上述範圍完成用戶驗收測試，並知悉所列已知問題。")
        add_table(doc, ["簽收", ""], [["決定（接受 / 有條件接受 / 不接受）", ""], ["簽署人", ""], ["職位", ""], ["簽名", ""], ["日期", ""]])
        return doc
    if a.template and not Path(a.template).is_file():
        fail(f"搵唔到範本：{a.template}")
    root = out_path(a.out, a.data, "UAT_Signoff")
    root.mkdir(parents=True)
    for r in d.to_dict("records"):
        if a.template:
            doc = Document(a.template)
            for q in list(every(doc)):
                fill(q, r)
        else:
            doc = plain(r)
        n = re.sub(r'[\\/:*?"<>|\s]+', "_", txt(r[a.name_col])) or "未命名"
        f = out_path(root / f"{n}_UAT_Signoff.docx", None, "")
        doc.save(f)
        made.append(f)
    print(f"✅ 產生 {len(made)} 份待簽文件 -> {root}")
    if miss:
        print("⚠ 範本有呢啲變數但資料表冇對應欄，已原樣保留：" + "、".join(miss))


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='UAT 簽收 Word 批量填寫')
    ap.add_argument("--data", help='簽收資料表，每列一份文件，欄名對應範本變數（必填）')
    ap.add_argument("--template", help='Word 範本檔，用 {{欄名}} 做變數（留空就用內置格式）')
    ap.add_argument("--name-col", default='Module', help='用邊一欄做檔名')
    ap.add_argument("--map", default="", help="欄名對照，例如 Case ID=個案號碼;Status=結果")
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--data', a.data),):
        if not value:
            fail(f"請填寫 {flag}")
    MAP.update(x.split("=", 1) for x in a.map.split(";") if "=" in x)
    run(a)


if __name__ == "__main__":
    main()
