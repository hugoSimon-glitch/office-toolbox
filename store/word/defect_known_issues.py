#!/usr/bin/env python3
"""已知問題清單自動產生 (covers n300_py_059)

由延後修復缺陷產生 Word 已知問題清單，包括影響、臨時處理方法同計劃修復版本。

Input :
    --defects    缺陷表，欄位：Defect ID、Title、Status、Severity，可加 Impact、Workaround、Target Version、Module、Owner（必填）
    --status     要列入嘅狀態（預設 Deferred;延後;Won't-Fix;On-Hold）
    --release    上線版本名稱
    --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
Output:
    Known_Issues.docx，按嚴重程度排序，未填嘅影響同臨時方法會標示
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python defect_known_issues.py --defects defects.xlsx

Dependencies: pandas, openpyxl, python-docx
"""
import argparse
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


def run(a):
    d = read(a.defects, "Defect ID,Title,Status,Severity,Impact?,Workaround?,Target Version?,Module?,Owner?")
    low = lambda v: re.sub(r"[\s-]+", " ", txt(v)).casefold()
    S, order = {low(x) for x in many(a.status)}, {"critical": 0, "嚴重": 0, "high": 1, "高": 1, "medium": 2, "中": 2, "low": 3, "低": 3}
    R = sorted([r for r in d.to_dict("records") if low(r["Status"]) in S], key=lambda r: order.get(low(r["Severity"]), 9))
    if not R:
        fail("冇缺陷符合指定狀態：" + "、".join(many(a.status)))
    doc, gaps = Document(), 0
    doc.add_heading("已知問題清單", 0)
    doc.add_paragraph(f"版本：{a.release or '【待補充】'}　日期：{dt.date.today()}　問題數：{len(R)}")
    def val(r, c):
        nonlocal gaps
        if not txt(r[c]):
            gaps += 1
        return txt(r[c]) or "【待補充】"
    for r in R:
        doc.add_heading(f"{txt(r['Defect ID'])}　{txt(r['Title'])}", 1)
        t = doc.add_table(rows=0, cols=2)
        t.style = "Table Grid"
        for name, v in (("嚴重程度", txt(r["Severity"])), ("模組", txt(r["Module"])), ("對用戶影響", val(r, "Impact")), ("臨時處理方法", val(r, "Workaround")), ("計劃修復版本", val(r, "Target Version")), ("負責人", txt(r["Owner"]))):
            c = t.add_row().cells
            c[0].text, c[1].text = name, v
    doc.add_paragraph()
    doc.add_paragraph("業務負責人接受簽署：______________　日期：______________")
    p = out_path(a.out, a.defects, "Known_Issues.docx")
    doc.save(p)
    print(f"✅ {len(R)} 個已知問題，{gaps} 項資料待補充 -> {p}")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='已知問題清單自動產生')
    ap.add_argument("--defects", help='缺陷表，欄位：Defect ID、Title、Status、Severity，可加 Impact、Workaround、Target Version、Module、Owner（必填）')
    ap.add_argument("--status", default="Deferred;延後;Won't-Fix;On-Hold", help='要列入嘅狀態')
    ap.add_argument("--release", help='上線版本名稱')
    ap.add_argument("--map", default="", help="欄名對照，例如 Case ID=個案號碼;Status=結果")
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--defects', a.defects),):
        if not value:
            fail(f"請填寫 {flag}")
    MAP.update(x.split("=", 1) for x in a.map.split(";") if "=" in x)
    run(a)


if __name__ == "__main__":
    main()
