#!/usr/bin/env python3
"""用戶故事轉 Given-When-Then 格式 (covers n300_py_013)

將用戶故事表轉成 Given-When-Then 段落，輸出 Word 初稿俾業務用戶審閱。

Input :
    --stories    用戶故事表，欄位：ID、Role、Action、Benefit，可加 Criteria（每行一條驗收條件）（必填）
    --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
Output:
    UAT_GWT.docx，每個故事有 Given / When / Then 初稿
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python uat_story_to_gwt.py --stories stories.xlsx

Dependencies: pandas, openpyxl, python-docx
"""
import argparse
import os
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


def run(a):
    d = read(a.stories, "ID,Role,Action,Benefit?,Criteria?")
    doc = Document()
    doc.add_heading("UAT 驗收情景初稿", 0)
    doc.add_paragraph("由用戶故事表自動整理，待業務用戶確認。【待補充】部分需要人手填寫。")
    n = 0
    for r in d.to_dict("records"):
        role, act, why = txt(r["Role"]) or "【待補充：角色】", txt(r["Action"]) or "【待補充：操作】", txt(r["Benefit"])
        doc.add_heading(f"{txt(r['ID'])}　{act}", 1)
        doc.add_paragraph(f"作為{role}，我想{act}" + (f"，以便{why}。" if why else "。"))
        for i, c in enumerate([x.strip() for x in txt(r["Criteria"]).split("\n") if x.strip()] or [""], 1):
            n += 1
            doc.add_heading(f"情景 {i}", 2)
            for k, v in (("Given（前提）", f"{role}已登入，並具備所需權限同資料"), ("When（當）", f"{role}{act}"), ("Then（結果）", c or "【待補充：可以客觀檢查嘅結果】")):
                q = doc.add_paragraph()
                q.add_run(k + "：").bold = True
                q.add_run(v)
        doc.add_paragraph("業務用戶確認：______________　日期：______________")
    p = out_path(a.out, a.stories, "UAT_GWT.docx")
    doc.save(p)
    print(f"✅ {len(d)} 個故事轉成 {n} 個情景 -> {p}")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='用戶故事轉 Given-When-Then 格式')
    ap.add_argument("--stories", help='用戶故事表，欄位：ID、Role、Action、Benefit，可加 Criteria（每行一條驗收條件）（必填）')
    ap.add_argument("--map", default="", help="欄名對照，例如 Case ID=個案號碼;Status=結果")
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--stories', a.stories),):
        if not value:
            fail(f"請填寫 {flag}")
    MAP.update(x.split("=", 1) for x in a.map.split(";") if "=" in x)
    run(a)


if __name__ == "__main__":
    main()
