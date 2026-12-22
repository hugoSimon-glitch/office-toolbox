#!/usr/bin/env python3
"""按測試編號自動建立證據資料夾 (covers n300_py_031)

讀取個案表，為每個模組、個案同輪次建立資料夾，並放入空白證據說明檔。

Input :
    --cases      個案表，欄位：Case ID，可加 Module、Title（必填）
    --round      輪次（預設 R1）
    --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
Output:
    UAT_Evidence 資料夾：輪次 / 模組 / 個案編號，每個有一份證據說明.txt；重複執行只會補建
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python uat_evidence_folders.py --cases cases.xlsx

Dependencies: pandas, openpyxl
"""
import argparse
import os
import re
import sys
from pathlib import Path

import pandas as pd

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


def run(a):
    d = read(a.cases, "Case ID,Module?,Title?")
    safe = lambda s, other: re.sub(r'[\\/:*?"<>|\x00-\x1f]+', "_", s).strip(" .")[:60] or other
    root = Path(a.out) if a.out else Path(os.environ.get("PYSTORE_DATA_OUT") or Path(a.cases).parent) / "UAT_Evidence"
    new = old = 0
    for r in d.to_dict("records"):
        if not txt(r["Case ID"]):
            continue
        f = root / safe(a.round, "R1") / safe(txt(r["Module"]), "未分類") / safe(txt(r["Case ID"]), "X")
        f.mkdir(parents=True, exist_ok=True)
        note = f / "證據說明.txt"
        if note.exists():
            old += 1
            continue
        note.write_text(f"個案：{txt(r['Case ID'])}　{txt(r['Title'])}\n輪次：{a.round}\n測試員：\n測試日期：\n環境 / 版本：\n結果：\n備註：\n", encoding="utf-8-sig")
        new += 1
    print(f"✅ 新建 {new} 個資料夾，已有 {old} 個冇改動 -> {root}")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='按測試編號自動建立證據資料夾')
    ap.add_argument("--cases", help='個案表，欄位：Case ID，可加 Module、Title（必填）')
    ap.add_argument("--round", default='R1', help='輪次')
    ap.add_argument("--map", default="", help="欄名對照，例如 Case ID=個案號碼;Status=結果")
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--cases', a.cases),):
        if not value:
            fail(f"請填寫 {flag}")
    MAP.update(x.split("=", 1) for x in a.map.split(";") if "=" in x)
    run(a)


if __name__ == "__main__":
    main()
