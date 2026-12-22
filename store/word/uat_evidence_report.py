#!/usr/bin/env python3
"""截圖證據自動編成 Word 報告 (covers n300_py_033)

將每個個案資料夾嘅截圖按步驟排入 Word，加個案編號、測試員、結果同圖片標題。

Input :
    --folder     證據資料夾，每個個案一個子資料夾（必填）
    --cases      個案表，欄位：Case ID，可加 Title、Tester、Result、Actual、Expected
    --title      報告標題（預設 UAT-測試證據報告）
    --width      圖片闊度（厘米）（預設 15）
    --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
Output:
    UAT_Evidence.docx，每個個案一節，圖片按檔名次序
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python uat_evidence_report.py --folder folder

Dependencies: pandas, openpyxl, python-docx, Pillow
"""
import argparse
import datetime as dt
import io
import os
import re
import sys
from pathlib import Path

import pandas as pd
from docx import Document
from PIL import Image, ImageChops, ImageDraw, ImageOps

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


def files(folder, *exts, deep=True):
    d = Path(folder or ".")
    if not d.is_dir():
        fail(f"搵唔到資料夾：{folder}")
    hits = sorted(p for p in (d.rglob("*") if deep else d.glob("*")) if p.is_file() and not p.name.startswith("~$")
                  and (not exts or p.suffix.lower() in exts))
    if not hits:
        fail(f"{d} 入面冇{'、'.join(exts)}檔案" if exts else f"{d} 入面冇檔案")
    return hits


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
    from docx.shared import Cm
    info = {txt(r["Case ID"]).casefold(): r for r in read(a.cases, "Case ID,Title?,Tester?,Result?,Actual?,Expected?").to_dict("records")} if a.cases else {}
    groups = {}
    for f in files(a.folder, ".png", ".jpg", ".jpeg", ".bmp"):
        groups.setdefault(f.parent, []).append(f)
    nat = lambda f: [int(t) if t.isdigit() else t.lower() for t in re.split(r"(\d+)", f.name)]
    doc, n, bad = Document(), 0, []
    for s in doc.sections:
        s.left_margin = s.right_margin = Cm(2)
    doc.add_heading(a.title.replace("-", " "), 0)
    doc.add_paragraph(f"產生日期：{dt.date.today()}　個案數：{len(groups)}")
    for k, (g, shots) in enumerate(sorted(groups.items(), key=lambda z: str(z[0]))):
        r = info.get(g.name.casefold(), {})
        if k:
            doc.add_page_break()
        doc.add_heading(f"{g.name}　{txt(r.get('Title'))}".strip(), 1)
        if r:
            t = doc.add_table(rows=0, cols=2)
            t.style = "Table Grid"
            for name, c in (("測試員", "Tester"), ("結果", "Result"), ("預期結果", "Expected"), ("實際結果", "Actual")):
                cells = t.add_row().cells
                cells[0].text, cells[1].text = name, txt(r[c])
        elif info:
            doc.add_paragraph("⚠ 個案表搵唔到呢個編號")
        for i, f in enumerate(sorted(shots, key=nat), 1):
            try:
                with Image.open(f) as im:
                    im = ImageOps.exif_transpose(im).convert("RGB")
                    im.thumbnail((1800, 1800))
                    buf = io.BytesIO()
                    im.save(buf, "PNG")
                    h = float(a.width) * im.height / im.width
                buf.seek(0)
                doc.add_picture(buf, **({"height": Cm(20)} if h > 20 else {"width": Cm(float(a.width))}))
                doc.add_paragraph(f"圖 {i}：{f.name}", style="Caption")
                n += 1
            except OSError:
                bad.append(f.name)
                doc.add_paragraph(f"⚠ 圖片讀取失敗：{f.name}")
    p = out_path(a.out, a.folder, "UAT_Evidence.docx")
    doc.save(p)
    print(f"✅ {len(groups)} 個個案、{n} 張圖片 -> {p}" + (f"\n⚠ {len(bad)} 張讀唔到：{'、'.join(bad[:10])}" if bad else ""))


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='截圖證據自動編成 Word 報告')
    ap.add_argument("--folder", help='證據資料夾，每個個案一個子資料夾（必填）')
    ap.add_argument("--cases", help='個案表，欄位：Case ID，可加 Title、Tester、Result、Actual、Expected')
    ap.add_argument("--title", default='UAT-測試證據報告', help='報告標題')
    ap.add_argument("--width", default='15', help='圖片闊度（厘米）')
    ap.add_argument("--map", default="", help="欄名對照，例如 Case ID=個案號碼;Status=結果")
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--folder', a.folder),):
        if not value:
            fail(f"請填寫 {flag}")
    MAP.update(x.split("=", 1) for x in a.map.split(";") if "=" in x)
    run(a)


if __name__ == "__main__":
    main()
