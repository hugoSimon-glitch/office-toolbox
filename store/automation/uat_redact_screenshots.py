#!/usr/bin/env python3
"""截圖敏感區域批量遮蓋 (covers n300_py_036)

按設定座標為截圖加實色遮罩，保留原檔並輸出遮蓋版本，方便交俾外部供應商。

Input :
    --folder     截圖資料夾（必填）
    --boxes      遮蓋區域表，欄位：Left、Top、Width、Height，可加 File（留空代表全部圖片，可用 *）（必填）
    --color      遮蓋顏色（預設 black）
    --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
Output:
    UAT_Redacted 資料夾，輸出全新 PNG，唔保留原圖拍攝資料；原圖冇改動
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python uat_redact_screenshots.py --folder folder --boxes boxes.xlsx

Dependencies: pandas, openpyxl, Pillow
"""
import argparse
import os
import sys
from pathlib import Path

import pandas as pd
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


def num(series):
    """文字數字轉數值，支援 1,234.50、(20.00) 同 20-。"""
    def one(v):
        s = txt(v).replace(",", "").replace("$", "").replace(" ", "")
        if s.startswith("(") and s.endswith(")"):
            s = "-" + s[1:-1]
        elif s.endswith("-"):
            s = "-" + s[:-1]
        try:
            return float(s)
        except ValueError:
            return float("nan")
    return series.map(one).astype(float)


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
    from fnmatch import fnmatch
    b, bad, n, none = read(a.boxes, "Left,Top,Width,Height,File?"), [], 0, []
    for c in ("Left", "Top", "Width", "Height"):
        b[c] = num(b[c])
    if b[["Left", "Top", "Width", "Height"]].isna().any().any() or (b[["Width", "Height"]] <= 0).any().any():
        fail("Left、Top、Width、Height 要全部係數字，闊度同高度要大過 0")
    fs = files(a.folder, ".png", ".jpg", ".jpeg", ".bmp")
    root = out_path(a.out, Path(a.folder).parent, "UAT_Redacted")
    root.mkdir(parents=True)
    for f in fs:
        rel = f.relative_to(a.folder)
        try:
            with Image.open(f) as im:
                im = ImageOps.exif_transpose(im).convert("RGB")
        except OSError:
            bad.append(str(rel))
            continue
        k, pen = 0, ImageDraw.Draw(im)
        for r in b.to_dict("records"):
            if not txt(r["File"]) or fnmatch(f.name.lower(), txt(r["File"]).lower()):
                x1, y1, x2, y2 = r["Left"], r["Top"], r["Left"] + r["Width"] - 1, r["Top"] + r["Height"] - 1
                if x1 < im.width and y1 < im.height and x2 >= 0 and y2 >= 0:
                    pen.rectangle((x1, y1, x2, y2), fill=a.color)
                    k += 1
        if not k:
            none.append(str(rel))
            continue
        q = root / rel.parent / (rel.name + ".png" if rel.suffix.lower() != ".png" else rel.name)
        q.parent.mkdir(parents=True, exist_ok=True)
        clean = Image.new("RGB", im.size)
        clean.paste(im)
        clean.save(q)
        n += 1
    print(f"✅ 已遮蓋 {n} 張 -> {root}")
    if none:
        print(f"⚠ {len(none)} 張冇套用到任何遮蓋，所以冇輸出：{'、'.join(none[:10])}")
    if bad:
        print(f"❌ {len(bad)} 張讀唔到：{'、'.join(bad[:10])}")
    print("交俾外部之前，請逐張打開檢查。")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='截圖敏感區域批量遮蓋')
    ap.add_argument("--folder", help='截圖資料夾（必填）')
    ap.add_argument("--boxes", help='遮蓋區域表，欄位：Left、Top、Width、Height，可加 File（留空代表全部圖片，可用 *）（必填）')
    ap.add_argument("--color", default='black', help='遮蓋顏色')
    ap.add_argument("--map", default="", help="欄名對照，例如 Case ID=個案號碼;Status=結果")
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--folder', a.folder), ('--boxes', a.boxes),):
        if not value:
            fail(f"請填寫 {flag}")
    MAP.update(x.split("=", 1) for x in a.map.split(";") if "=" in x)
    run(a)


if __name__ == "__main__":
    main()
