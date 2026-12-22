#!/usr/bin/env python3
"""簽收文件齊備檢查 (covers n300_py_111)

按模組檢查簽收檔、版本、日期同簽署人欄位，列出仍欠文件嘅部門。

Input :
    --modules    模組表，欄位：Module，可加 Department、Version（預期版本）（必填）
    --folder     簽收文件資料夾（docx / pdf），檔名要包括模組名稱（必填）
    --signer     簽署人欄位名稱（預設 簽署人;簽名;Signed-by;Signature）
    --date       日期欄位名稱（預設 日期;Date）
    --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
Output:
    Signoff_Check.xlsx，列出欠文件、版本唔啱同未簽部分；掃描 PDF 只能檢查檔名
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python signoff_docs_check.py --modules modules.xlsx --folder folder

Dependencies: pandas, openpyxl, python-docx, pypdf
"""
import argparse
import os
import re
import sys
from pathlib import Path

import pandas as pd
from docx import Document
from pypdf import PdfReader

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
    m, fs = read(a.modules, "Module,Department?,Version?"), files(a.folder, ".docx", ".pdf")
    names, dates = ([x.replace("-", " ") for x in many(v)] for v in (a.signer, a.date))
    def body(f):
        try:
            if f.suffix.lower() == ".pdf":
                return "\n".join(g.extract_text() or "" for g in PdfReader(f).pages), None
            doc = Document(str(f))
            cells = [[c.text.strip() for c in r.cells] for t in doc.tables for r in t.rows]
            return "\n".join([q.text for q in doc.paragraphs] + ["\t".join(r) for r in cells]), cells
        except Exception:
            return None, None
    def filled(text, cells, labels):
        for r in cells or []:
            for i, c in enumerate(r[:-1]):
                if any(x.casefold() in c.casefold() for x in labels) and len(c) < 30 and re.sub(r"[_\s\-【】:：]", "", r[i + 1]) and "待" not in r[i + 1]:
                    return True
        for x in labels:
            for g in re.finditer(rf"{re.escape(x)}[^:：\n]{{0,10}}[:：][ \t]*([^\n\t]*)", text, re.I):
                v = re.split(r"[　]{1}|\s{2,}", g[1].strip())[0]
                if re.sub(r"[_\s\-.．…【】/]", "", v) and "待" not in v:
                    return True
        return False
    rows, used = [], set()
    for r in m.to_dict("records"):
        n, v = txt(r["Module"]), txt(r["Version"])
        rx = re.compile(rf"(?<![A-Za-z0-9]){re.escape(n)}(?![A-Za-z0-9])", re.I)
        hit = [f for f in fs if n and rx.search(re.sub(r"[_\-.]", " ", f.stem) if not re.search(r"[_\-.]", n) else f.stem)]
        used |= set(hit)
        if not hit:
            rows.append({"Department": txt(r["Department"]), "Module": n, "文件": "", "結果": "❌ 欠簽收文件"})
        for f in hit:
            text, cells = body(f)
            if text is None:
                P = ["❌ 檔案讀唔到"]
            elif not text.strip():
                P = ["⚠ 掃描檔冇文字，要人手檢查簽名"]
            else:
                P = ([f"❌ 搵唔到版本 {v}"] if v and v.casefold() not in (text + f.stem).casefold() else []) + ([] if filled(text, cells, names) else ["❌ 簽署人未填"]) + ([] if filled(text, cells, dates) else ["❌ 日期未填"])
            rows.append({"Department": txt(r["Department"]), "Module": n, "文件": f.name, "結果": "；".join(P) or "齊備"})
    rows += [{"Department": "", "Module": "", "文件": f.name, "結果": "⚠ 對唔到任何模組"} for f in fs if f not in used]
    p = save({"Signoff": rows}, a.out, a.modules, "Signoff_Check.xlsx")
    ok = sum(r["結果"] == "齊備" for r in rows)
    print(f"✅ {len(m)} 個模組：文件齊備 {ok} 份，要跟進 {len(rows) - ok} 項 -> {p}")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='簽收文件齊備檢查')
    ap.add_argument("--modules", help='模組表，欄位：Module，可加 Department、Version（預期版本）（必填）')
    ap.add_argument("--folder", help='簽收文件資料夾（docx / pdf），檔名要包括模組名稱（必填）')
    ap.add_argument("--signer", default='簽署人;簽名;Signed-by;Signature', help='簽署人欄位名稱')
    ap.add_argument("--date", default='日期;Date', help='日期欄位名稱')
    ap.add_argument("--map", default="", help="欄名對照，例如 Case ID=個案號碼;Status=結果")
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--modules', a.modules), ('--folder', a.folder),):
        if not value:
            fail(f"請填寫 {flag}")
    MAP.update(x.split("=", 1) for x in a.map.split(";") if "=" in x)
    run(a)


if __name__ == "__main__":
    main()
