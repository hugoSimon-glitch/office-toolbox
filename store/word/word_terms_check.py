#!/usr/bin/env python3
"""Word 詞彙與公司名稱用字檢查 (covers n300_py_136)

按用字表搵出錯誤簡稱、舊公司名同中英名稱唔一致，輸出段落位置。

Input :
    --folder     Word 檔資料夾 (.docx)（必填）
    --terms      用字表，欄位：Wrong、Correct，可加 Note（必填）
    --pairs      中英名稱表，欄位：English、Chinese（同一段有英文但冇中文會提示）
    --case       分大小寫
    --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
Output:
    Terms_Check.xlsx，列出檔案、段落位置同建議用字；原檔冇改動
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python word_terms_check.py --folder folder --terms terms.xlsx

Dependencies: pandas, openpyxl, python-docx
"""
import argparse
import collections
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
    T, rows, n, bad = read(a.terms, "Wrong,Correct,Note?"), [], 0, []
    flag = 0 if a.case else re.I
    def rx(s):
        return re.compile((r"(?<![A-Za-z0-9])" if s[0].isascii() and s[0].isalnum() else "") + re.escape(s) + (r"(?![A-Za-z0-9])" if s[-1].isascii() and s[-1].isalnum() else ""), flag)
    R = [(rx(txt(r["Wrong"])), txt(r["Correct"]), txt(r["Note"])) for r in T.to_dict("records") if txt(r["Wrong"])]
    P = [(rx(txt(r["English"])), txt(r["English"]), txt(r["Chinese"])) for r in read(a.pairs, "English,Chinese").to_dict("records") if txt(r["English"]) and txt(r["Chinese"])] if a.pairs else []
    def blocks(part, where):
        for i, q in enumerate(part.paragraphs, 1):
            yield f"{where}段落 {i}", q.text
        for i, t in enumerate(part.tables, 1):
            for j, r in enumerate(t.rows, 1):
                for c in dict.fromkeys(r.cells):
                    yield from blocks(c, f"{where}表格 {i} 第 {j} 列 ")
    for f in files(a.folder, ".docx"):
        try:
            d = Document(str(f))
        except Exception as e:
            bad.append(f"{f.name}（{type(e).__name__}）")
            continue
        n += 1
        src = list(blocks(d, ""))
        for s in d.sections:
            src += [*blocks(s.header, "頁首 "), *blocks(s.footer, "頁尾 ")]
        allt = "\n".join(t for _, t in src)
        for where, t in src:
            for r, good, note in R:
                ok = [m.span() for m in rx(good).finditer(t)] if good else []
                for m in r.finditer(t):
                    if m[0] == good or any(x <= m.start() and m.end() <= y for x, y in ok):  # 正確名稱入面包含舊字就唔計
                        continue
                    rows.append({"檔案": f.name, "位置": where, "現有": m[0], "建議": good, "前後文": t[max(m.start() - 15, 0):m.end() + 15].replace("\n", " "), "備註": note})
        for r, en, zh in P:
            if r.search(allt) and zh not in allt:
                rows.append({"檔案": f.name, "位置": "全文", "現有": en, "建議": f"{zh}（{en}）", "前後文": "", "備註": "⚠ 有英文名但全文冇對應中文名"})
    c = collections.Counter((r["現有"], r["建議"]) for r in rows)
    p = save({"Findings": rows or [{"結果": "用字正確"}], "Summary": [{"現有": k[0], "建議": k[1], "次數": v} for k, v in c.most_common()] or [{"結果": "用字正確"}]}, a.out, a.folder, "Terms_Check.xlsx")
    print(f"✅ 檢查 {n} 份文件，發現 {len(rows)} 處 -> {p}" + (f"\n⚠ 讀唔到：{'、'.join(bad)}" if bad else ""))


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='Word 詞彙與公司名稱用字檢查')
    ap.add_argument("--folder", help='Word 檔資料夾 (.docx)（必填）')
    ap.add_argument("--terms", help='用字表，欄位：Wrong、Correct，可加 Note（必填）')
    ap.add_argument("--pairs", help='中英名稱表，欄位：English、Chinese（同一段有英文但冇中文會提示）')
    ap.add_argument("--case", action="store_true", help='分大小寫')
    ap.add_argument("--map", default="", help="欄名對照，例如 Case ID=個案號碼;Status=結果")
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--folder', a.folder), ('--terms', a.terms),):
        if not value:
            fail(f"請填寫 {flag}")
    MAP.update(x.split("=", 1) for x in a.map.split(";") if "=" in x)
    run(a)


if __name__ == "__main__":
    main()
