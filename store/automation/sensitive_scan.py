#!/usr/bin/env python3
"""測試資料敏感內容掃描 (covers n300_py_101)

掃描測試檔入面似電話、電郵、身份證或者戶口號碼嘅內容，只輸出位置同遮蓋值。

Input :
    --folder     要掃描嘅資料夾（xlsx、csv、txt、docx、json、xml、log）（必填）
    --allow      視為測試用嘅電郵網域（預設 example.com;example.org;test.com）
Output:
    Sensitive_Scan.xlsx，只列位置同遮蓋後嘅值，唔會寫出原文
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python sensitive_scan.py --folder folder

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
    import docx
    ok, rows, bad, n = {x.casefold() for x in many(a.allow)}, [], [], 0
    def hkid(s):
        s = re.sub(r"[()\s]", "", s).upper()
        body, last = s[:-1], s[-1]
        v = [36] * (8 - len(body)) + [int(c) if c.isdigit() else ord(c) - 55 for c in body]
        r = (11 - sum(x * w for x, w in zip(v, range(9, 1, -1))) % 11) % 11
        return last == ("A" if r == 10 else str(r))
    def luhn(s):
        q = [int(c) for c in re.sub(r"\D", "", s)][::-1]
        return len(set(q)) > 1 and (sum(q[::2]) + sum(sum(divmod(2 * x, 10)) for x in q[1::2])) % 10 == 0
    RULES = [("香港身份證", re.compile(r"(?<![A-Za-z0-9])[A-Za-z]{1,2}\d{6}\s?\(?[0-9Aa]\)?(?![A-Za-z0-9])"), hkid), ("電郵", re.compile(r"[\w.+-]+@[\w-]+(?:\.[\w-]+)+"), lambda s: s.split("@")[1].casefold() not in ok),
             ("信用卡", re.compile(r"(?<!\d)(?:\d[ -]?){15}\d(?!\d)"), luhn), ("銀行戶口", re.compile(r"(?<![\d-])\d{3}-\d{3,6}-\d{3,9}(?:-\d{1,3})?(?![\d-])"), lambda s: not s.startswith("000")),
             ("香港電話", re.compile(r"(?<![\d.,-])(?:\+?852[ -]?)?[4-9]\d{3}[ -]?\d{4}(?![\d.,-]\d|\d)"), lambda s: True), ("密碼或金鑰", re.compile(r"(?i)\b(?:password|passwd|pwd|secret|api[_-]?key|token)\s*[=:：]\s*\S{4,}"), lambda s: True)]
    def scan(f, where, text):
        taken = []
        for name, rx, test in RULES:
            for m in rx.finditer(text):
                if test(m[0]) and not any(x < m.end() and m.start() < y for x, y in taken):
                    taken.append(m.span())
                    s = m[0].strip()
                    hide = re.split(r"[=:：]", s)[0] + "=***" if name == "密碼或金鑰" else s[:2] + "*" * max(len(s) - 4, 3) + s[-2:]
                    rows.append({"檔案": f.relative_to(a.folder).as_posix(), "位置": where, "類型": name, "遮蓋值": hide})
    for f in files(a.folder, ".xlsx", ".xlsm", ".csv", ".txt", ".docx", ".json", ".xml", ".log"):
        n += 1
        try:
            if f.suffix.lower() in (".xlsx", ".xlsm"):
                wb = load_workbook(f, read_only=True, data_only=True)
                for ws in wb:
                    for row in ws.iter_rows():
                        for c in row:
                            if c.value is not None and not isinstance(c.value, (dt.date, dt.time, bool, float)):
                                scan(f, f"{ws.title}!{c.coordinate}", str(c.value))
                wb.close()
            elif f.suffix.lower() == ".docx":
                doc = docx.Document(str(f))
                for i, q in enumerate(doc.paragraphs, 1):
                    scan(f, f"段落 {i}", q.text)
                for i, t in enumerate(doc.tables, 1):
                    for j, r in enumerate(t.rows, 1):
                        scan(f, f"表格 {i} 第 {j} 列", " | ".join(c.text for c in r.cells))
            else:
                with open(f, encoding="utf-8-sig", errors="replace") as fh:
                    for i, line in enumerate(fh, 1):
                        scan(f, f"第 {i} 行", line)
        except Exception as e:
            bad.append({"檔案": f.name, "問題": f"❌ 讀唔到（{type(e).__name__}）"})
    c = collections.Counter((r["檔案"], r["類型"]) for r in rows)
    e = [{"結果": "冇發現"}]
    p = save({"Findings": rows or e, "Summary": [{"檔案": k[0], "類型": k[1], "數量": v} for k, v in c.most_common()] or e, "Unreadable": bad or e}, a.out, a.folder, "Sensitive_Scan.xlsx")
    print(f"{'✅ 冇發現敏感內容' if not rows else f'⚠ 發現 {len(rows)} 個可疑位置'}，已掃描 {n - len(bad)} 個檔案" + (f"，{len(bad)} 個讀唔到" if bad else "") + f" -> {p}\n只按格式判斷，姓名同地址呢類內容要人手檢查。")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='測試資料敏感內容掃描')
    ap.add_argument("--folder", help='要掃描嘅資料夾（xlsx、csv、txt、docx、json、xml、log）（必填）')
    ap.add_argument("--allow", default='example.com;example.org;test.com', help='視為測試用嘅電郵網域')
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--folder', a.folder),):
        if not value:
            fail(f"請填寫 {flag}")
    run(a)


if __name__ == "__main__":
    main()
