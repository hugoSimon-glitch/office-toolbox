#!/usr/bin/env python3
"""PDF 表格 / 文字轉 Excel

輸入：--pdf 一份 PDF（放喺 data_in）；--pages 留空即全部。
輸出：<檔名>.xlsx：「表格清單」、每個表格一張工作表、「全部文字」。
      1,234.50 同 (500.00) 會變數字；單據編號、0 字頭編號會保留文字。
注意：掃描 PDF 只有圖片，冇文字可以抽，程式會話你知邊幾頁。轉完請核對總數。
      銀行月結單請用「銀行月結單 PDF 自動提取交易轉 Excel」。

例子
    python pdf_to_excel.py --pdf invoice.pdf

套件：已包括喺 requirements.txt。
"""
import argparse
import os
import re
import sys
from pathlib import Path

import pdfplumber
from pypdf import PdfReader
from pypdf.errors import PyPdfError
from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter


def fail(msg):
    print(f"❌ {msg}")
    sys.exit(1)


def new_path(src, name, out=None):
    """輸出位置：--out，否則 PYSTORE_DATA_OUT，否則輸入檔隔離。已有同名就加 (2)，絕不覆寫。"""
    p = Path(out) if out else Path(os.environ.get("PYSTORE_DATA_OUT") or Path(src).parent) / name
    p.parent.mkdir(parents=True, exist_ok=True)
    first, n = p, 1
    while p.exists():
        n += 1
        p = first.with_name(f"{first.stem} ({n}){first.suffix}")
    return p


def open_pdf(path):
    if not path or not Path(path).is_file():
        fail(f"搵唔到 PDF：{path or '（未填檔名）'}")
    try:
        reader = PdfReader(path)
        if reader.is_encrypted and not reader.decrypt(""):
            fail(f"{Path(path).name} 有密碼，請先用「PDF 加密 / 解除密碼」解除")
        len(reader.pages)
        return reader
    except (PyPdfError, OSError, ValueError) as e:
        fail(f"無法讀取 {Path(path).name}，檔案可能損壞：{e}")


def parse_pages(spec, total):
    """'1-3,5,8-' -> 由 0 開始嘅頁碼清單；留空即全部。"""
    if not (spec or "").strip():
        return list(range(total))
    pages = []
    for part in re.split(r"[,，、]", spec.replace(" ", "")):
        m = re.fullmatch(r"(\d+)(-(\d*))?", part)
        if not m:
            fail(f"睇唔明頁碼「{part}」，例子：1-3,5,8-")
        first = int(m.group(1))
        last = first if m.group(2) is None else int(m.group(3) or total)
        if not 1 <= first <= last <= total:
            fail(f"頁碼「{part}」超出範圍，呢份 PDF 有 {total} 頁")
        pages += range(first - 1, last)
    return pages


def write_sheet(ws, rows):
    """寫入資料列；'=' 開頭嘅文字唔會變公式。"""
    for r, row in enumerate(rows, 1):
        for c, value in enumerate(row, 1):
            if isinstance(value, str):
                value = ILLEGAL_CHARACTERS_RE.sub("", value)
            cell = ws.cell(r, c, value)
            if isinstance(value, str) and value:
                cell.data_type = "s"
            if r == 1:
                cell.font = Font(bold=True)
    ws.freeze_panes = "A2"
    for i, col in enumerate(ws.columns, 1):
        ws.column_dimensions[get_column_letter(i)].width = min(60, max(len(str(c.value or "")) for c in col) + 4)


def to_number(text):
    """只轉換明顯係金額 / 數量嘅文字，避免改壞編號。"""
    t = (text or "").strip()
    if not re.fullmatch(r"\(?-?(0|[1-9]\d{0,2}(,\d{3})*|[1-9]\d*(?=\.))(\.\d+)?\)?", t) or t.startswith("(") != t.endswith(")"):
        return t
    value = float(t.strip("()").replace(",", ""))
    if t.startswith("("):
        value = -value
    return int(value) if value.is_integer() and "." not in t else value


def main():
    ap = argparse.ArgumentParser(description="PDF tables and text to Excel")
    ap.add_argument("--pdf", help="來源 PDF 檔名")
    ap.add_argument("--pages", help="頁碼，例如 1-3,5（留空 = 全部）")
    ap.add_argument("--out", help="輸出名稱")
    a = ap.parse_args()
    pages = parse_pages(a.pages, len(open_pdf(a.pdf).pages))
    tables, lines, empty = [], [["頁", "文字"]], []
    with pdfplumber.open(a.pdf) as pdf:
        for i in pages:
            page = pdf.pages[i]
            text = page.extract_text() or ""
            if not text.strip():
                empty.append(i + 1)
            lines += [[i + 1, ln] for ln in text.splitlines()]
            for k, table in enumerate(page.extract_tables(), 1):
                tables.append((f"P{i + 1}_T{k}", i + 1, [[to_number((c or "").replace("\n", " ")) for c in row] for row in table]))
            page.close()
    scanned = f"第 {', '.join(map(str, empty))} 頁冇文字，可能係掃描圖片" if empty else ""
    if len(empty) == len(pages):
        fail(f"{scanned}，需要 OCR 先可以轉 Excel")
    wb = Workbook()
    wb.active.title = "表格清單"
    write_sheet(wb.active, [["工作表", "頁", "列數", "欄數"]] + [[n, p, len(t), max(map(len, t))] for n, p, t in tables])
    for name, _, table in tables:
        write_sheet(wb.create_sheet(name), table)
    write_sheet(wb.create_sheet("全部文字"), lines)
    out = new_path(a.pdf, f"{Path(a.pdf).stem}.xlsx", a.out)
    wb.save(out)
    print(f"✅ {len(pages)} 頁抽到 {len(tables)} 個表格、{len(lines) - 1} 行文字 -> {out}")
    if not tables:
        print("⚠️ 冇偵測到有格線嘅表格，內容喺「全部文字」工作表")
    if scanned:
        print(f"⚠️ {scanned}")


if __name__ == "__main__":
    main()
