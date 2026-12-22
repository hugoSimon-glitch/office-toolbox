#!/usr/bin/env python3
"""兩份 PDF 文字差異比較

輸入：--old 舊版 PDF、--new 新版 PDF（放喺 data_in）。
輸出：PDF_Compare.xlsx：類型、舊頁碼、舊文字、新頁碼、新文字。
注意：只比較文字，圖片、簽名同排版改動唔會顯示。

例子
    python pdf_compare.py --old contract_v1.pdf --new contract_v2.pdf

套件：已包括喺 requirements.txt。
"""
import argparse
import difflib
import os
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


def read_lines(path):
    open_pdf(path)
    with pdfplumber.open(path) as pdf:
        lines = [(i, " ".join(ln.split())) for i, p in enumerate(pdf.pages, 1) for ln in (p.extract_text() or "").splitlines() if ln.strip()]
    if not lines:
        fail(f"{Path(path).name} 冇文字，可能係掃描圖片，未能比較")
    return lines


def main():
    ap = argparse.ArgumentParser(description="Compare the text of two PDFs")
    ap.add_argument("--old", help="舊版 PDF 檔名")
    ap.add_argument("--new", help="新版 PDF 檔名")
    ap.add_argument("--out", help="輸出名稱")
    a = ap.parse_args()
    old, new = read_lines(a.old), read_lines(a.new)
    rows = [["類型", "舊頁", "舊文字", "新頁", "新文字"]]
    names = {"replace": "修改", "delete": "刪除", "insert": "新增"}
    for tag, i1, i2, j1, j2 in difflib.SequenceMatcher(None, [t for _, t in old], [t for _, t in new], autojunk=False).get_opcodes():
        if tag == "equal":
            continue
        for k in range(max(i2 - i1, j2 - j1)):
            o = old[i1 + k] if i1 + k < i2 else (None, "")
            n = new[j1 + k] if j1 + k < j2 else (None, "")
            kind = names[tag] if o[1] and n[1] else ("刪除" if o[1] else "新增")
            rows.append([kind, o[0], o[1], n[0], n[1]])
    if len(rows) == 1:
        print("✅ 兩份 PDF 文字完全一樣（冇比較圖片同排版）")
        return
    wb = Workbook()
    wb.active.title = "差異"
    write_sheet(wb.active, rows)
    out = new_path(a.new, "PDF_Compare.xlsx", a.out)
    wb.save(out)
    count = {k: sum(r[0] == k for r in rows) for k in names.values()}
    print(f"✅ 搵到 {len(rows) - 1} 處差異（{'、'.join(f'{k} {v}' for k, v in count.items())}）-> {out}")


if __name__ == "__main__":
    main()
