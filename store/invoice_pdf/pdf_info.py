#!/usr/bin/env python3
"""PDF 資料夾清單（頁數 / 密碼 / 掃描檢查）

輸入：--folder 資料夾（預設 data_in）。
輸出：PDF_List.xlsx：檔名、頁數、KB、狀態、紙張大小、標題。
      「冇文字」即首 3 頁搵唔到文字，多數係掃描檔，要 OCR 先可以搜尋或轉 Excel。

例子
    python pdf_info.py --folder contracts

套件：已包括喺 requirements.txt。
"""
import argparse
import os
import re
import sys
from pathlib import Path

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


def find_files(names, folder, exts):
    """--files 按你寫嘅次序；冇填就用成個資料夾，按檔名排序。"""
    if names:
        bases = [Path(os.environ[k]) for k in ("PYSTORE_DATA_IN", "PYSTORE_DATA_OUT") if os.environ.get(k)] + [Path()]
        files = []
        for name in filter(None, (n.strip() for n in re.split(r"[;；|]", names))):
            hit = next((b / name for b in bases if (b / name).is_file()), None)
            if not hit:
                fail(f"搵唔到檔案：{name}")
            files.append(hit)
    else:
        if not Path(folder).is_dir():
            fail(f"搵唔到資料夾：{folder}")
        files = [p for p in Path(folder).iterdir() if p.suffix.lower() in exts and p.is_file()]
        files.sort(key=lambda p: [int(t) if t.isdigit() else t.lower() for t in re.split(r"(\d+)", p.name)])
    if not files:
        fail(f"冇搵到 {' / '.join(exts)} 檔案")
    return files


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


def main():
    ap = argparse.ArgumentParser(description="List the PDFs in a folder")
    ap.add_argument("--folder", default="data_in", help="資料夾")
    ap.add_argument("--out", help="輸出名稱")
    a = ap.parse_args()
    files = find_files(None, a.folder, (".pdf",))
    rows, total = [["檔名", "頁數", "KB", "狀態", "首頁大小 (mm)", "標題"]], 0
    for f in files:
        row = [f.name, None, round(f.stat().st_size / 1024, 1), "", "", ""]
        try:
            r = PdfReader(f)
            if r.is_encrypted and not r.decrypt(""):
                row[3] = "有密碼"
            else:
                row[1] = len(r.pages)
                total += row[1]
                box = r.pages[0].mediabox
                row[3] = "正常" if any((p.extract_text() or "").strip() for p in r.pages[:3]) else "冇文字（可能係掃描）"
                row[4] = f"{float(box.width) * 25.4 / 72:.0f} x {float(box.height) * 25.4 / 72:.0f}"
                row[5] = str((r.metadata or {}).get("/Title") or "")
        except Exception as e:  # 一份損壞唔應該令成個清單失敗
            row[3] = f"無法讀取：{e}"
        rows.append(row)
        print(f"  {f.name}：{row[1] or '-'} 頁，{row[3]}")
    wb = Workbook()
    wb.active.title = "PDF 清單"
    write_sheet(wb.active, rows)
    out = new_path(files[0], "PDF_List.xlsx", a.out)
    wb.save(out)
    print(f"✅ 共 {len(files)} 份 PDF、{total} 頁 -> {out}")


if __name__ == "__main__":
    main()
