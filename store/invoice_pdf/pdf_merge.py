#!/usr/bin/env python3
"""PDF 合併（多份變一份）

輸入：--files 按次序列出檔名，用 ; 分隔；留空就合併整個 --folder（預設 data_in）。
輸出：PDF_Merged.pdf，每份原檔都有書籤。

例子
    python pdf_merge.py --files "cover.pdf;report.pdf;appendix.pdf"
    python pdf_merge.py --folder receipts --out Receipts_Dec.pdf

套件：已包括喺 requirements.txt。
"""
import argparse
import os
import re
import sys
from pathlib import Path

from pypdf import PdfReader, PdfWriter
from pypdf.errors import PyPdfError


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


def main():
    ap = argparse.ArgumentParser(description="Merge PDF files")
    ap.add_argument("--files", help="要合併嘅檔名，用 ; 分隔（留空 = 整個資料夾）")
    ap.add_argument("--folder", default="data_in", help="資料夾")
    ap.add_argument("--out", help="輸出名稱")
    a = ap.parse_args()
    files = find_files(a.files, a.folder, (".pdf",))
    if len(files) < 2:
        fail("最少要有 2 份 PDF 先可以合併")
    writer = PdfWriter()
    for f in files:
        reader = open_pdf(f)
        writer.append(reader, outline_item=f.stem)
        print(f"  {f.name}：{len(reader.pages)} 頁")
    out = new_path(files[0], "PDF_Merged.pdf", a.out)
    writer.write(out)
    print(f"✅ 已合併 {len(files)} 份，共 {len(writer.pages)} 頁 -> {out}")


if __name__ == "__main__":
    main()
