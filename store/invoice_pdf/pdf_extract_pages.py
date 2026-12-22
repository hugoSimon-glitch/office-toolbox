#!/usr/bin/env python3
"""PDF 抽頁 / 刪頁 / 每 N 頁拆分

輸入：--pdf 一份 PDF（放喺 data_in）。
      --pages 頁碼，例如 1-3,5,8-（8- 即第 8 頁至最後），次序可以自訂。
      --remove 刪走嗰啲頁，保留其餘。
      --every N 唔理 --pages，每 N 頁拆成一份。
輸出：<檔名>_pages.pdf，或者 <檔名>_split 資料夾。原檔唔會改動。

例子
    python pdf_extract_pages.py --pdf report.pdf --pages 1-3,8-
    python pdf_extract_pages.py --pdf report.pdf --pages 2 --remove
    python pdf_extract_pages.py --pdf scans.pdf --every 2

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


def main():
    ap = argparse.ArgumentParser(description="Extract, remove or split PDF pages")
    ap.add_argument("--pdf", help="來源 PDF 檔名")
    ap.add_argument("--pages", help="頁碼，例如 1-3,5,8-")
    ap.add_argument("--remove", action="store_true", help="刪走以上頁碼，保留其餘")
    ap.add_argument("--every", type=int, help="每 N 頁拆成一份")
    ap.add_argument("--out", help="輸出名稱")
    a = ap.parse_args()
    reader = open_pdf(a.pdf)
    total, stem = len(reader.pages), Path(a.pdf).stem
    if a.every is not None:
        if a.every < 1:
            fail("--every 要係 1 或以上")
        folder = new_path(a.pdf, f"{stem}_split", a.out)
        folder.mkdir()
        starts = range(0, total, a.every)
        for s in starts:
            writer = PdfWriter()
            e = min(s + a.every, total)
            for i in range(s, e):
                writer.add_page(reader.pages[i])
            writer.write(folder / f"{stem}_p{s + 1:03d}-{e:03d}.pdf")
        print(f"✅ {total} 頁已拆成 {len(starts)} 份 -> {folder}")
        return
    if not (a.pages or "").strip():
        fail("請填 --pages（例如 1-3,5）或者 --every")
    pages = parse_pages(a.pages, total)
    if a.remove:
        pages = [i for i in range(total) if i not in set(pages)]
        if not pages:
            fail("所有頁都會被刪走，冇嘢可以輸出")
    writer = PdfWriter()
    for i in pages:
        writer.add_page(reader.pages[i])
    out = new_path(a.pdf, f"{stem}_pages.pdf", a.out)
    writer.write(out)
    print(f"✅ 由 {total} 頁輸出 {len(pages)} 頁 -> {out}")


if __name__ == "__main__":
    main()
