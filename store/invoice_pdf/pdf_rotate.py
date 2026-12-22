#!/usr/bin/env python3
"""PDF 旋轉頁面

輸入：--pdf 一份 PDF（放喺 data_in）；--angle 順時針 90、180 或 270；--pages 留空即全部。
輸出：<檔名>_rotated.pdf，原檔唔會改動。

例子
    python pdf_rotate.py --pdf scan.pdf --angle 90 --pages 2,4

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
    ap = argparse.ArgumentParser(description="Rotate PDF pages")
    ap.add_argument("--pdf", help="來源 PDF 檔名")
    ap.add_argument("--angle", type=int, default=90, help="順時針角度：90 / 180 / 270")
    ap.add_argument("--pages", help="頁碼，例如 1-3,5（留空 = 全部）")
    ap.add_argument("--out", help="輸出名稱")
    a = ap.parse_args()
    if a.angle not in (90, 180, 270):
        fail("--angle 只可以係 90、180 或 270")
    reader = open_pdf(a.pdf)
    pages = set(parse_pages(a.pages, len(reader.pages)))
    writer = PdfWriter(clone_from=reader)
    for i in pages:
        writer.pages[i].rotate(a.angle)
    out = new_path(a.pdf, f"{Path(a.pdf).stem}_rotated.pdf", a.out)
    writer.write(out)
    print(f"✅ 已將 {len(pages)} 頁順時針轉 {a.angle} 度 -> {out}")


if __name__ == "__main__":
    main()
