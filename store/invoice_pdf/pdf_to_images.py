#!/usr/bin/env python3
"""PDF 轉圖片 (PNG / JPG)

輸入：--pdf 一份 PDF（放喺 data_in）；--pages 留空即全部；--dpi 150 一般夠用，列印用 300。
輸出：<檔名>_images 資料夾。

例子
    python pdf_to_images.py --pdf report.pdf --pages 1-3 --dpi 200

套件：已包括喺 requirements.txt。
"""
import argparse
import os
import re
import sys
from pathlib import Path

import pypdfium2
from pypdf import PdfReader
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
    ap = argparse.ArgumentParser(description="Turn PDF pages into pictures")
    ap.add_argument("--pdf", help="來源 PDF 檔名")
    ap.add_argument("--pages", help="頁碼，例如 1-3,5（留空 = 全部）")
    ap.add_argument("--dpi", type=int, default=150, help="解像度 72 至 600")
    ap.add_argument("--format", default="png", help="png 或 jpg")
    ap.add_argument("--out", help="輸出資料夾名稱")
    a = ap.parse_args()
    kind = a.format.lower().replace("jpeg", "jpg")
    if kind not in ("png", "jpg"):
        fail("--format 只可以係 png 或 jpg")
    if not 72 <= a.dpi <= 600:
        fail("--dpi 要喺 72 至 600 之間")
    pages = parse_pages(a.pages, len(open_pdf(a.pdf).pages))
    stem = Path(a.pdf).stem
    folder = new_path(a.pdf, f"{stem}_images", a.out)
    folder.mkdir()
    doc = pypdfium2.PdfDocument(a.pdf)
    for i in pages:
        img = doc[i].render(scale=a.dpi / 72).to_pil().convert("RGB")
        img.save(folder / f"{stem}_p{i + 1:03d}.{kind}", quality=90, dpi=(a.dpi, a.dpi))
    doc.close()
    print(f"✅ 已輸出 {len(pages)} 張 {kind.upper()} 圖片 -> {folder}")


if __name__ == "__main__":
    main()
