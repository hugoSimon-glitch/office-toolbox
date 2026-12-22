#!/usr/bin/env python3
"""PDF 壓縮瘦身

輸入：--pdf 一份 PDF（放喺 data_in）；--quality JPG 質素（越低越細）；--max-px 圖片最長邊像素。
輸出：<檔名>_small.pdf；如果壓唔細就唔會輸出。原檔唔會改動。
注意：掃描文件壓縮後請放大檢查細字，重要正本請保留原檔。

例子
    python pdf_compress.py --pdf scans.pdf
    python pdf_compress.py --pdf scans.pdf --quality 45 --max-px 1400

套件：已包括喺 requirements.txt。
"""
import argparse
import io
import os
import sys
from pathlib import Path

from PIL import Image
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


def main():
    ap = argparse.ArgumentParser(description="Make a PDF smaller")
    ap.add_argument("--pdf", help="來源 PDF 檔名")
    ap.add_argument("--quality", type=int, default=60, help="圖片質素 20 至 95")
    ap.add_argument("--max-px", type=int, default=1800, help="圖片最長邊像素")
    ap.add_argument("--out", help="輸出名稱")
    a = ap.parse_args()
    if not 20 <= a.quality <= 95 or a.max_px < 300:
        fail("--quality 要喺 20 至 95 之間，--max-px 最少 300")
    writer = PdfWriter(clone_from=open_pdf(a.pdf))
    seen, changed = set(), 0
    for page in writer.pages:
        for key in page.images.keys():
            try:
                item = page.images[key]
                ref = item.indirect_reference
                if ref is None or ref.idnum in seen:
                    continue
                seen.add(ref.idnum)
                obj = ref.get_object()
                img = item.image
                # 透明圖同黑白線稿轉 JPG 會變壞，保留原狀
                if img is None or img.mode not in ("RGB", "L") or "/SMask" in obj or "/Mask" in obj:
                    continue
                before = len(obj._data)
                img.thumbnail((a.max_px, a.max_px), Image.Resampling.LANCZOS)
                buf = io.BytesIO()
                img.save(buf, "JPEG", quality=a.quality)
                if buf.tell() < before * 0.95:
                    item.replace(img, quality=a.quality)
                    changed += 1
            except (PyPdfError, OSError, ValueError, KeyError, NotImplementedError) as e:
                print(f"  ⚠️ 有一張圖保留原狀：{e}")
        page.compress_content_streams()
    writer.compress_identical_objects()
    buf = io.BytesIO()
    writer.write(buf)
    old, new = Path(a.pdf).stat().st_size, buf.tell()
    if new >= old * 0.98:
        print(f"ℹ️ 呢份 PDF（{old / 1024:,.0f} KB）已經好細，壓縮冇明顯幫助，所以冇輸出檔案")
        return
    out = new_path(a.pdf, f"{Path(a.pdf).stem}_small.pdf", a.out)
    out.write_bytes(buf.getvalue())
    print(f"✅ {old / 1024:,.0f} KB -> {new / 1024:,.0f} KB（細咗 {1 - new / old:.0%}，壓縮咗 {changed} 張圖）-> {out}")


if __name__ == "__main__":
    main()
