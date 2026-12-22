#!/usr/bin/env python3
"""圖片 / 單據相轉 PDF

輸入：--files 圖片檔名，用 ; 分隔；留空就用整個 --folder（預設 data_in）。支援 JPG、PNG、TIFF、BMP、WEBP。
輸出：Images.pdf，每張圖一頁 A4，橫相會自動用橫向頁。
注意：iPhone 嘅 HEIC 相要先轉成 JPG。

例子
    python images_to_pdf.py --folder receipts --out Receipts_Dec.pdf

套件：已包括喺 requirements.txt。
"""
import argparse
import io
import os
import re
import sys
from pathlib import Path

from PIL import Image, ImageOps, ImageSequence
from pypdf import PdfReader, PdfWriter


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


A4 = (1654, 2339)  # 200 dpi
MARGIN = 60


def a4_page(img):
    img = ImageOps.exif_transpose(img)
    if img.mode in ("RGBA", "LA", "P", "PA"):
        rgba = img.convert("RGBA")
        img = Image.new("RGB", rgba.size, "white")
        img.paste(rgba, mask=rgba.getchannel("A"))
    img = img.convert("RGB")
    size = A4 if img.height >= img.width else A4[::-1]
    img = ImageOps.contain(img, (size[0] - 2 * MARGIN, size[1] - 2 * MARGIN), Image.Resampling.LANCZOS)
    page = Image.new("RGB", size, "white")
    page.paste(img, ((size[0] - img.width) // 2, (size[1] - img.height) // 2))
    return page


def main():
    ap = argparse.ArgumentParser(description="Combine pictures into an A4 PDF")
    ap.add_argument("--files", help="圖片檔名，用 ; 分隔（留空 = 整個資料夾）")
    ap.add_argument("--folder", default="data_in", help="資料夾")
    ap.add_argument("--out", help="輸出名稱")
    a = ap.parse_args()
    files = find_files(a.files, a.folder, (".jpg", ".jpeg", ".png", ".tif", ".tiff", ".bmp", ".webp"))
    writer, bad = PdfWriter(), []
    for f in files:
        try:
            with Image.open(f) as img:
                for frame in ImageSequence.Iterator(img) if f.suffix.lower() in (".tif", ".tiff") else [img]:
                    buf = io.BytesIO()
                    a4_page(frame).save(buf, "PDF", resolution=200, quality=85)
                    writer.append(PdfReader(buf))
        except (OSError, ValueError) as e:
            bad.append(f.name)
            print(f"  ⚠️ 略過 {f.name}：{e}")
    if not writer.pages:
        fail("冇任何圖片可以讀取")
    out = new_path(files[0], "Images.pdf", a.out)
    writer.write(out)
    print(f"✅ 已將 {len(files) - len(bad)} 張圖轉成 {len(writer.pages)} 頁 PDF -> {out}")
    if bad:
        print(f"⚠️ 有 {len(bad)} 張未能加入：{', '.join(bad)}")


if __name__ == "__main__":
    main()
