#!/usr/bin/env python3
"""PDF 加浮水印 / 頁碼

輸入：--pdf 一份 PDF（放喺 data_in）。
      --text 浮水印文字，支援中文；--page-numbers 頁尾加「1 / 12」。兩樣可以一齊用。
輸出：<檔名>_stamped.pdf，原檔唔會改動。
注意：浮水印只係提示，有 PDF 編輯軟件嘅人可以移除。

例子
    python pdf_stamp.py --pdf report.pdf --text 機密
    python pdf_stamp.py --pdf report.pdf --page-numbers

套件：已包括喺 requirements.txt。
"""
import argparse
import io
import os
import sys
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont
from pypdf import PdfReader, PdfWriter, Transformation
from pypdf.errors import PyPdfError
from pypdf.generic import DecodedStreamObject, DictionaryObject, NameObject, NumberObject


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


FONTS = ("msjhbd.ttc", "msjh.ttc", "mingliu.ttc", "msyh.ttc", "simsun.ttc", "NotoSansCJK-Regular.ttc", "PingFang.ttc")


def text_mask(text, opacity):
    """斜放文字嘅透明度圖；用圖片先可以支援中文字。"""
    font = None
    for name in FONTS:
        try:
            font = ImageFont.truetype(name, 160)
            break
        except OSError:
            continue
    if font is None:
        if not text.isascii():
            fail("呢部電腦冇中文字型，請改用英文浮水印")
        font = ImageFont.load_default(160)
    left, top, right, bottom = font.getbbox(text)
    img = Image.new("L", (right - left + 20, bottom - top + 20), 0)
    ImageDraw.Draw(img).text((10 - left, 10 - top), text, font=font, fill=round(255 * opacity))
    img = img.rotate(45, expand=True, resample=Image.Resampling.BICUBIC)
    return img.crop(img.getbbox())


def image_object(width, height, space, data):
    obj = DecodedStreamObject()
    obj.set_data(data)
    obj.update({
        NameObject("/Type"): NameObject("/XObject"), NameObject("/Subtype"): NameObject("/Image"),
        NameObject("/Width"): NumberObject(width), NameObject("/Height"): NumberObject(height),
        NameObject("/ColorSpace"): NameObject(space), NameObject("/BitsPerComponent"): NumberObject(8),
    })
    return obj


def overlay(width, height, mask, label):
    """同頁面一樣大嘅透明頁，只有浮水印同頁碼。"""
    w = PdfWriter()
    page = w.add_blank_page(width, height)
    ops, resources = [], DictionaryObject()
    if mask:
        scale = min(width * 0.8 / mask.width, height * 0.8 / mask.height)
        iw, ih = mask.width * scale, mask.height * scale
        colour = image_object(1, 1, "/DeviceRGB", bytes((90, 90, 90)))
        smask = image_object(mask.width, mask.height, "/DeviceGray", mask.tobytes()).flate_encode()
        colour[NameObject("/SMask")] = w._add_object(smask)
        resources[NameObject("/XObject")] = DictionaryObject({NameObject("/Wm"): w._add_object(colour)})
        ops.append(f"q {iw:.2f} 0 0 {ih:.2f} {(width - iw) / 2:.2f} {(height - ih) / 2:.2f} cm /Wm Do Q")
    if label:
        resources[NameObject("/Font")] = DictionaryObject({NameObject("/F1"): DictionaryObject({
            NameObject("/Type"): NameObject("/Font"), NameObject("/Subtype"): NameObject("/Type1"), NameObject("/BaseFont"): NameObject("/Helvetica")})})
        ops.append(f"q 0.25 g BT /F1 9 Tf {width / 2 - len(label) * 2.2:.2f} 20 Td ({label}) Tj ET Q")
    content = DecodedStreamObject()
    content.set_data("\n".join(ops).encode("ascii"))
    page[NameObject("/Resources")] = resources
    page[NameObject("/Contents")] = w._add_object(content)
    buf = io.BytesIO()
    w.write(buf)
    return PdfReader(buf).pages[0]


def main():
    ap = argparse.ArgumentParser(description="Add a watermark and page numbers")
    ap.add_argument("--pdf", help="來源 PDF 檔名")
    ap.add_argument("--text", help="浮水印文字，例如 機密 / DRAFT")
    ap.add_argument("--opacity", type=float, default=0.2, help="浮水印深淺 0.05 至 1")
    ap.add_argument("--page-numbers", action="store_true", help="頁尾加頁碼")
    ap.add_argument("--out", help="輸出名稱")
    a = ap.parse_args()
    text = (a.text or "").strip()
    if not text and not a.page_numbers:
        fail("請填 --text 浮水印文字，或者啟用 --page-numbers")
    if not 0.05 <= a.opacity <= 1:
        fail("--opacity 要喺 0.05 至 1 之間")
    writer = PdfWriter(clone_from=open_pdf(a.pdf))
    mask = text_mask(text, a.opacity) if text else None
    total = len(writer.pages)
    for n, page in enumerate(writer.pages, 1):
        if page.rotation:
            page.transfer_rotation_to_content()
        box = page.cropbox
        layer = overlay(float(box.width), float(box.height), mask, f"{n} / {total}" if a.page_numbers else "")
        page.merge_transformed_page(layer, Transformation().translate(float(box.left), float(box.bottom)))
    writer.compress_identical_objects()
    out = new_path(a.pdf, f"{Path(a.pdf).stem}_stamped.pdf", a.out)
    writer.write(out)
    done = " + ".join(filter(None, (f"浮水印「{text}」" if text else "", "頁碼" if a.page_numbers else "")))
    print(f"✅ 已為 {total} 頁加上{done} -> {out}")


if __name__ == "__main__":
    main()
