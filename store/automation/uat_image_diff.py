#!/usr/bin/env python3
"""修改前後畫面截圖差異標示 (covers n300_py_037)

比較同一畫面兩張截圖，圈出有改動位置並計算差異比例，可忽略指定時間區域。

Input :
    --before     修改前截圖檔（必填）
    --after      修改後截圖檔（必填）
    --ignore     忽略區域 左,上,闊,高（多個用 ; 分隔），例如時間位置
    --tolerance  顏色差幾多先當有改動（0 至 255）（預設 20）
Output:
    UAT_Image_Diff.png，左邊係舊圖，右邊係新圖並圈出改動
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python uat_image_diff.py --before before.xlsx --after after.xlsx

Dependencies: openpyxl, Pillow, numpy
"""
import argparse
import os
import sys
from pathlib import Path

from PIL import Image, ImageChops, ImageDraw, ImageOps
import numpy as np

def fail(msg):
    print(f"❌ {msg}")
    sys.exit(1)


def out_path(out, src, name):
    """輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。"""
    base = Path(src or ".")
    p = Path(out) if out else Path(os.environ.get("PYSTORE_DATA_OUT") or (base if base.is_dir() else base.parent)) / name
    p.parent.mkdir(parents=True, exist_ok=True)
    n, first = 2, p
    while p.exists():
        p = first.with_name(f"{first.stem} ({n}){first.suffix}")
        n += 1
    return p


def run(a):
    def load(f):
        try:
            with Image.open(f) as im:
                return ImageOps.exif_transpose(im).convert("RGB")
        except OSError:
            fail(f"讀唔到圖片：{f}")
    x, y = load(a.before), load(a.after)
    W, H = max(x.width, y.width), max(x.height, y.height)
    def pad(im):
        c = Image.new("RGB", (W, H), "white")
        c.paste(im)
        return c
    A, B = pad(x), pad(y)
    d = np.asarray(ImageChops.difference(A, B)).max(axis=2) > int(a.tolerance)
    for z in [z for z in a.ignore.split(";") if z.strip()] if a.ignore else []:
        try:
            l, t, ww, hh = (int(v) for v in z.split(","))
        except ValueError:
            fail(f"忽略區域格式唔啱：{z}，要係 左,上,闊,高")
        d[max(t, 0):t + hh, max(l, 0):l + ww] = False
    S = 16
    cells = {(r, c) for r in range(0, H, S) for c in range(0, W, S) if d[r:r + S, c:c + S].any()}
    boxes, left = [], set(cells)
    while left:
        todo, g = [left.pop()], []
        while todo:
            r, c = todo.pop()
            g.append((r, c))
            near = {(r + i * S, c + j * S) for i in (-1, 0, 1) for j in (-1, 0, 1)} & left
            left -= near
            todo += near
        boxes.append((min(c for _, c in g), min(r for r, _ in g), max(c for _, c in g) + S, max(r for r, _ in g) + S))
    pen = ImageDraw.Draw(B)
    for q in boxes:
        pen.rectangle(q, outline="red", width=3)
    out = Image.new("RGB", (W * 2 + 10, H), "gray")
    out.paste(A, (0, 0))
    out.paste(B, (W + 10, 0))
    p = out_path(a.out, a.after, "UAT_Image_Diff.png")
    out.save(p)
    print(f"✅ 改動 {d.mean() * 100:.2f}% 像素，圈出 {len(boxes)} 個位置 -> {p}" + (f"\n⚠ 兩張圖大小唔同：{x.size} 同 {y.size}" if x.size != y.size else ""))


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='修改前後畫面截圖差異標示')
    ap.add_argument("--before", help='修改前截圖檔（必填）')
    ap.add_argument("--after", help='修改後截圖檔（必填）')
    ap.add_argument("--ignore", help='忽略區域 左,上,闊,高（多個用 ; 分隔），例如時間位置')
    ap.add_argument("--tolerance", default='20', help='顏色差幾多先當有改動（0 至 255）')
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--before', a.before), ('--after', a.after),):
        if not value:
            fail(f"請填寫 {flag}")
    run(a)


if __name__ == "__main__":
    main()
