#!/usr/bin/env python3
"""證據包按模組壓縮與目錄產生 (covers n300_py_045)

將證據按模組及輪次壓縮，附目錄清單同檔案數，超出指定大小自動分包。

Input :
    --folder     證據資料夾，第一層子資料夾當作模組（必填）
    --max-mb     每個 ZIP 最多幾多 MB（以原檔大小計）（預設 20）
    --round      輪次（預設 R1）
Output:
    UAT_Evidence_Zip 資料夾，每個模組一個或多個 ZIP，另有 Index.xlsx
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python uat_evidence_zip.py --folder folder

Dependencies: pandas, openpyxl
"""
import argparse
import os
import re
import sys
import zipfile
from pathlib import Path

import pandas as pd

def fail(msg):
    print(f"❌ {msg}")
    sys.exit(1)


def files(folder, *exts, deep=True):
    d = Path(folder or ".")
    if not d.is_dir():
        fail(f"搵唔到資料夾：{folder}")
    hits = sorted(p for p in (d.rglob("*") if deep else d.glob("*")) if p.is_file() and not p.name.startswith("~$")
                  and (not exts or p.suffix.lower() in exts))
    if not hits:
        fail(f"{d} 入面冇{'、'.join(exts)}檔案" if exts else f"{d} 入面冇檔案")
    return hits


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


def save(sheets, out, src, name, widths=60):
    """寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。"""
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    p = out_path(out, src, name)
    red, amber = PatternFill("solid", fgColor="FFC7CE"), PatternFill("solid", fgColor="FFEB9C")
    with pd.ExcelWriter(p, engine="openpyxl", datetime_format="yyyy-mm-dd") as xw:
        for title, df in sheets.items():
            df = df if isinstance(df, pd.DataFrame) else pd.DataFrame(df)
            title = re.sub(r"[\\/*?:\[\]]", "-", title)[:31]
            df = df.map(lambda v: re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", v) if isinstance(v, str) else v)
            df.to_excel(xw, sheet_name=title, index=False)
            ws = xw.sheets[title]
            ws.freeze_panes = "A2"
            for i, col in enumerate(df.columns, 1):
                size = len(str(col))
                for cell in ws[get_column_letter(i)]:
                    v = cell.value
                    if cell.row == 1:
                        cell.font = Font(bold=True)
                        continue
                    if isinstance(v, str):
                        if cell.data_type == "f":
                            cell.data_type = "s"
                        if v.startswith(("❌", "⚠")):
                            cell.fill = red if v.startswith("❌") else amber
                        if "\n" in v:
                            cell.alignment = Alignment(wrap_text=True, vertical="top")
                        size = max(size, max((sum(2 if ord(c) > 255 else 1 for c in line) for line in v.split("\n")), default=0))
                    elif isinstance(v, float):
                        cell.number_format = "#,##0.00"
                        size = max(size, len(f"{v:,.2f}"))
                    elif v is not None:
                        size = max(size, 10)
                ws.column_dimensions[get_column_letter(i)].width = min(max(size + 2, 9), widths)
            if len(df.columns) and len(df):
                ws.auto_filter.ref = ws.dimensions
    return p


def run(a):
    src, lim, G = Path(a.folder), float(a.max_mb) * 1e6, {}
    if lim <= 0:
        fail("--max-mb 要大過 0")
    for f in files(src):
        rel = f.relative_to(src)
        G.setdefault(rel.parts[0] if len(rel.parts) > 1 else "其他", []).append(f)
    root = out_path(a.out, src.parent, "UAT_Evidence_Zip")
    root.mkdir(parents=True)
    rows, zips = [], 0
    for g, fs in sorted(G.items()):
        packs, size = [[]], 0
        for f in fs:
            n = f.stat().st_size
            if packs[-1] and size + n > lim:
                packs.append([])
                size = 0
            packs[-1].append(f)
            size += n
        for i, pack in enumerate(packs, 1):
            z = root / f"{re.sub(r'[^0-9A-Za-z_一-鿿-]+', '_', g)}_{a.round}{f'_{i:02d}of{len(packs):02d}' if len(packs) > 1 else ''}.zip"
            with zipfile.ZipFile(z, "w", zipfile.ZIP_DEFLATED) as zf:
                for f in pack:
                    zf.write(f, f.relative_to(src).as_posix())
            with zipfile.ZipFile(z) as zf:
                if zf.testzip():
                    fail(f"{z.name} 壓縮後檢查失敗")
            zips += 1
            rows += [{"ZIP": z.name, "檔案": f.relative_to(src).as_posix(), "KB": round(f.stat().st_size / 1000, 1), "備註": "⚠ 單一檔案已超過上限" if f.stat().st_size > lim else ""} for f in pack]
    save({"Index": rows}, root / "Index.xlsx", src, "")
    print(f"✅ {len(rows)} 個檔案壓成 {zips} 個 ZIP -> {root}")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='證據包按模組壓縮與目錄產生')
    ap.add_argument("--folder", help='證據資料夾，第一層子資料夾當作模組（必填）')
    ap.add_argument("--max-mb", default='20', help='每個 ZIP 最多幾多 MB（以原檔大小計）')
    ap.add_argument("--round", default='R1', help='輪次')
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--folder', a.folder),):
        if not value:
            fail(f"請填寫 {flag}")
    run(a)


if __name__ == "__main__":
    main()
