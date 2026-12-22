#!/usr/bin/env python3
"""資料夾重複檔案搜尋報告 (covers n300_py_121)

按大小同雜湊值搵出內容相同檔案，只列報告同可節省空間，唔會自動刪除。

Input :
    --folder     要搜尋嘅資料夾（必填）
    --min-kb     細過幾多 KB 就唔理（預設 1）
Output:
    Duplicate_Files.xlsx，每組相同內容檔案同可節省空間；唔會刪除任何檔案
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python find_duplicate_files.py --folder folder

Dependencies: pandas, openpyxl
"""
import argparse
import datetime as dt
import hashlib
import os
import re
import sys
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
    S, bad = {}, []
    for f in files(a.folder):
        n = f.stat().st_size
        if n >= float(a.min_kb) * 1024:
            S.setdefault(n, []).append(f)
    def digest(f, limit=None):
        h, left = hashlib.sha256(), limit
        with open(f, "rb") as fh:
            while b := fh.read(1 << 20 if left is None else min(left, 1 << 20)):
                h.update(b)
                if left is not None:
                    left -= len(b)
                    if left <= 0:
                        break
        return h.hexdigest()
    G = {}
    for n, fs in S.items():
        if len(fs) < 2:
            continue
        first = {}
        for f in fs:  # 先比較頭 64 KB，有相同先讀成個檔
            try:
                first.setdefault(digest(f, 65536), []).append(f)
            except OSError as e:
                bad.append(f"{f.name}（{type(e).__name__}）")
        for k in first.values():
            if len(k) > 1:
                for f in k:
                    try:
                        G.setdefault((n, digest(f)), []).append(f)
                    except OSError as e:
                        bad.append(f"{f.name}（{type(e).__name__}）")
    G = sorted((v for v in G.values() if len(v) > 1), key=lambda v: -v[0].stat().st_size * (len(v) - 1))
    rows = [{"組別": i, "檔案": str(f), "KB": round(f.stat().st_size / 1024, 1), "修改時間": f"{dt.datetime.fromtimestamp(f.stat().st_mtime):%Y-%m-%d %H:%M}", "提示": "最舊，可能係原檔" if j == 0 else "內容相同"} for i, v in enumerate(G, 1) for j, f in enumerate(sorted(v, key=lambda x: x.stat().st_mtime))]
    save_mb = sum(v[0].stat().st_size * (len(v) - 1) for v in G) / 1048576
    p = save({"Duplicates": rows or [{"結果": "冇重複檔案"}]}, a.out, a.folder, "Duplicate_Files.xlsx", widths=100)
    print(f"✅ {len(G)} 組重複，可節省約 {save_mb:.1f} MB -> {p}" + (f"\n⚠ {len(bad)} 個檔案讀唔到：{'、'.join(bad[:5])}" if bad else ""))


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='資料夾重複檔案搜尋報告')
    ap.add_argument("--folder", help='要搜尋嘅資料夾（必填）')
    ap.add_argument("--min-kb", default='1', help='細過幾多 KB 就唔理')
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--folder', a.folder),):
        if not value:
            fail(f"請填寫 {flag}")
    run(a)


if __name__ == "__main__":
    main()
