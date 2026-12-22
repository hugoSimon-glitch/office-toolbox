#!/usr/bin/env python3
"""長路徑與非法檔名檢查 (covers n300_py_122)

掃描資料夾，列出路徑過長、保留字、尾端空格同搬去 SharePoint 可能失敗嘅檔名。

Input :
    --folder     要檢查嘅資料夾（必填）
    --target     將來目的地路徑，例如 SharePoint 文件庫網址（用嚟估計搬去之後嘅長度）
    --max        SharePoint 路徑長度上限（預設 400）
Output:
    Path_Check.xlsx，列出過長、保留字、特殊字元、尾端空格同大小寫重複；唔會改名
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python path_name_check.py --folder folder

Dependencies: pandas, openpyxl
"""
import argparse
import collections
import os
import re
import sys
from pathlib import Path

import pandas as pd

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
    root = Path(a.folder)
    if not root.is_dir():
        fail(f"搵唔到資料夾：{root}")
    RES = {"con", "prn", "aux", "nul", *(f"com{i}" for i in range(10)), *(f"lpt{i}" for i in range(10))}
    rows, seen, n = [], {}, 0
    def lost(e):
        rows.append({"路徑": str(e.filename), "類型": "資料夾", "長度": len(str(e.filename)), "問題": "❌ 冇權限讀取"})
    for base, dirs, names in os.walk(root, onerror=lost):
        for name in dirs + names:
            n += 1
            full, kind = os.path.join(base, name), "資料夾" if name in dirs else "檔案"
            rel = os.path.relpath(full, root).replace("\\", "/")
            L, stem = len((a.target or "").rstrip("/") + "/" + rel) if a.target else len(rel), name.split(".")[0].strip().casefold()
            P = [m for bad, m in ((len(os.path.abspath(full)) >= 260, "⚠ Windows 路徑達 260 字，部分程式開唔到"), (L > int(a.max), f"❌ 搬過去會超過 {a.max} 字（{L}）"), (len(name) > 255, "❌ 名稱超過 255 字"), (stem in RES, "❌ 係 Windows 保留字"),
                                  (name != name.strip() or name.endswith("."), "❌ 頭尾有空格或者以句點結尾"), (re.search(r'["*:<>?/\\|]', name), "❌ 有 SharePoint 唔接受嘅字元"), (re.search(r"[#%]", name), "⚠ 有 # 或 %，舊版 SharePoint 可能唔接受"),
                                  (name.startswith("~$") or name.casefold() in ("desktop.ini", ".lock", "thumbs.db"), "⚠ 暫存或系統檔，唔需要搬"), ("_vti_" in name, "❌ 名稱有 _vti_"), (re.search(r"[\x00-\x1f\u200b-\u200f\ufeff]", name), "❌ 有隱藏字元")) if bad]
            k = (base.casefold(), name.casefold())
            if k in seen:
                P.append(f"❌ 只差大小寫，同「{seen[k]}」會撞名")
            seen[k] = name
            rows += [{"路徑": rel, "類型": kind, "長度": L, "問題": m} for m in P]
    c = collections.Counter(re.sub(r"（.*|「.*?」", "", r["問題"]) for r in rows)
    p = save({"Issues": rows or [{"結果": "冇問題"}], "Summary": [{"問題": k, "數量": v} for k, v in c.most_common()] or [{"結果": "冇問題"}]}, a.out, root, "Path_Check.xlsx", widths=110)
    print(f"✅ 檢查 {n} 個檔案同資料夾，問題 {len(rows)} 項 -> {p}" + ("" if a.target else "\n未填 --target，所以只計資料夾入面嘅路徑長度。"))


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='長路徑與非法檔名檢查')
    ap.add_argument("--folder", help='要檢查嘅資料夾（必填）')
    ap.add_argument("--target", help='將來目的地路徑，例如 SharePoint 文件庫網址（用嚟估計搬去之後嘅長度）')
    ap.add_argument("--max", default='400', help='SharePoint 路徑長度上限')
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--folder', a.folder),):
        if not value:
            fail(f"請填寫 {flag}")
    run(a)


if __name__ == "__main__":
    main()
