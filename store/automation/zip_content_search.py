#!/usr/bin/env python3
"""ZIP 檔內容清單與批量搜尋 (covers n300_py_124)

唔解壓就列出多個 ZIP 入面嘅檔名、大小同日期，並可按關鍵字搜尋。

Input :
    --folder     ZIP 檔資料夾（必填）
    --word       檔名關鍵字，多個用 ; 分隔，可以用 *
    --content    內容關鍵字（只搜尋文字檔，例如 csv、txt、xml）
Output:
    ZIP_Contents.xlsx，唔會解壓到硬碟
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python zip_content_search.py --folder folder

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


def txt(v):
    """儲存格轉文字：空白變空字串，1.0 變 1。"""
    if v is None or (not isinstance(v, (list, tuple, dict)) and pd.isna(v)):
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()


def many(v):
    """將 A;B,C 或者換行分隔文字拆成清單。"""
    return [x.strip() for x in re.split(r"[;,、，；\n]+", txt(v)) if x.strip()]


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
    from fnmatch import fnmatch
    W = [x.casefold() for x in many(a.word)]
    rows, bad, total = [], [], 0
    def text_hit(z, i):
        if not a.content:
            return ""
        if i.flag_bits & 1:
            return "⚠ 有密碼，冇搜尋內容"
        if Path(i.filename).suffix.lower() not in (".csv", ".txt", ".xml", ".json", ".log", ".htm", ".html", ".md", ".sql"):
            return ""
        if i.file_size > 50_000_000:
            return "⚠ 太大，冇搜尋內容"
        b = z.read(i)
        for enc in ("utf-8-sig", "cp950", "gb18030"):
            try:
                t = b.decode(enc)
                break
            except UnicodeDecodeError:
                t = b.decode("utf-8", "replace")
        k = next((n for n, line in enumerate(t.splitlines(), 1) if a.content.casefold() in line.casefold()), None)
        return f"第 {k} 行有關鍵字" if k else ""
    for f in files(a.folder, ".zip"):
        try:
            with zipfile.ZipFile(f) as z:
                for i in z.infolist():
                    if i.is_dir():
                        continue
                    total += 1
                    name = i.filename
                    if not i.flag_bits & 0x800:  # 舊 ZIP 冇標明編碼，試返中文
                        try:
                            name = name.encode("cp437").decode("cp950")
                        except (UnicodeEncodeError, UnicodeDecodeError):
                            pass
                    nm = any(fnmatch(name.casefold(), x) if "*" in x else x in name.casefold() for x in W)
                    try:
                        c = text_hit(z, i)
                    except Exception as e:
                        c = f"❌ 讀取失敗（{type(e).__name__}）"
                    if (W or a.content) and not nm and not c:
                        continue
                    rows.append({"ZIP": f.relative_to(a.folder).as_posix(), "檔案": name, "KB": round(i.file_size / 1024, 1), "日期": "%04d-%02d-%02d %02d:%02d" % i.date_time[:5], "有密碼": "係" if i.flag_bits & 1 else "", "檔名符合": "係" if nm else "", "內容": c})
        except (zipfile.BadZipFile, OSError) as e:
            bad.append({"ZIP": f.name, "問題": f"❌ 打唔開（{type(e).__name__}）"})
    p = save({"Files": rows or [{"結果": "冇符合項目"}], **({"Unreadable": bad} if bad else {})}, a.out, a.folder, "ZIP_Contents.xlsx", widths=90)
    print(f"✅ ZIP 入面共 {total} 個檔案，列出 {len(rows)} 個" + (f"；{len(bad)} 個 ZIP 打唔開" if bad else "") + f" -> {p}")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='ZIP 檔內容清單與批量搜尋')
    ap.add_argument("--folder", help='ZIP 檔資料夾（必填）')
    ap.add_argument("--word", help='檔名關鍵字，多個用 ; 分隔，可以用 *')
    ap.add_argument("--content", help='內容關鍵字（只搜尋文字檔，例如 csv、txt、xml）')
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--folder', a.folder),):
        if not value:
            fail(f"請填寫 {flag}")
    run(a)


if __name__ == "__main__":
    main()
