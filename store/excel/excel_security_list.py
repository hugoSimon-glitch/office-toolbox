#!/usr/bin/env python3
"""Excel 檔案密碼保護與巨集清單 (covers n300_py_127)

掃描資料夾，列出每個 Excel 是否加密、含巨集、外部連結或者隱藏工作表。

Input :
    --folder     Excel 檔資料夾（必填）
Output:
    Excel_Security.xlsx，列出開檔密碼、工作簿保護、巨集、外部連結、隱藏工作表同資料連線；唔會嘗試解除密碼
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python excel_security_list.py --folder folder

Dependencies: pandas, openpyxl, lxml
"""
import argparse
import os
import re
import sys
import zipfile
from pathlib import Path

import pandas as pd
from lxml import etree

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
    rows = []
    for f in files(a.folder, ".xlsx", ".xlsm", ".xlsb", ".xltx", ".xltm", ".xls", ".xlam"):
        r = {"檔案": f.relative_to(a.folder).as_posix(), "KB": round(f.stat().st_size / 1024, 1), "開檔密碼": "", "結構保護": "", "受保護工作表": 0, "巨集": "", "外部連結": 0, "隱藏工作表": "", "資料連線": "", "結果": ""}
        rows.append(r)
        try:
            head = f.read_bytes()[:8]
        except OSError as e:
            r["結果"] = f"❌ 讀唔到（{type(e).__name__}）"
            continue
        if head == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
            raw = f.read_bytes()
            if "EncryptedPackage".encode("utf-16-le") in raw:
                r["開檔密碼"], r["結果"] = "係", "⚠ 有開檔密碼，其他項目檢查唔到"
            else:
                r["巨集"] = "係" if "_VBA_PROJECT".encode("utf-16-le") in raw else "否"
                r["結果"] = "舊版 xls，只檢查到巨集" + ("" if f.suffix.lower() == ".xls" else "；⚠ 副檔名同內容唔符")
            continue
        try:
            with zipfile.ZipFile(f) as z:
                N = z.namelist()
                ext = [n for n in N if re.fullmatch(r"xl/externalLinks/externalLink\d+\.(xml|bin)", n)]
                r["開檔密碼"], r["巨集"], r["外部連結"] = "否", "係" if any(n.endswith("vbaProject.bin") for n in N) else "否", len(ext)
                r["資料連線"] = "係" if any(n.startswith("xl/connections") for n in N) else "否"
                if "xl/workbook.xml" in N:
                    x = etree.fromstring(z.read("xl/workbook.xml"), etree.XMLParser(resolve_entities=False, no_network=True))
                    r["結構保護"] = "係" if x.find("{*}workbookProtection") is not None else "否"
                    r["隱藏工作表"] = "; ".join(f"{s.get('name')}{'（深度隱藏）' if s.get('state') == 'veryHidden' else ''}" for s in x.iter("{*}sheet") if s.get("state") in ("hidden", "veryHidden"))
                    r["受保護工作表"] = sum(b"<sheetProtection" in z.read(n) for n in N if re.fullmatch(r"xl/worksheets/sheet\d+\.xml", n))
                else:
                    r["結果"] = "xlsb 格式，工作表資料檢查唔到；"
        except (zipfile.BadZipFile, etree.XMLSyntaxError, OSError) as e:
            r["結果"] = f"❌ 檔案損壞或唔係 Excel（{type(e).__name__}）"
            continue
        P = (["有巨集"] if r["巨集"] == "係" else []) + (["有外部連結"] if ext else []) + (["有隱藏工作表"] if r["隱藏工作表"] else []) + (["有資料連線"] if r["資料連線"] == "係" else [])
        r["結果"] += "⚠ " + "、".join(P) if P else "冇發現"
    p = save({"Excel Files": rows}, a.out, a.folder, "Excel_Security.xlsx")
    print(f"✅ 檢查 {len(rows)} 個檔案：有密碼 {sum(r['開檔密碼'] == '係' for r in rows)}、有巨集 {sum(r['巨集'] == '係' for r in rows)}、有外部連結 {sum(bool(r['外部連結']) for r in rows)}、有隱藏工作表 {sum(bool(r['隱藏工作表']) for r in rows)} -> {p}")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='Excel 檔案密碼保護與巨集清單')
    ap.add_argument("--folder", help='Excel 檔資料夾（必填）')
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--folder', a.folder),):
        if not value:
            fail(f"請填寫 {flag}")
    run(a)


if __name__ == "__main__":
    main()
