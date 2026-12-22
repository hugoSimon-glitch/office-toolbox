#!/usr/bin/env python3
"""EML 附件批量抽取與分類 (covers n300_py_126)

由 EML 檔抽出附件，按月份同檔案類型另存，遇同名檔會自動加編號。

Input :
    --folder     EML 檔資料夾（必填）
    --types      只抽取呢啲類型，用 ; 分隔，例如 pdf;xlsx（留空全部抽取）
    --inline     連內文圖片一齊抽取
Output:
    Email_Attachments 資料夾：年月 / 檔案類型，另有 Index.xlsx；危險檔案類型會略過
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python eml_extract_attachments.py --folder folder

Dependencies: pandas, openpyxl
"""
import argparse
import hashlib
import os
import re
import sys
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
    import email
    from email import policy
    T, BAD = {x.lower().lstrip(".") for x in many(a.types)}, {"exe", "js", "vbs", "bat", "cmd", "scr", "ps1", "msi", "com", "hta", "jar", "lnk", "wsf"}
    root = out_path(a.out, Path(a.folder).parent, "Email_Attachments")
    root.mkdir(parents=True)
    rows, seen, n = [], {}, 0
    for f in files(a.folder, ".eml"):
        try:
            with open(f, "rb") as fh:
                m = email.message_from_binary_file(fh, policy=policy.default)
            d = m["date"].datetime if m["date"] else None
            parts = [x for x in m.walk() if not x.is_multipart() and (x.get_content_disposition() == "attachment" or (a.inline and x.get_filename()))]
        except Exception as e:
            rows.append({"電郵": f.name, "日期": "", "寄件人": "", "主旨": "", "附件": "", "另存": "", "結果": f"❌ 讀唔到（{type(e).__name__}）"})
            continue
        for x in parts:
            name = re.sub(r'[\\/:*?"<>|\x00-\x1f]+', "_", Path((x.get_filename() or "attachment.bin").replace("\\", "/")).name).strip(" .") or "attachment.bin"
            ext, data = Path(name).suffix.lower().lstrip(".") or "其他", x.get_payload(decode=True) or b""
            row = {"電郵": f.name, "日期": d.strftime("%Y-%m-%d") if d else "", "寄件人": str(m["from"] or ""), "主旨": str(m["subject"] or ""), "附件": name, "另存": "", "結果": ""}
            rows.append(row)
            if ext in BAD:
                row["結果"] = "⚠ 可執行檔，冇抽取"
                continue
            if T and ext not in T:
                row["結果"] = "類型唔符合，略過"
                continue
            h = hashlib.sha256(data).hexdigest()
            q = out_path(root / (d.strftime("%Y-%m") if d else "冇日期") / ext / (Path(name).stem[:100] + Path(name).suffix), None, "")
            q.write_bytes(data)
            n += 1
            row["另存"], row["結果"] = q.relative_to(root).as_posix(), f"⚠ 內容同 {seen[h]} 一樣" if h in seen else "已抽取"
            seen.setdefault(h, q.name)
    save({"Attachments": rows or [{"結果": "冇附件"}]}, root / "Index.xlsx", None, "")
    print(f"✅ 抽出 {n} 個附件 -> {root}\n附件可能有病毒，打開之前請先掃描。")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='EML 附件批量抽取與分類')
    ap.add_argument("--folder", help='EML 檔資料夾（必填）')
    ap.add_argument("--types", help='只抽取呢啲類型，用 ; 分隔，例如 pdf;xlsx（留空全部抽取）')
    ap.add_argument("--inline", action="store_true", help='連內文圖片一齊抽取')
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--folder', a.folder),):
        if not value:
            fail(f"請填寫 {flag}")
    run(a)


if __name__ == "__main__":
    main()
