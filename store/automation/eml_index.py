#!/usr/bin/env python3
"""電郵 EML 檔批量整理成清單 (covers n300_py_125)

讀取另存嘅 EML 檔，抽取日期、寄件人、主旨同附件名，方便整理審計證據。

Input :
    --folder     EML 檔資料夾（必填）
    --word       主旨或內文關鍵字，多個用 ; 分隔（只列出符合嘅電郵）
Output:
    Email_Index.xlsx，有日期、寄件人、收件人、主旨、附件名同內文開頭
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python eml_index.py --folder folder

Dependencies: pandas, openpyxl
"""
import argparse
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
    from email.utils import getaddresses
    W, rows, bad, seen = [x.casefold() for x in many(a.word)], [], [], {}
    def body(m):
        b = m.get_body(preferencelist=("plain", "html"))
        if b is None:
            return ""
        try:
            t = b.get_content()
        except (LookupError, UnicodeError):
            t = (b.get_payload(decode=True) or b"").decode("utf-8", "replace")
        if b.get_content_type() == "text/html":
            t = re.sub(r"(?is)<(script|style).*?</\1>|<[^>]+>|&nbsp;", " ", t)
        return re.sub(r"\s+", " ", t).strip()
    for f in files(a.folder, ".eml"):
        try:
            with open(f, "rb") as fh:
                m = email.message_from_binary_file(fh, policy=policy.default)
            d = m["date"].datetime if m["date"] else None
            who = lambda h: "; ".join(x[1] or x[0] for x in getaddresses([str(v) for v in m.get_all(h, [])]))
            t, s = body(m), str(m["subject"] or "")
            att = [x.get_filename() or "（冇名）" for x in m.iter_attachments()]
            if not m["from"] and not m["date"] and not s:
                raise ValueError("唔似電郵")
        except Exception as e:
            bad.append({"檔案": f.name, "問題": f"❌ 讀唔到（{type(e).__name__}）"})
            continue
        hit = [x for x in W if x in (s + " " + t).casefold()]
        if W and not hit:
            continue
        mid = str(m["message-id"] or "")
        rows.append({"日期": d.strftime("%Y-%m-%d %H:%M") if d else "", "時區": d.strftime("%z") if d else "", "寄件人": who("from"), "收件人": who("to"), "副本": who("cc"), "主旨": s, "附件數": len(att), "附件": "; ".join(att), "內文開頭": t[:200], "檔案": f.relative_to(a.folder).as_posix(), "備註": f"⚠ 同 {seen[mid]} 係同一封" if mid and mid in seen else ""})
        seen.setdefault(mid, f.name)
    rows.sort(key=lambda r: r["日期"])
    p = save({"Emails": rows or [{"結果": "冇符合電郵"}], **({"Unreadable": bad} if bad else {})}, a.out, a.folder, "Email_Index.xlsx")
    print(f"✅ 整理 {len(rows)} 封電郵" + (f"；{len(bad)} 個檔案讀唔到" if bad else "") + f" -> {p}")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='電郵 EML 檔批量整理成清單')
    ap.add_argument("--folder", help='EML 檔資料夾（必填）')
    ap.add_argument("--word", help='主旨或內文關鍵字，多個用 ; 分隔（只列出符合嘅電郵）')
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--folder', a.folder),):
        if not value:
            fail(f"請填寫 {flag}")
    run(a)


if __name__ == "__main__":
    main()
