#!/usr/bin/env python3
"""會議紀錄抽取驗收條件清單 (covers n300_py_012)

由 Word 需求會議紀錄搵出包含必須、應該、不可以嘅句子，輸出待確認嘅驗收條件表。

Input :
    --doc        Word 會議紀錄檔 (.docx)（必填）
    --words      關鍵字，用 ; 分隔（預設 必須;應該;不可以;不可;唔可以;一定要;需要;must;shall;should;cannot）
Output:
    UAT_Acceptance.xlsx，每句一列，附位置、類型同待確認欄
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python uat_acceptance_from_minutes.py --doc doc.xlsx

Dependencies: pandas, openpyxl, python-docx
"""
import argparse
import os
import re
import sys
from pathlib import Path

import pandas as pd
from docx import Document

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
    if not Path(a.doc).is_file():
        fail(f"搵唔到檔案：{a.doc}")
    doc, words = Document(a.doc), sorted(many(a.words), key=len, reverse=True)
    no = ("不可", "唔可以", "cannot", "must not", "shall not", "should not", "不應")
    src, head = [], ""
    for i, q in enumerate(doc.paragraphs, 1):
        if q.style.name.lower().startswith("heading"):
            head = q.text.strip()
        src.append((f"段落 {i}", head, q.text))
    for ti, tb in enumerate(doc.tables, 1):
        for ri, row in enumerate(tb.rows, 1):
            src += [(f"表格 {ti} 第 {ri} 列", "", t) for t in dict.fromkeys(c.text for c in row.cells)]
    rows, seen = [], set()
    for where, section, text in src:
        for s in re.split(r"(?<=[。！？!?;；])|(?<=\.)\s+|\n", text):
            s = s.strip()
            hit = [w for w in words if re.search(rf"\b{re.escape(w)}\b" if w.isascii() else re.escape(w), s, re.I)]
            if hit and s not in seen:
                seen.add(s)
                rows.append({"編號": f"AC-{len(rows) + 1:03d}", "位置": where, "章節": section, "句子": s, "關鍵字": hit[0], "類型": "禁止" if any(n in s.lower() for n in no) else "要求", "確認（是 / 否）": "", "負責人": "", "備註": ""})
    p = save({"Acceptance": rows or [{"結果": "搵唔到包含關鍵字嘅句子"}]}, a.out, a.doc, "UAT_Acceptance.xlsx")
    print(f"✅ 抽出 {len(rows)} 句，請由需求負責人逐句確認 -> {p}")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='會議紀錄抽取驗收條件清單')
    ap.add_argument("--doc", help='Word 會議紀錄檔 (.docx)（必填）')
    ap.add_argument("--words", default='必須;應該;不可以;不可;唔可以;一定要;需要;must;shall;should;cannot', help='關鍵字，用 ; 分隔')
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--doc', a.doc),):
        if not value:
            fail(f"請填寫 {flag}")
    run(a)


if __name__ == "__main__":
    main()
