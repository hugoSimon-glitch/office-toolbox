#!/usr/bin/env python3
"""Word 文件樣式一致性檢查 (covers n300_py_135)

列出文件字型、字號、標題層級同段落樣式偏離範本嘅位置。

Input :
    --file       要檢查嘅 Word 檔 (.docx)（必填）
    --template   標準範本檔（留空就同文件本身最常用格式比較）
Output:
    Style_Check.xlsx，列出字型、字號、標題層級同手動格式偏離嘅位置；原檔冇改動
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python word_style_check.py --file file.xlsx

Dependencies: pandas, openpyxl, python-docx
"""
import argparse
import collections
import os
import re
import sys
from pathlib import Path

import pandas as pd
from docx import Document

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
    from docx.oxml.ns import qn
    def load(f):
        if not Path(f).is_file():
            fail(f"搵唔到檔案：{f}")
        return Document(f)
    doc, rows = load(a.file), []
    def chain(st, get):
        while st is not None:
            v = get(st)
            if v is not None:
                return v
            st = st.base_style
        return None
    def ea(el):
        r = el.find(qn("w:rPr")) if el is not None else None
        f = r.find(qn("w:rFonts")) if r is not None else None
        return f.get(qn("w:eastAsia")) if f is not None else None
    def look(d, q, r):
        n = d.styles["Normal"]
        size = r.font.size or chain(q.style, lambda s: s.font.size) or n.font.size
        return r.font.name or chain(q.style, lambda s: s.font.name) or n.font.name or "預設", size.pt if size else None, ea(r._r) or chain(q.style, lambda s: ea(s.element)) or "預設"
    def paras(d):
        for i, q in enumerate(d.paragraphs, 1):
            yield f"段落 {i}", q
        for i, t in enumerate(d.tables, 1):
            for j, r in enumerate(t.rows, 1):
                for c in dict.fromkeys(r.cells):
                    for q in c.paragraphs:
                        yield f"表格 {i} 第 {j} 列", q
    def usual(d):
        C = {}
        for _, q in paras(d):
            for r in q.runs:
                if r.text.strip():
                    C.setdefault(q.style.name, collections.Counter())[look(d, q, r)] += len(r.text)
        return {k: v.most_common(1)[0][0] for k, v in C.items()}
    T = load(a.template) if a.template else doc
    std, names = usual(T), {s.name for s in T.styles}
    def add(w, q, m, now="", want=""):
        rows.append({"位置": w, "文字": q.text.strip()[:60], "樣式": q.style.name, "問題": m, "現有": now, "標準": want})
    last, empty = 0, 0
    for w, q in paras(doc):
        if not q.text.strip():
            empty += 1
            if empty == 2 and w.startswith("段落"):
                add(w, q, "⚠ 用連續空行製造間距")
            continue
        empty = 0
        if a.template and q.style.name not in names:
            add(w, q, "❌ 範本冇呢個樣式")
        if m := re.fullmatch(r"Heading (\d)", q.style.name):
            lv = int(m[1])
            if lv > last + 1:
                add(w, q, "❌ 標題跳級", f"第 {lv} 級", f"第 {last + 1} 級或以上")
            last = lv
        elif q.style.name in ("Normal", "Body Text") and w.startswith("段落") and len(q.text) < 60 and q.runs and all(r.bold for r in q.runs if r.text.strip()):
            add(w, q, "⚠ 似標題但冇用標題樣式")
        want, seen = std.get(q.style.name), set()
        for r in q.runs:
            if not r.text.strip() or want is None:
                continue
            for name, x, y in zip(("字型", "字號", "中文字型"), look(doc, q, r), want):
                if x != y and (name, x) not in seen:
                    seen.add((name, x))
                    add(w, q, f"❌ {name}唔同", x, y)
    c = collections.Counter(r["問題"] for r in rows)
    p = save({"Issues": rows or [{"結果": "全部一致"}], "Summary": [{"問題": k, "數量": n} for k, n in c.most_common()] or [{"結果": "全部一致"}], "Standard": [{"樣式": k, "字型": v[0], "字號": v[1], "中文字型": v[2]} for k, v in std.items()]}, a.out, a.file, "Style_Check.xlsx")
    print(f"✅ 發現 {len(rows)} 項格式偏差 -> {p}")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='Word 文件樣式一致性檢查')
    ap.add_argument("--file", help='要檢查嘅 Word 檔 (.docx)（必填）')
    ap.add_argument("--template", help='標準範本檔（留空就同文件本身最常用格式比較）')
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--file', a.file),):
        if not value:
            fail(f"請填寫 {flag}")
    run(a)


if __name__ == "__main__":
    main()
