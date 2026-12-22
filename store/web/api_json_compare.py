#!/usr/bin/env python3
"""JSON API 回應結構比較 (covers n300_py_082)

比較預期同實際 JSON 樣本，列出缺少欄位、類型改變同新增欄位，唔需要連線。

Input :
    --expected   預期 JSON 檔（必填）
    --actual     實際 JSON 檔（必填）
    --values     同時比較值（唔填就只比較結構同類型）
    --ignore     忽略路徑，用 ; 分隔，例如 $.timestamp;$.items[].id
Output:
    JSON_Compare.xlsx，列出路徑同差異；陣列會檢查每一個項目
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python api_json_compare.py --expected expected.xlsx --actual actual.xlsx

Dependencies: pandas, openpyxl
"""
import argparse
import json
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
    def load(f):
        if not Path(f).is_file():
            fail(f"搵唔到檔案：{f}")
        try:
            return json.loads(Path(f).read_text(encoding="utf-8-sig"))
        except ValueError as e:
            fail(f"{Path(f).name} 唔係有效 JSON：{e}")
    x, y, skip, rows = load(a.expected), load(a.actual), set(many(a.ignore)), {}
    T = lambda v: "null" if v is None else {bool: "boolean", int: "number", float: "number", str: "string", list: "array", dict: "object"}[type(v)]
    brief = lambda v: (json.dumps(v, ensure_ascii=False) if v is not None else "null")[:200]
    def add(path, m, u, v):
        k = (re.sub(r"\[\d+\]", "[]", path), m)
        if k[0] in skip:
            return
        e = rows.setdefault(k, {"路徑": k[0], "差異": m, "預期": u, "實際": v, "首次位置": path, "次數": 0})
        e["次數"] += 1
    def walk(p, q, path):
        if re.sub(r"\[\d+\]", "[]", path) in skip:
            return
        if T(p) != T(q):
            add(path, "⚠ 變成 null" if q is None else "⚠ 原本係 null" if p is None else "❌ 類型改變", T(p), T(q))
        elif isinstance(p, dict):
            for k in p:
                if k not in q:
                    add(f"{path}.{k}", "❌ 缺少欄位", brief(p[k]), "")
                else:
                    walk(p[k], q[k], f"{path}.{k}")
            for k in q:
                if k not in p:
                    add(f"{path}.{k}", "⚠ 新增欄位", "", brief(q[k]))
        elif isinstance(p, list):
            if a.values and len(p) != len(q):
                add(path, "❌ 項目數量唔同", len(p), len(q))
            if p and not q:
                add(path, "⚠ 陣列係空", len(p), 0)
            for i, z in enumerate(q):
                if a.values:
                    if i < len(p):
                        walk(p[i], z, f"{path}[{i}]")
                elif p:
                    walk(p[0], z, f"{path}[{i}]")
        elif a.values and p != q:
            add(path, "❌ 值唔同", brief(p), brief(q))
    walk(x, y, "$")
    R = sorted(rows.values(), key=lambda r: (r["差異"][0] != "❌", r["路徑"]))
    p = save({"Differences": R or [{"結果": "結構一致"}]}, a.out, a.actual, "JSON_Compare.xlsx")
    print(f"✅ 發現 {len(R)} 種差異，嚴重 {sum(r['差異'].startswith('❌') for r in R)} 種 -> {p}")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='JSON API 回應結構比較')
    ap.add_argument("--expected", help='預期 JSON 檔（必填）')
    ap.add_argument("--actual", help='實際 JSON 檔（必填）')
    ap.add_argument("--values", action="store_true", help='同時比較值（唔填就只比較結構同類型）')
    ap.add_argument("--ignore", help='忽略路徑，用 ; 分隔，例如 $.timestamp;$.items[].id')
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--expected', a.expected), ('--actual', a.actual),):
        if not value:
            fail(f"請填寫 {flag}")
    run(a)


if __name__ == "__main__":
    main()
