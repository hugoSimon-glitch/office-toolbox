#!/usr/bin/env python3
"""遷移前後控制總數核對 (covers n300_py_061)

比較舊系統同新系統各表列數、金額總和、最早及最遲日期，輸出通過或失敗結果。

Input :
    --old        舊系統 Excel，每張工作表一個資料表（必填）
    --new        新系統 Excel，工作表名同舊系統一樣（必填）
    --tol        金額容忍差額（預設 0.01）
Output:
    Migration_Control.xlsx，每個表比較列數、數字欄總和、最早同最遲日期
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python mig_control_totals.py --old old.xlsx --new new.xlsx

Dependencies: pandas, openpyxl
"""
import argparse
import datetime as dt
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


def key(series):
    return series.map(txt)


def num(series):
    """文字數字轉數值，支援 1,234.50、(20.00) 同 20-。"""
    def one(v):
        s = txt(v).replace(",", "").replace("$", "").replace(" ", "")
        if s.startswith("(") and s.endswith(")"):
            s = "-" + s[1:-1]
        elif s.endswith("-"):
            s = "-" + s[:-1]
        try:
            return float(s)
        except ValueError:
            return float("nan")
    return series.map(one).astype(float)


def day(series):
    """日期：先認 2026-12-31，再認日先行 31/12/2026。"""
    def one(v):
        if isinstance(v, (dt.datetime, dt.date, pd.Timestamp)):
            return pd.Timestamp(v)
        s = txt(v)
        if not s:
            return pd.NaT
        iso = re.match(r"\d{4}[-/]\d{1,2}[-/]\d{1,2}", s)
        return pd.to_datetime(s, errors="coerce", dayfirst=not iso, yearfirst=bool(iso))
    return pd.to_datetime(series.map(one), errors="coerce")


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


def show(v):
    """報告用文字：日期只顯示日子。"""
    return f"{v:%Y-%m-%d}" if isinstance(v, (dt.datetime, pd.Timestamp)) and not pd.isna(v) and v == v.normalize() else txt(v)


def run(a):
    def load(f):
        if not Path(f).is_file():
            fail(f"搵唔到檔案：{f}")
        return {k.strip(): v.dropna(how="all").rename(columns=txt) for k, v in pd.read_excel(f, sheet_name=None, dtype=object).items()}
    o, n, tol, rows = load(a.old), load(a.new), float(a.tol), []
    def add(t, item, x, y, ok):
        rows.append({"資料表": t, "項目": item, "舊系統": x, "新系統": y, "差額": round(y - x, 2) if isinstance(x, (int, float)) and isinstance(y, (int, float)) else "", "結果": "通過" if ok else "❌ 失敗"})
    for t in [*o, *[k for k in n if k not in o]]:
        if t not in n or t not in o:
            add(t, "資料表", "有" if t in o else "冇", "有" if t in n else "冇", False)
            continue
        x, y = o[t], n[t]
        add(t, "列數", len(x), len(y), len(x) == len(y))
        for c in x.columns:
            if c not in y.columns:
                add(t, f"欄位 {c}", "有", "冇", False)
                continue
            p, q = x[c].dropna(), y[c].dropna()
            both = pd.concat([p, q])
            if both.empty:
                continue
            if both.map(lambda v: isinstance(v, (dt.datetime, pd.Timestamp))).all() or (day(both).notna().all() and num(both).isna().all()):
                for name, fn in (("最早", "min"), ("最遲", "max")):
                    u, v = (getattr(day(z), fn)() if len(z) else pd.NaT for z in (p, q))
                    add(t, f"{c} {name}日期", show(u), show(v), show(u) == show(v))
            elif num(both).notna().all() and not key(both).str.match(r"0\d").any():
                u, v = round(float(num(p).sum()), 2), round(float(num(q).sum()), 2)
                add(t, f"{c} 總和", u, v, abs(u - v) <= tol + 1e-9)
    f = pd.DataFrame(rows)
    s = f.groupby("資料表", sort=False).agg(檢查項目=("項目", "size"), 失敗=("結果", lambda v: int((v != "通過").sum()))).reset_index()
    s["結果"] = ["❌ 失敗" if v else "通過" for v in s["失敗"]]
    p = save({"Summary": s, "Checks": f}, a.out, a.new, "Migration_Control.xlsx")
    print(f"✅ 核對 {len(s)} 個資料表、{len(f)} 項，失敗 {s['失敗'].sum()} 項 -> {p}")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='遷移前後控制總數核對')
    ap.add_argument("--old", help='舊系統 Excel，每張工作表一個資料表（必填）')
    ap.add_argument("--new", help='新系統 Excel，工作表名同舊系統一樣（必填）')
    ap.add_argument("--tol", default='0.01', help='金額容忍差額')
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--old', a.old), ('--new', a.new),):
        if not value:
            fail(f"請填寫 {flag}")
    run(a)


if __name__ == "__main__":
    main()
