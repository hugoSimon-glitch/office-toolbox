#!/usr/bin/env python3
"""測試資料用量登記與防重用工具 (covers n300_py_024)

用 SQLite 記錄測試編號、使用人同個案，避免兩個測試員用同一張發票或訂單。

Input :
    --db         登記資料庫（SQLite），會重複使用同一個檔案（預設 uat_data.db）
    --action     list 查詢、claim 領取、release 歸還（預設 list）
    --keys       測試資料編號，用 ; 分隔
    --user       使用人
    --case       個案編號
Output:
    claim / release 會更新資料庫；list 輸出 UAT_Data_Usage.xlsx
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python uat_data_registry.py

Dependencies: pandas, openpyxl
"""
import argparse
import datetime as dt
import os
import re
import sqlite3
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
    root = Path(os.environ.get("PYSTORE_DATA_OUT") or ".")
    f = Path(a.db) if Path(a.db).is_absolute() or Path(a.db).exists() else root / a.db
    f.parent.mkdir(parents=True, exist_ok=True)
    db, keys, now = sqlite3.connect(f), many(a.keys), dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    try:
        db.execute("CREATE TABLE IF NOT EXISTS usage(id INTEGER PRIMARY KEY, key TEXT, user TEXT, case_id TEXT, claimed TEXT, released TEXT)")
        db.execute("CREATE UNIQUE INDEX IF NOT EXISTS one_open ON usage(key) WHERE released IS NULL")
        if a.action == "claim":
            if not keys or not a.user:
                fail("領取資料要填 --keys 同 --user")
            busy = [r for k in keys for r in db.execute("SELECT key, user, case_id, claimed FROM usage WHERE key=? AND released IS NULL", (k,))]
            if busy:
                fail("以下資料已有人用緊，今次全部冇領取：\n" + "\n".join(f"  {k}：{u}（{c or '冇填個案'}，{t}）" for k, u, c, t in busy))
            with db:
                db.executemany("INSERT INTO usage(key, user, case_id, claimed) VALUES(?,?,?,?)", [(k, a.user, a.case or "", now) for k in dict.fromkeys(keys)])
            print(f"✅ {a.user} 已領取 {len(set(keys))} 項：{'、'.join(dict.fromkeys(keys))}")
        elif a.action == "release":
            if not keys or not a.user:
                fail("歸還資料要填 --keys 同 --user")
            with db:
                n = sum(db.execute("UPDATE usage SET released=? WHERE key=? AND user=? AND released IS NULL", (now, k, a.user)).rowcount for k in keys)
            print(f"{'✅' if n == len(keys) else '⚠'} 歸還 {n} 項，共要求 {len(keys)} 項（只可以歸還自己領取嘅資料）")
        elif a.action == "list":
            d = pd.read_sql("SELECT key AS 編號, user AS 使用人, case_id AS 個案, claimed AS 領取時間, released AS 歸還時間 FROM usage ORDER BY id", db)
            d["狀態"] = ["使用中" if pd.isna(x) else "已歸還" for x in d["歸還時間"]]
            p = save({"Usage": d}, a.out, root, "UAT_Data_Usage.xlsx")
            print(f"✅ 共 {len(d)} 項紀錄，使用中 {(d['狀態'] == '使用中').sum()} 項 -> {p}")
        else:
            fail("--action 只可以係 list、claim 或者 release")
    finally:
        db.close()


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='測試資料用量登記與防重用工具')
    ap.add_argument("--db", default='uat_data.db', help='登記資料庫（SQLite），會重複使用同一個檔案')
    ap.add_argument("--action", default='list', help='list 查詢、claim 領取、release 歸還')
    ap.add_argument("--keys", help='測試資料編號，用 ; 分隔')
    ap.add_argument("--user", help='使用人')
    ap.add_argument("--case", help='個案編號')
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    run(a)


if __name__ == "__main__":
    main()
