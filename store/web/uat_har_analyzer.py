#!/usr/bin/env python3
"""瀏覽器 HAR 檔慢請求與錯誤分析 (covers n300_py_041)

讀取瀏覽器匯出嘅 HAR 檔，列出錯誤狀態碼、最慢請求同大檔案，並自動遮住登入資料。

Input :
    --har        瀏覽器匯出嘅 HAR 檔（必填）
    --slow       幾多秒當作慢（預設 2）
    --big        幾多 MB 當作大檔案（預設 1）
Output:
    UAT_HAR.xlsx，工作表：Summary、Requests；網址參數值會遮住，唔會讀取 Cookie 或內容
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python uat_har_analyzer.py --har har.xlsx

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
    from urllib.parse import parse_qsl, urlsplit
    if not Path(a.har).is_file():
        fail(f"搵唔到檔案：{a.har}")
    try:
        E = json.loads(Path(a.har).read_text(encoding="utf-8-sig"))["log"]["entries"]
    except (ValueError, KeyError, TypeError):
        fail("唔係有效 HAR 檔")
    rows = []
    for e in E:
        u = urlsplit(e["request"]["url"])
        path = re.sub(r"[0-9a-fA-F-]{24,}|[A-Za-z0-9_-]{40,}", "***", u.path)
        st, sec = e["response"].get("status", 0), max(e.get("time") or 0, 0) / 1000
        size = max(e["response"].get("bodySize") or 0, (e["response"].get("content") or {}).get("size") or 0, 0)
        P = (["❌ 冇回應"] if not st else [f"❌ 錯誤 {st}"] if st >= 400 else []) + (["⚠ 慢"] if sec >= float(a.slow) else []) + (["⚠ 檔案大"] if size >= float(a.big) * 1e6 else [])
        q = "&".join(f"{k}=***" for k, _ in parse_qsl(u.query, keep_blank_values=True))
        rows.append({"時間": e.get("startedDateTime", "")[:19].replace("T", " "), "方法": e["request"]["method"], "網站": u.hostname or "", "路徑": path + ("?" + q if q else ""), "狀態碼": st, "秒": round(sec, 3), "KB": round(size / 1000, 1), "等候伺服器（秒）": round(max((e.get("timings") or {}).get("wait") or 0, 0) / 1000, 3), "問題": "；".join(P)})
    f = pd.DataFrame(rows)
    if f.empty:
        fail("HAR 檔冇任何請求")
    f = f.sort_values(["問題", "秒"], ascending=[True, False], key=lambda c: c.map(lambda v: 0 if str(v).startswith("❌") else 1 if v else 2) if c.name == "問題" else c)
    s = f.groupby("網站").agg(請求=("秒", "size"), 錯誤=("問題", lambda v: int(v.str.contains("❌").sum())), 慢=("問題", lambda v: int(v.str.contains("慢").sum())), 平均秒=("秒", "mean"), 最慢秒=("秒", "max"), 總KB=("KB", "sum")).reset_index()
    p = save({"Summary": s, "Requests": f}, a.out, a.har, "UAT_HAR.xlsx")
    print(f"✅ {len(f)} 個請求，錯誤 {s['錯誤'].sum()}、慢 {s['慢'].sum()} -> {p}\n原 HAR 檔可能有登入資料，唔好直接傳俾人。")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='瀏覽器 HAR 檔慢請求與錯誤分析')
    ap.add_argument("--har", help='瀏覽器匯出嘅 HAR 檔（必填）')
    ap.add_argument("--slow", default='2', help='幾多秒當作慢')
    ap.add_argument("--big", default='1', help='幾多 MB 當作大檔案')
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--har', a.har),):
        if not value:
            fail(f"請填寫 {flag}")
    run(a)


if __name__ == "__main__":
    main()
