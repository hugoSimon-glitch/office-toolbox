#!/usr/bin/env python3
"""應用程式日誌錯誤摘要 (covers n300_py_042)

按時間範圍掃描日誌，將相同錯誤歸類，列出首次出現、次數同相關個案時間。

Input :
    --log        日誌檔或者資料夾（.log / .txt）（必填）
    --from       開始時間，例如 2026-01-31 09:00
    --to         結束時間
    --words      搜尋字眼，用 ; 分隔（預設 ERROR;FATAL;Exception;CRITICAL）
Output:
    UAT_Log_Errors.xlsx，工作表：Groups（同類錯誤）、Lines；似密碼、Token 同電郵嘅內容會遮住
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python uat_log_errors.py --log log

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
    src = Path(a.log)
    fs = files(src, ".log", ".txt") if src.is_dir() else [src] if src.is_file() else fail(f"搵唔到：{a.log}")
    rx = re.compile("|".join(re.escape(x) for x in many(a.words)), re.I)
    lim = [pd.Timestamp(v) if v else None for v in (getattr(a, "from"), a.to)]
    stamp = re.compile(r"(\d{4}-\d\d-\d\d)[T ](\d\d:\d\d:\d\d)")
    def mask(s):
        s = re.sub(r"(?i)\b(password|passwd|pwd|token|secret|api[_-]?key|authorization)(\"?\s*[=:]\s*\"?)(bearer\s+)?[^\s,;\"&]+", r"\1\2***", s)
        return re.sub(r"[\w.+-]+@[\w-]+\.[\w.]+", "***@***", s)
    rows, G, unknown = [], {}, 0
    for f in fs:
        with open(f, encoding="utf-8", errors="replace") as fh:
            now = None
            for i, line in enumerate(fh, 1):
                if m := stamp.search(line):
                    now = pd.to_datetime(f"{m[1]} {m[2]}", errors="coerce")
                if not rx.search(line):
                    continue
                if any(lim) and (now is None or pd.isna(now)):
                    unknown += 1
                    continue
                if (lim[0] is not None and now < lim[0]) or (lim[1] is not None and now > lim[1]):
                    continue
                s = mask(line.strip())[:500]
                k = re.sub(r"0x[0-9a-f]+|[0-9a-f]{8}-[0-9a-f-]{27}|\d+", "#", stamp.sub("", s), flags=re.I)[:200]
                g = G.setdefault(k, {"次數": 0, "首次": now, "最後": now, "例子": s, "檔案": f.name, "首次行號": i})
                g["次數"], g["最後"] = g["次數"] + 1, now
                if len(rows) < 50000:
                    rows.append({"檔案": f.name, "行": i, "時間": now, "內容": s})
    g = sorted(G.values(), key=lambda z: -z["次數"])
    p = save({"Groups": g or [{"結果": "搵唔到錯誤"}], "Lines": rows or [{"結果": "冇"}]}, a.out, src, "UAT_Log_Errors.xlsx", widths=100)
    print(f"✅ {len(fs)} 個日誌，{sum(z['次數'] for z in g)} 行錯誤，歸成 {len(g)} 類 -> {p}" + (f"\n⚠ {unknown} 行冇時間，因為設定咗時間範圍所以略過" if unknown else ""))


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='應用程式日誌錯誤摘要')
    ap.add_argument("--log", help='日誌檔或者資料夾（.log / .txt）（必填）')
    ap.add_argument("--from", help='開始時間，例如 2026-01-31 09:00')
    ap.add_argument("--to", help='結束時間')
    ap.add_argument("--words", default='ERROR;FATAL;Exception;CRITICAL', help='搜尋字眼，用 ; 分隔')
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--log', a.log),):
        if not value:
            fail(f"請填寫 {flag}")
    run(a)


if __name__ == "__main__":
    main()
