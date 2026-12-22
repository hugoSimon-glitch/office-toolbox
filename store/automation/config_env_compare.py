#!/usr/bin/env python3
"""設定值環境比較 (UAT 對 PROD) (covers n300_py_102)

比較兩個環境匯出設定，分開預期不同同未批准差異，並遮住含密碼字眼嘅值。

Input :
    --uat        UAT 設定匯出表，欄位：Key、Value（必填）
    --prod       PROD 設定匯出表，欄位：Key、Value（必填）
    --approved   已批准差異表，欄位：Key，可加 Reason（Key 可以用 *）
    --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
Output:
    Config_Compare.xlsx，工作表：Differences、Summary；含密碼字眼嘅值會遮住
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python config_env_compare.py --uat uat.xlsx --prod prod.xlsx

Dependencies: pandas, openpyxl
"""
import argparse
import collections
import datetime as dt
import os
import re
import sys
from pathlib import Path

import pandas as pd

ALIAS = {
    "Case ID": "個案編號|測試個案編號|Test Case ID|TC ID|Case No", "ID": "編號|Req ID|需求編號|Requirement ID", "Description": "描述|內容|說明",
    "Requirement ID": "需求編號|Req ID", "Module": "模組|功能模組", "Role": "角色", "Status": "狀態", "Result": "結果|測試結果", "Steps": "步驟|測試步驟",
    "Expected": "預期結果|Expected Result", "Actual": "實際結果|Actual Result", "Title": "標題|名稱|Summary", "Tester": "測試員|Tested By", "Date": "日期",
    "Defect ID": "缺陷編號|Bug ID|Issue Key", "Severity": "嚴重程度", "Priority": "優先級|優先次序", "Owner": "負責人|Assignee", "Amount": "金額",
    "Currency": "幣別|貨幣", "Account": "科目|科目編號", "User": "用戶|使用者", "Permission": "權限", "Round": "輪次|Cycle", "Precondition": "前置條件",
    "Created": "開單日期|Created Date", "Closed": "關閉日期|Closed Date", "Due Date": "到期日", "Vendor": "供應商", "Customer": "客戶", "Company": "公司",
    "Invoice": "發票編號|Invoice No", "Department": "部門", "Name": "姓名|名稱", "Type": "類型", "Hours": "時數|工時", "Version": "版本",
}


MAP = {}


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


def read(path, cols="", sheet=None, header=0):
    """讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。"""
    p = Path(path or "")
    if not p.is_file():
        fail(f"搵唔到檔案：{path}")
    if p.suffix.lower() in (".csv", ".txt"):
        for enc in ("utf-8-sig", "cp950", "gb18030"):
            try:
                df = pd.read_csv(p, dtype=str, encoding=enc, header=header)
                break
            except UnicodeDecodeError:
                continue
        else:
            fail(f"讀唔到 {p.name} 嘅文字編碼，請另存為 UTF-8 CSV")
    else:
        book = pd.ExcelFile(p)
        if sheet and sheet not in book.sheet_names:
            fail(f"{p.name} 冇工作表「{sheet}」，現有：{'、'.join(book.sheet_names)}")
        df = book.parse(sheet or 0, dtype=object, header=header)
        book.close()
    df = df.dropna(how="all").reset_index(drop=True)
    if header is None:
        return df
    df.columns = [txt(c) for c in df.columns]
    low = {c.casefold(): c for c in reversed(df.columns)}
    missing = []
    for want in [c.strip() for c in cols.split(",") if c.strip()]:
        name, optional = want.rstrip("?"), want.endswith("?")
        options = [MAP[name]] if name in MAP else [name, *ALIAS.get(name, "").split("|")]
        hit = next((low[o.casefold()] for o in options if o.casefold() in low), None)
        if hit is None and optional:
            df[name] = None
        elif hit is None:
            missing.append(name)
        elif hit != name:
            if name in df.columns:
                df = df.drop(columns=name)
            df[name] = df[hit] if hit in MAP.values() else df.pop(hit)
    if missing:
        fail(f"{p.name} 欠缺欄位：{'、'.join(missing)}。現有欄位：{'、'.join(df.columns)}。欄名唔同可以用 --map \"{missing[0]}=你嘅欄名\"")
    return df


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


def keyed(d, cols, name):
    """用指定欄做鍵變成 {鍵: 一列}；空白或者重複就停低。"""
    rows = d.to_dict("records")
    ks = [" | ".join(show(r[c]) for c in cols) for r in rows]
    seen, dup = set(), []
    for k in ks:
        if k in seen:
            dup.append(k)
        seen.add(k)
    if dup:
        fail(f"{name} 用「{'、'.join(cols)}」做鍵有重複：{'；'.join(dict.fromkeys(dup[:10]))}")
    return {k: r for k, r in zip(ks, rows) if k.replace(" | ", "")}


def run(a):
    from fnmatch import fnmatch
    U, P = (keyed(read(f, "Key,Value"), ["Key"], n) for f, n in ((a.uat, "UAT"), (a.prod, "PROD")))
    OK = [(txt(r["Key"]).casefold(), txt(r["Reason"])) for r in read(a.approved, "Key,Reason?").to_dict("records")] if a.approved else []
    SEC = re.compile(r"(?i)pass|pwd|secret|token|credential|private|api.?key|connection.?string|密碼")
    def mask(k, v):
        return "（空白）" if not v else "***" if SEC.search(k) else re.sub(r"(?i)(password|pwd|token|secret)\s*=\s*[^;&\s]+", r"\1=***", v)
    rows = []
    for k in [*U, *[k for k in P if k not in U]]:
        u, v = (txt(z[k]["Value"]) if k in z else None for z in (U, P))
        if u == v:
            if SEC.search(k) and u:
                rows.append({"Key": k, "UAT": "***", "PROD": "***", "分類": "⚠ 兩邊用緊同一個密碼或金鑰", "原因": ""})
            continue
        hit = next((r for g, r in OK if fnmatch(k.casefold(), g)), None)
        kind = "預期不同" if hit is not None else "❌ PROD 冇呢項" if v is None else "❌ UAT 冇呢項" if u is None else "⚠ 只差大小寫或空格" if re.sub(r"\s", "", u).casefold() == re.sub(r"\s", "", v).casefold() else "❌ 未批准差異"
        if hit is None and SEC.search(k) and u and v:
            kind = "預期不同（密碼類）"
        rows.append({"Key": k, "UAT": mask(k, u) if u is not None else "", "PROD": mask(k, v) if v is not None else "", "分類": kind, "原因": hit or ""})
    rows.sort(key=lambda r: "❌⚠".find(r["分類"][0]) % 9)
    c = collections.Counter(r["分類"] for r in rows)
    p = save({"Differences": rows or [{"結果": "完全一致"}], "Summary": [{"分類": k, "數量": n} for k, n in c.most_common()] or [{"結果": "冇差異"}]}, a.out, a.uat, "Config_Compare.xlsx")
    print(f"✅ UAT {len(U)} 項、PROD {len(P)} 項；要跟進 {sum(n for k, n in c.items() if k.startswith('❌'))} 項，預期不同 {sum(n for k, n in c.items() if k.startswith('預期'))} 項 -> {p}")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='設定值環境比較 (UAT 對 PROD)')
    ap.add_argument("--uat", help='UAT 設定匯出表，欄位：Key、Value（必填）')
    ap.add_argument("--prod", help='PROD 設定匯出表，欄位：Key、Value（必填）')
    ap.add_argument("--approved", help='已批准差異表，欄位：Key，可加 Reason（Key 可以用 *）')
    ap.add_argument("--map", default="", help="欄名對照，例如 Case ID=個案號碼;Status=結果")
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--uat', a.uat), ('--prod', a.prod),):
        if not value:
            fail(f"請填寫 {flag}")
    MAP.update(x.split("=", 1) for x in a.map.split(";") if "=" in x)
    run(a)


if __name__ == "__main__":
    main()
