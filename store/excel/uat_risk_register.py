#!/usr/bin/env python3
"""UAT 風險與問題登記分析 (covers n300_py_114)

計算風險分數、逾期跟進同冇負責人項目，輸出十大風險同本週改動。

Input :
    --register   風險問題表，欄位：ID、Description、Impact、Likelihood（1 至 5），可加 Owner、Due Date、Status、Updated、Type（必填）
    --asof       計至邊日（留空就係今日）
    --top        列出最高幾多項（預設 10）
    --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
Output:
    UAT_Risks.xlsx，工作表：Top、Action Needed、Updated This Week、Heatmap
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python uat_risk_register.py --register register.xlsx

Dependencies: pandas, openpyxl
"""
import argparse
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


def is_closed(v):
    return txt(v).casefold() in ("closed", "done", "verified", "關閉", "已關閉", "完成", "已完成")


def run(a):
    d, now = read(a.register, "ID,Description,Impact,Likelihood,Owner?,Due Date?,Status?,Updated?,Type?"), pd.Timestamp(a.asof) if a.asof else pd.Timestamp.today().normalize()
    i, l = num(d["Impact"]), num(d["Likelihood"])
    bad = ~i.between(1, 5) | ~l.between(1, 5)
    if bad.any():
        fail(f"Impact 同 Likelihood 要係 1 至 5，請檢查 Excel 第 {'、'.join(str(x + 2) for x in d.index[bad][:10])} 列")
    due, up = day(d["Due Date"]), day(d["Updated"])
    f = pd.DataFrame({"ID": key(d["ID"]), "Type": key(d["Type"]), "Description": key(d["Description"]), "Impact": i, "Likelihood": l, "分數": i * l, "等級": ["❌ 高" if x >= 15 else "⚠ 中" if x >= 8 else "低" for x in i * l], "Owner": key(d["Owner"]), "Due Date": due, "Status": key(d["Status"]), "Updated": up})
    op = ~d["Status"].map(is_closed)
    f = f.assign(k=op)
    o = f[f["k"]].drop(columns="k").sort_values(["分數", "Impact"], ascending=False, kind="stable")
    A = []
    for r in o.to_dict("records"):
        P = (["❌ 冇負責人"] if not r["Owner"] else []) + ([f"❌ 逾期 {(now - r['Due Date']).days} 日"] if pd.notna(r["Due Date"]) and r["Due Date"] < now else []) + (["⚠ 高風險但冇到期日"] if pd.isna(r["Due Date"]) and r["分數"] >= 15 else [])
        if P:
            A.append({"ID": r["ID"], "Description": r["Description"], "分數": r["分數"], "Owner": r["Owner"], "Due Date": r["Due Date"], "問題": "；".join(P)})
    w = f[(f["Updated"] > now - pd.Timedelta(days=7)) & (f["Updated"] <= now + pd.Timedelta(days=1))].drop(columns="k")
    h = pd.crosstab(o["Impact"].astype(int), o["Likelihood"].astype(int)).reindex(index=[5, 4, 3, 2, 1], columns=[1, 2, 3, 4, 5], fill_value=0)
    h.columns = [f"機會 {x}" for x in h.columns]
    h = h.rename_axis("影響").reset_index()
    e = [{"結果": "冇"}]
    p = save({"Top": o.head(int(a.top)) if len(o) else e, "Action Needed": A or e, "Updated This Week": w if len(w) else e, "Heatmap": h}, a.out, a.register, "UAT_Risks.xlsx")
    print(f"✅ 未關閉 {len(o)} 項，高風險 {(o['分數'] >= 15).sum()} 項，要跟進 {len(A)} 項，近 7 日更新 {len(w)} 項 -> {p}")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='UAT 風險與問題登記分析')
    ap.add_argument("--register", help='風險問題表，欄位：ID、Description、Impact、Likelihood（1 至 5），可加 Owner、Due Date、Status、Updated、Type（必填）')
    ap.add_argument("--asof", help='計至邊日（留空就係今日）')
    ap.add_argument("--top", default='10', help='列出最高幾多項')
    ap.add_argument("--map", default="", help="欄名對照，例如 Case ID=個案號碼;Status=結果")
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--register', a.register),):
        if not value:
            fail(f"請填寫 {flag}")
    MAP.update(x.split("=", 1) for x in a.map.split(";") if "=" in x)
    run(a)


if __name__ == "__main__":
    main()
