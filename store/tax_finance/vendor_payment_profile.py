#!/usr/bin/env python3
"""供應商付款習慣與集中度分析 (covers n300_py_142)

按供應商計算付款總額、佔比、平均付款日同提早或延遲付款情況。

Input :
    --payments   付款表，欄位：Vendor、Amount、Payment Date，可加 Due Date、Invoice Date（必填）
    --top        列出佔總額頭幾多百分比嘅供應商做重點（預設 80）
    --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
Output:
    Vendor_Profile.xlsx，工作表：Vendors、Concentration、By Month
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python vendor_payment_profile.py --payments payments.xlsx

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


def run(a):
    d = read(a.payments, "Vendor,Amount,Payment Date,Due Date?,Invoice Date?")
    d["v"], d["p"], d["Vendor"] = num(d["Amount"]), day(d["Payment Date"]), key(d["Vendor"]).replace("", "（空白）")
    bad = d["v"].isna() | d["p"].isna()
    d = d[~bad].copy()
    if d.empty or d["v"].sum() <= 0:
        fail("冇有效付款，或者總額唔係正數")
    d["late"], d["age"] = (d["p"] - day(d["Due Date"])).dt.days, (d["p"] - day(d["Invoice Date"])).dt.days
    tot, rows = d["v"].sum(), []
    for n, g in d.groupby("Vendor"):
        k, w = g[g["late"].notna()], g[g["age"].notna()]
        wavg = lambda x, c: round((x[c] * x["v"].abs()).sum() / x["v"].abs().sum(), 1) if len(x) and x["v"].abs().sum() else None
        m = wavg(k, "late")
        rows.append({"Vendor": n, "付款次數": len(g), "總額": round(g["v"].sum(), 2), "佔比 %": round(g["v"].sum() / tot * 100, 2), "平均每筆": round(g["v"].mean(), 2), "發票至付款日數": wavg(w, "age"), "平均遲付日數": m, "提早付款": int((k["late"] < 0).sum()), "準時": int((k["late"] == 0).sum()), "遲付": int((k["late"] > 0).sum()), "最遲日數": k["late"].max() if len(k) else None, "習慣": "冇到期日" if m is None else "⚠ 經常遲付" if m > 7 else "⚠ 經常提早，可以留返現金" if m < -7 else "大致準時"})
    f = pd.DataFrame(rows).sort_values("總額", ascending=False).reset_index(drop=True)
    f["累計 %"] = (f["總額"].cumsum() / tot * 100).round(2)
    f["重點"] = ["係" if c - s < float(a.top) else "" for c, s in zip(f["累計 %"], f["佔比 %"])]
    hhi = (f["佔比 %"].clip(lower=0) ** 2).sum()
    C = [{"指標": f"最大 {n} 個供應商佔比 %", "值": round(f["總額"].head(n).sum() / tot * 100, 1)} for n in (1, 5, 10, 20) if n <= len(f)] + [{"指標": "集中度指數 HHI（0 至 10,000）", "值": round(hhi)}, {"指標": "集中程度", "值": "❌ 高" if hhi > 2500 else "⚠ 中" if hhi > 1500 else "低"}, {"指標": f"佔總額 {a.top}% 嘅供應商數目", "值": int((f["重點"] == "係").sum())}]
    m = d.groupby(d["p"].dt.strftime("%Y-%m")).agg(付款次數=("v", "size"), 總額=("v", "sum"), 供應商數=("Vendor", "nunique")).rename_axis("月份").reset_index()
    p = save({"Vendors": f, "Concentration": C, "By Month": m}, a.out, a.payments, "Vendor_Profile.xlsx")
    print(f"✅ {len(f)} 個供應商，總額 {tot:,.2f}；最大供應商佔 {f['佔比 %'][0]:.1f}% -> {p}" + (f"\n⚠ {bad.sum()} 列無效，已略過" if bad.any() else ""))


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='供應商付款習慣與集中度分析')
    ap.add_argument("--payments", help='付款表，欄位：Vendor、Amount、Payment Date，可加 Due Date、Invoice Date（必填）')
    ap.add_argument("--top", default='80', help='列出佔總額頭幾多百分比嘅供應商做重點')
    ap.add_argument("--map", default="", help="欄名對照，例如 Case ID=個案號碼;Status=結果")
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--payments', a.payments),):
        if not value:
            fail(f"請填寫 {flag}")
    MAP.update(x.split("=", 1) for x in a.map.split(";") if "=" in x)
    run(a)


if __name__ == "__main__":
    main()
