#!/usr/bin/env python3
"""現金流預測準確度回顧 (covers n300_py_145)

比較每週預測同實際收支，計算誤差同偏向，搵出最常估錯嘅類別。

Input :
    --data       預測對實際表，欄位：Week、Category、Forecast、Actual（收入正數、支出負數）（必填）
    --tol        誤差百分之幾內當作準確（預設 10）
    --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
Output:
    Cash_Forecast_Review.xlsx，工作表：By Category、By Week、Largest Misses
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python cash_forecast_review.py --data data.xlsx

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
    d = read(a.data, "Week,Category,Forecast,Actual")
    d["f"], d["a"] = num(d["Forecast"]), num(d["Actual"])
    wait = d["a"].isna()
    if d["f"].isna().any():
        fail(f"Forecast 有空白或者唔係數字：第 {'、'.join(str(i + 2) for i in d.index[d['f'].isna()][:10])} 列")
    d = d[~wait].copy()
    if d.empty:
        fail("冇一列有 Actual")
    d["Week"], d["Category"], d["e"] = d["Week"].map(show), key(d["Category"]).replace("", "（空白）"), d["a"] - d["f"]
    def score(g):
        act, err, abse = g["a"].abs().sum(), g["e"].sum(), g["e"].abs().sum()
        w = abse / act * 100 if act else None
        hit = ((g["e"].abs() <= g["a"].abs() * float(a.tol) / 100 + 1e-9)).mean() * 100
        pos, neg = int((g["e"] > 0).sum()), int((g["e"] < 0).sum())
        lean = "現金成日好過預測" if pos >= 3 * max(neg, 1) and pos > 2 else "❌ 現金成日差過預測" if neg >= 3 * max(pos, 1) and neg > 2 else "冇明顯偏向"
        return {"筆數": len(g), "預測": round(g["f"].sum(), 2), "實際": round(g["a"].sum(), 2), "淨差額": round(err, 2), "絕對差額": round(abse, 2), "加權誤差 %": round(w, 1) if w is not None else None, "準確比率 %": round(hit, 1), "偏向": lean}
    C = sorted(({"Category": c, **score(g)} for c, g in d.groupby("Category")), key=lambda r: -r["絕對差額"])
    W, run = [], 0
    for w, g in d.groupby("Week", sort=False):
        r = score(g)
        run += r["淨差額"]
        r.pop("偏向")
        W.append({"Week": w, **r, "累計淨差額": round(run, 2)})
    m = d.reindex(d["e"].abs().sort_values(ascending=False).index).head(20)[["Week", "Category", "f", "a", "e"]].rename(columns={"f": "Forecast", "a": "Actual", "e": "差額"})
    m["原因"] = ""
    p = save({"By Category": C, "By Week": W, "Largest Misses": m}, a.out, a.data, "Cash_Forecast_Review.xlsx")
    o = score(d)
    print(f"✅ {len(W)} 個星期：整體加權誤差 {o['加權誤差 %']}%，淨差額 {o['淨差額']:,.2f}；估得最錯嘅係「{C[0]['Category']}」 -> {p}" + (f"\n⚠ {wait.sum()} 列未有實際數，冇計入" if wait.any() else ""))


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='現金流預測準確度回顧')
    ap.add_argument("--data", help='預測對實際表，欄位：Week、Category、Forecast、Actual（收入正數、支出負數）（必填）')
    ap.add_argument("--tol", default='10', help='誤差百分之幾內當作準確')
    ap.add_argument("--map", default="", help="欄名對照，例如 Case ID=個案號碼;Status=結果")
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--data', a.data),):
        if not value:
            fail(f"請填寫 {flag}")
    MAP.update(x.split("=", 1) for x in a.map.split(";") if "=" in x)
    run(a)


if __name__ == "__main__":
    main()
