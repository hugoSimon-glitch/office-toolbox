#!/usr/bin/env python3
"""缺陷帳齡與 SLA 逾期報告 (covers n300_py_048)

按嚴重程度計算由開單至今工作日，標示超出回應同修復時限嘅缺陷。

Input :
    --defects    缺陷表，欄位：Defect ID、Severity、Status、Created，可加 Closed、Owner、Title（必填）
    --sla        各級修復工作日上限（預設 Critical=1;High=3;Medium=10;Low=20）
    --closed     當作已完成嘅狀態（預設 Closed;Done;關閉;已關閉）
    --asof       計至邊日（留空就係今日）
    --holidays   公眾假期表，欄位：Date
    --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
Output:
    Defect_Aging.xlsx，工作表：Overdue、All、Summary；按工作日計，唔計開單當日
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python defect_aging_sla.py --defects defects.xlsx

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


def workdays(start, end, holidays=()):
    """start 之後至 end（包括 end）有幾多個工作日。"""
    days, d, end = 0, pd.Timestamp(start).normalize(), pd.Timestamp(end).normalize()
    while d < end:
        d += pd.Timedelta(days=1)
        days += d.weekday() < 5 and d not in holidays
    return days


def run(a):
    d = read(a.defects, "Defect ID,Severity,Status,Created,Closed?,Owner?,Title?")
    L = {k.strip().casefold(): float(v) for k, v in (x.split("=") for x in many(a.sla))}
    H, done = set(day(read(a.holidays, "Date")["Date"]).dropna().dt.normalize()) if a.holidays else set(), {x.casefold() for x in many(a.closed)}
    now, cr, cl, rows = pd.Timestamp(a.asof) if a.asof else pd.Timestamp.today().normalize(), day(d["Created"]), day(d["Closed"]), []
    for i, r in d.iterrows():
        fin, sev = txt(r["Status"]).casefold() in done, txt(r["Severity"])
        lim, end = L.get(sev.casefold()), cl[i] if fin else now
        if pd.isna(cr[i]):
            age, st = None, "❌ 開單日期認唔到"
        elif fin and pd.isna(end):
            age, st = None, "⚠ 已關閉但冇關閉日期"
        else:
            age = workdays(cr[i], end, H)
            st = f"⚠ 嚴重程度「{sev}」冇 SLA" if lim is None else ("❌ 已逾期" if age > lim else "⚠ 今日到期" if age == lim and not fin else "正常") if not fin else ("❌ 逾期後先關閉" if age > lim else "準時關閉")
        rows.append({"Defect ID": txt(r["Defect ID"]), "Title": txt(r["Title"]), "Severity": sev, "Status": txt(r["Status"]), "Owner": txt(r["Owner"]), "Created": cr[i], "Closed": cl[i], "工作日": age, "SLA": lim, "逾期日數": max(age - lim, 0) if age is not None and lim is not None else None, "結果": st})
    f = pd.DataFrame(rows)
    o = f[f["結果"] == "❌ 已逾期"].sort_values("逾期日數", ascending=False)
    s = pd.crosstab(f["Severity"], f["結果"].str.replace("[❌⚠] ", "", regex=True)).reset_index()
    p = save({"Overdue": o if len(o) else [{"結果": "冇逾期缺陷"}], "All": f, "Summary": s}, a.out, a.defects, "Defect_Aging.xlsx")
    print(f"✅ 計至 {now.date()}：{len(f)} 張缺陷，未關閉而逾期 {len(o)} 張 -> {p}")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='缺陷帳齡與 SLA 逾期報告')
    ap.add_argument("--defects", help='缺陷表，欄位：Defect ID、Severity、Status、Created，可加 Closed、Owner、Title（必填）')
    ap.add_argument("--sla", default='Critical=1;High=3;Medium=10;Low=20', help='各級修復工作日上限')
    ap.add_argument("--closed", default='Closed;Done;關閉;已關閉', help='當作已完成嘅狀態')
    ap.add_argument("--asof", help='計至邊日（留空就係今日）')
    ap.add_argument("--holidays", help='公眾假期表，欄位：Date')
    ap.add_argument("--map", default="", help="欄名對照，例如 Case ID=個案號碼;Status=結果")
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--defects', a.defects),):
        if not value:
            fail(f"請填寫 {flag}")
    MAP.update(x.split("=", 1) for x in a.map.split(";") if "=" in x)
    run(a)


if __name__ == "__main__":
    main()
