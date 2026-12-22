#!/usr/bin/env python3
"""測試進度 Burndown 與預計完成日 (covers n300_py_109)

按計劃同實際每日執行數量畫 Burndown 圖，並按近期速度推算完成日期。

Input :
    --cases      個案表，欄位：Case ID、Result、Date（執行日期）（必填）
    --start      計劃開始日（必填）
    --end        計劃完成日（必填）
    --asof       計至邊日（留空就係今日）
    --days       用最近幾多個工作日計速度（預設 5）
    --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
Output:
    UAT_Burndown.xlsx，有每日剩餘數量、折線圖同預計完成日
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python uat_burndown.py --cases cases.xlsx --start start --end end

Dependencies: pandas, openpyxl
"""
import argparse
import datetime as dt
import math
import os
import re
import sys
from pathlib import Path

import pandas as pd
from openpyxl import Workbook, load_workbook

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


def verdict(v):
    """將各種寫法嘅測試結果統一做：通過、失敗、阻塞、未執行。"""
    s = txt(v).casefold()
    if s in ("pass", "passed", "ok", "通過", "合格", "p"):
        return "通過"
    if s in ("fail", "failed", "失敗", "不合格", "f"):
        return "失敗"
    if s in ("blocked", "block", "阻塞", "受阻"):
        return "阻塞"
    return "未執行"


def run(a):
    from openpyxl.chart import LineChart, Reference
    c, s, e, now = read(a.cases, "Case ID,Result,Date"), pd.Timestamp(a.start), pd.Timestamp(a.end), pd.Timestamp(a.asof) if a.asof else pd.Timestamp.today().normalize()
    if e <= s:
        fail("--end 要遲過 --start")
    n, t, done = len(c), day(c["Date"]).dt.normalize(), c["Result"].map(verdict).isin(["通過", "失敗"])
    nodate = int((done & t.isna()).sum())
    t = t[done & t.notna()]
    W = pd.bdate_range(s, e)
    D = pd.bdate_range(s, max(e, now))
    rows = []
    for i, d in enumerate(D):
        k = min(i + 1, len(W))
        rows.append({"日期": d, "計劃剩餘": round(n * (1 - k / len(W)), 1), "實際剩餘": n - int((t <= d).sum()) if d <= now else None, "當日執行": int((t == d).sum()) if d <= now else None})
    L = pd.bdate_range(end=now, periods=int(a.days))
    speed, left = int(((t >= L[0]) & (t <= now)).sum()) / len(L), n - int((t <= now).sum())
    eta = "已完成" if not left else (now + pd.offsets.BDay(math.ceil(left / speed - 1e-9))).strftime("%Y-%m-%d") if speed else "❌ 近期冇進度，未能估計"
    late = len(pd.bdate_range(e + pd.Timedelta(days=1), eta)) if left and speed and pd.Timestamp(eta) > e else 0
    rem = len(pd.bdate_range(now + pd.Timedelta(days=1), e))
    info = [{"項目": "總個案", "值": n}, {"項目": "剩餘", "值": left}, {"項目": f"近 {a.days} 日平均每日", "值": round(speed, 2)}, {"項目": "預計完成日", "值": eta}, {"項目": "比計劃遲（工作日）", "值": late}, {"項目": "要準時完成每日要做", "值": round(left / rem, 1) if rem else "❌ 冇剩餘工作日" if left else 0}]
    p = save({"Burndown": rows, "Forecast": info}, a.out, a.cases, "UAT_Burndown.xlsx")
    wb = load_workbook(p)
    ws, ch = wb["Burndown"], LineChart()
    ch.add_data(Reference(ws, min_col=2, max_col=3, min_row=1, max_row=len(rows) + 1), titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=1, min_row=2, max_row=len(rows) + 1))
    ch.title, ch.width, ch.height, ch.x_axis.number_format, ch.x_axis.delete, ch.y_axis.delete = "UAT Burndown", 26, 12, "dd/mm", False, False
    ws.add_chart(ch, "F2")
    wb.save(p)
    print(f"✅ 剩餘 {left}/{n}，近期每日 {speed:.1f} 個，預計完成：{eta}" + (f"，比計劃遲 {late} 個工作日" if late else "") + f" -> {p}" + (f"\n⚠ {nodate} 個已執行個案冇日期，未計入" if nodate else ""))


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='測試進度 Burndown 與預計完成日')
    ap.add_argument("--cases", help='個案表，欄位：Case ID、Result、Date（執行日期）（必填）')
    ap.add_argument("--start", help='計劃開始日（必填）')
    ap.add_argument("--end", help='計劃完成日（必填）')
    ap.add_argument("--asof", help='計至邊日（留空就係今日）')
    ap.add_argument("--days", default='5', help='用最近幾多個工作日計速度')
    ap.add_argument("--map", default="", help="欄名對照，例如 Case ID=個案號碼;Status=結果")
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--cases', a.cases), ('--start', a.start), ('--end', a.end),):
        if not value:
            fail(f"請填寫 {flag}")
    MAP.update(x.split("=", 1) for x in a.map.split(";") if "=" in x)
    run(a)


if __name__ == "__main__":
    main()
