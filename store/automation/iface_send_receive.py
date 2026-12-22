#!/usr/bin/env python3
"""介面傳送與接收數量核對 (covers n300_py_084)

將來源傳送紀錄同目標接收紀錄按訊息編號配對，列出遺失、重複同延遲訊息。

Input :
    --sent       來源傳送紀錄，欄位：Message ID、Time，可加 Type（必填）
    --received   目標接收紀錄，欄位：Message ID、Time，可加 Status（必填）
    --max-minutes 超過幾多分鐘當作延遲（預設 15）
    --errors     視為失敗嘅接收狀態（預設 Error;Failed;Rejected;失敗）
    --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
Output:
    Interface_Match.xlsx，工作表：Issues、All、By Type
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python iface_send_receive.py --sent sent --received received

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


def run(a):
    s, r, bad = read(a.sent, "Message ID,Time,Type?"), read(a.received, "Message ID,Time,Status?"), {x.casefold() for x in many(a.errors)}
    for d, n in ((s, "傳送"), (r, "接收")):
        d["k"], d["t"] = key(d["Message ID"]), day(d["Time"])
        if (d["k"] == "").any():
            fail(f"{n}紀錄有空白 Message ID")
    R, S, rows = {k: g for k, g in r.groupby("k", sort=False)}, {k: g for k, g in s.groupby("k", sort=False)}, []
    for k, g in S.items():
        x = R.get(k)
        first, t0 = g.iloc[0], g["t"].min()
        row = {"Message ID": k, "Type": txt(first["Type"]) or "（空白）", "傳送時間": t0, "接收時間": x["t"].min() if x is not None else None, "分鐘": None, "傳送次數": len(g), "接收次數": 0 if x is None else len(x)}
        P = ["⚠ 傳送紀錄重複"] if len(g) > 1 else []
        if x is None:
            P.append("❌ 遺失，目標冇收到")
        else:
            lag = (row["接收時間"] - t0).total_seconds() / 60 if pd.notna(row["接收時間"]) and pd.notna(t0) else None
            row["分鐘"] = round(lag, 1) if lag is not None else None
            P += (["❌ 重複接收"] if len(x) > 1 else []) + (["⚠ 時間認唔到"] if lag is None else ["⚠ 延遲"] if lag > float(a.max_minutes) else ["⚠ 接收早過傳送，檢查時區"] if lag < 0 else [])
            if x["Status"].map(txt).str.casefold().isin(bad).any():
                P.append("❌ 目標處理失敗")
        rows.append({**row, "問題": "；".join(P)})
    rows += [{"Message ID": k, "Type": "", "傳送時間": None, "接收時間": g["t"].min(), "分鐘": None, "傳送次數": 0, "接收次數": len(g), "問題": "❌ 來源冇傳送紀錄"} for k, g in R.items() if k not in S]
    f = pd.DataFrame(rows)
    b = f[f["問題"] != ""]
    g = f[f["傳送次數"] > 0].groupby("Type").agg(傳送=("Message ID", "size"), 收到=("接收次數", lambda v: int((v > 0).sum())), 平均分鐘=("分鐘", "mean"), 最長分鐘=("分鐘", "max")).reset_index()
    p = save({"Issues": b if len(b) else [{"結果": "冇問題"}], "All": f, "By Type": g}, a.out, a.sent, "Interface_Match.xlsx")
    print(f"✅ 傳送 {len(S)} 個訊息、接收 {len(R)} 個；遺失 {f['問題'].str.contains('遺失').sum()}、重複接收 {f['問題'].str.contains('重複接收').sum()}、延遲 {f['問題'].str.contains('延遲').sum()} -> {p}")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='介面傳送與接收數量核對')
    ap.add_argument("--sent", help='來源傳送紀錄，欄位：Message ID、Time，可加 Type（必填）')
    ap.add_argument("--received", help='目標接收紀錄，欄位：Message ID、Time，可加 Status（必填）')
    ap.add_argument("--max-minutes", default='15', help='超過幾多分鐘當作延遲')
    ap.add_argument("--errors", default='Error;Failed;Rejected;失敗', help='視為失敗嘅接收狀態')
    ap.add_argument("--map", default="", help="欄名對照，例如 Case ID=個案號碼;Status=結果")
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--sent', a.sent), ('--received', a.received),):
        if not value:
            fail(f"請填寫 {flag}")
    MAP.update(x.split("=", 1) for x in a.map.split(";") if "=" in x)
    run(a)


if __name__ == "__main__":
    main()
