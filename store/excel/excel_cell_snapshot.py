#!/usr/bin/env python3
"""多份 Excel 指定範圍快照存檔 (covers n300_py_131)

按設定抄低多份工作簿嘅重要格仔，每日加一列，方便追蹤數字幾時改變。

Input :
    --cells      設定表，欄位：Label、File、Sheet、Cell（File 可以係相對設定表嘅路徑）（必填）
    --log        累積紀錄檔，每次執行加一列（預設 Cell_Snapshot_Log.xlsx）
    --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
Output:
    更新累積紀錄檔（工作表 Log），並顯示同上次比較有邊啲數字改變
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python excel_cell_snapshot.py --cells cells.xlsx

Dependencies: pandas, openpyxl
"""
import argparse
import datetime as dt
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


def to_num(v):
    """單一值轉數字，轉唔到就係 None。"""
    n = num(pd.Series([v], dtype=object))[0]
    return None if n != n else float(n)


def same(x, y, tol=0.0):
    """兩個值係咪一樣：數字睇容忍值，日期睇日子，其他睇文字；001 同 1 當作唔同。"""
    s, t = txt(x), txt(y)
    if s == t:
        return True
    if not s or not t:
        return False
    if isinstance(x, (dt.datetime, pd.Timestamp)) or isinstance(y, (dt.datetime, pd.Timestamp)):
        d = day(pd.Series([x, y], dtype=object))
        return bool(d.notna().all() and d[0] == d[1])
    if re.match(r"-?0\d", s) or re.match(r"-?0\d", t):
        return False
    p, q = to_num(x), to_num(y)
    return p is not None and q is not None and abs(p - q) <= tol + 1e-9


def show(v):
    """報告用文字：日期只顯示日子。"""
    return f"{v:%Y-%m-%d}" if isinstance(v, (dt.datetime, pd.Timestamp)) and not pd.isna(v) and v == v.normalize() else txt(v)


def run(a):
    s, base = read(a.cells, "Label,File,Sheet,Cell"), Path(a.cells).resolve().parent
    L = Path(a.log) if Path(a.log).is_absolute() else Path(os.environ.get("PYSTORE_DATA_OUT") or base) / Path(a.log).name
    if key(s["Label"]).duplicated().any() or (key(s["Label"]) == "").any():
        fail("Label 唔可以空白或者重複")
    B, now, bad, stale = {}, {}, [], []
    for r in s.to_dict("records"):
        n, f = txt(r["Label"]), base / txt(r["File"])
        try:
            if f not in B:
                B[f] = load_workbook(f, data_only=True)
            v = B[f][txt(r["Sheet"])][txt(r["Cell"])].value
            if v is None:
                stale.append(n)
            now[n] = show(v) if isinstance(v, (dt.datetime, dt.date)) else v
        except Exception as e:
            bad.append(f"{n}（{type(e).__name__}）")
            now[n] = "❌ 讀唔到"
    for b in B.values():
        b.close()
    if L.exists():
        wb = load_workbook(L)
        if "Log" not in wb.sheetnames or wb["Log"]["A1"].value != "時間":
            fail(f"{L.name} 唔係呢個工具產生嘅紀錄檔")
        ws = wb["Log"]
    else:
        wb = Workbook()
        ws = wb.active
        ws.title, ws["A1"], ws.freeze_panes = "Log", "時間", "B2"
    head = [c.value for c in ws[1]]
    prev = dict(zip(head, [c.value for c in ws[ws.max_row]])) if ws.max_row > 1 else {}
    for n in now:
        if n not in head:
            head.append(n)
            ws.cell(1, len(head), n)
    ws.append([f"{dt.datetime.now():%Y-%m-%d %H:%M:%S}", *[now.get(h) for h in head[1:]]])
    for c in ws[ws.max_row]:
        if isinstance(c.value, str) and c.data_type == "f":
            c.data_type = "s"
    L.parent.mkdir(parents=True, exist_ok=True)
    tmp = L.with_name(L.stem + ".tmp.xlsx")
    wb.save(tmp)
    try:
        os.replace(tmp, L)
    except PermissionError:
        tmp.unlink()
        fail(f"{L.name} 開緊，請先閂咗佢再試")
    ch = [n for n in now if n in prev and not same(prev[n], now[n], 1e-9)]
    for n in ch:
        print(f"  {n}：{prev[n]} → {now[n]}")
    print(f"✅ 已記錄 {len(now)} 個數字，改變 {len(ch)} 個，累積 {ws.max_row - 1} 次 -> {L}")
    if stale:
        print(f"⚠ 冇值（公式檔要先用 Excel 打開儲存一次）：{'、'.join(stale[:10])}")
    if bad:
        print(f"❌ 讀唔到：{'、'.join(bad[:10])}")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='多份 Excel 指定範圍快照存檔')
    ap.add_argument("--cells", help='設定表，欄位：Label、File、Sheet、Cell（File 可以係相對設定表嘅路徑）（必填）')
    ap.add_argument("--log", default='Cell_Snapshot_Log.xlsx', help='累積紀錄檔，每次執行加一列')
    ap.add_argument("--map", default="", help="欄名對照，例如 Case ID=個案號碼;Status=結果")
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--cells', a.cells),):
        if not value:
            fail(f"請填寫 {flag}")
    MAP.update(x.split("=", 1) for x in a.map.split(";") if "=" in x)
    run(a)


if __name__ == "__main__":
    main()
