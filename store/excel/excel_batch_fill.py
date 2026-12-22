#!/usr/bin/env python3
"""Excel 批次填表機（一列資料一份表） (covers n300_py_132)

讀取名單同欄位位置對照表，將每列填入指定 Excel 範本並按編號另存。

Input :
    --data       資料表，每列填一份表（必填）
    --template   Excel 範本檔（xlsx / xlsm）（必填）
    --cells      位置對照表，欄位：Field（資料欄名）、Cell，可加 Sheet（必填）
    --name-col   用邊一欄做檔名（必填）
    --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
Output:
    Filled_Forms 資料夾，每列一份；保留範本格式同公式
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python excel_batch_fill.py --data data.xlsx --template template.xlsx --cells cells.xlsx --name-col name-col.xlsx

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


def to_num(v):
    """單一值轉數字，轉唔到就係 None。"""
    n = num(pd.Series([v], dtype=object))[0]
    return None if n != n else float(n)


def show(v):
    """報告用文字：日期只顯示日子。"""
    return f"{v:%Y-%m-%d}" if isinstance(v, (dt.datetime, pd.Timestamp)) and not pd.isna(v) and v == v.normalize() else txt(v)


def run(a):
    d, m = read(a.data, a.name_col), read(a.cells, "Field,Cell,Sheet?")
    if not Path(a.template).is_file():
        fail(f"搵唔到範本：{a.template}")
    vba, low = Path(a.template).suffix.lower() == ".xlsm", {c.casefold(): c for c in d.columns}
    wb, M = load_workbook(a.template, keep_vba=vba), []
    for r in m.to_dict("records"):
        f, c, s = txt(r["Field"]), txt(r["Cell"]).upper().replace("$", ""), txt(r["Sheet"]) or wb.sheetnames[0]
        if f.casefold() not in low:
            fail(f"資料表冇「{f}」欄")
        if s not in wb.sheetnames:
            fail(f"範本冇工作表「{s}」")
        if not re.fullmatch(r"[A-Z]{1,3}\d+", c):
            fail(f"{f} 嘅 Cell「{c}」唔啱")
        g = next((g for g in wb[s].merged_cells.ranges if c in g), None)
        M.append((low[f.casefold()], s, g.start_cell.coordinate if g else c))
        if wb[s][M[-1][2]].data_type == "f":
            print(f"⚠ {s}!{M[-1][2]} 喺範本係公式，會被資料取代")
    if not M:
        fail("位置對照表冇內容")
    root = out_path(a.out, a.data, "Filled_Forms")
    root.mkdir(parents=True)
    n, blank = 0, collections.Counter()
    for i, r in enumerate(d.to_dict("records")):
        wb = load_workbook(a.template, keep_vba=vba)
        for f, s, c in M:
            v = None if not txt(r[f]) else r[f]
            blank[f] += v is None
            if Path(a.data).suffix.lower() == ".csv" and isinstance(v, str) and re.fullmatch(r"-?(0|[1-9]\d{0,14})(\.\d+)?", v):
                v = to_num(v)  # CSV 冇分類型；有前置零嘅編號仍然當文字
            cell = wb[s][c]
            cell.value = v.to_pydatetime() if isinstance(v, pd.Timestamp) else v
            if cell.data_type == "f":
                cell.data_type = "s"
        name = re.sub(r'[\\/:*?"<>|\s]+', "_", show(r[a.name_col])) or f"第{i + 2}列"
        wb.save(out_path(root / f"{name}{Path(a.template).suffix.lower()}", None, ""))
        n += 1
    print(f"✅ 已填 {n} 份 -> {root}")
    if any(blank.values()):
        print("⚠ 有空白資料：" + "、".join(f"{k} {v} 份" for k, v in blank.items() if v))


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='Excel 批次填表機（一列資料一份表）')
    ap.add_argument("--data", help='資料表，每列填一份表（必填）')
    ap.add_argument("--template", help='Excel 範本檔（xlsx / xlsm）（必填）')
    ap.add_argument("--cells", help='位置對照表，欄位：Field（資料欄名）、Cell，可加 Sheet（必填）')
    ap.add_argument("--name-col", help='用邊一欄做檔名（必填）')
    ap.add_argument("--map", default="", help="欄名對照，例如 Case ID=個案號碼;Status=結果")
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--data', a.data), ('--template', a.template), ('--cells', a.cells), ('--name-col', a.name_col),):
        if not value:
            fail(f"請填寫 {flag}")
    MAP.update(x.split("=", 1) for x in a.map.split(";") if "=" in x)
    run(a)


if __name__ == "__main__":
    main()
