#!/usr/bin/env python3
"""故意錯誤資料包產生器（負面測試） (covers n300_py_018)

由一份正確匯入檔產生多個錯誤版本，例如缺欄、錯日期、負數、超長文字，並附每檔預期錯誤說明。

Input :
    --good       一份可以成功匯入嘅正確檔案（Excel 或 CSV）（必填）
    --required   必填欄位，用 ; 分隔（留空就用冇空白嘅欄位）
    --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
Output:
    UAT_Bad_Data 資料夾，每個檔案只有一種錯誤，另有 00_Manifest.xlsx 說明預期錯誤
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python uat_bad_data_pack.py --good good.xlsx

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
    d = read(a.good).astype(object)
    if d.empty:
        fail("正確檔案最少要有一列資料")
    req = many(a.required) or [c for c in d.columns if (key(d[c]) != "").all()]
    wrong = [c for c in req if c not in d.columns]
    if wrong:
        fail("搵唔到必填欄位：" + "、".join(wrong))
    if not req:
        fail("搵唔到必填欄位，請用 --required 指明")
    is_num = [c for c in d.columns if num(d[c]).notna().all() and not key(d[c]).str.match(r"0\d").any()]
    is_day = [c for c in d.columns if c not in is_num and day(d[c]).notna().all()]
    is_txt = [c for c in d.columns if c not in is_num + is_day]
    packs = []
    def cell(name, col, value, why):
        x = d.copy()
        x.loc[0, col] = value
        packs.append((name, x, f"第 2 列「{col}」", why))
    packs.append(("missing_column", d.drop(columns=req[0]), f"冇「{req[0]}」欄", "提示欠缺必要欄位"))
    packs.append(("renamed_column", d.rename(columns={req[0]: req[0] + "_X"}), f"「{req[0]}」改咗名", "提示欄名唔正確"))
    for c in req:
        cell(f"blank_{c}", c, None, f"提示「{c}」必填")
    for c in is_num:
        cell(f"text_in_{c}", c, "ABC", f"提示「{c}」要係數字")
        cell(f"negative_{c}", c, -abs(num(d[c])[0] or 1), f"按規格拒絕或者接受負數（請確認「{c}」規則）")
    for c in is_day:
        cell(f"bad_date_{c}", c, "2026-02-30", f"提示「{c}」日期無效")
    for c in is_txt:
        cell(f"too_long_{c}", c, "X" * 1000, f"提示「{c}」太長")
    packs.append(("duplicate_row", pd.concat([d, d.iloc[[0]]], ignore_index=True), "最後一列同第 2 列重複", "提示重複資料"))
    packs.append(("empty_file", d.iloc[0:0], "只有標題，冇資料", "提示檔案冇資料"))
    root, ext = out_path(a.out, a.good, "UAT_Bad_Data"), Path(a.good).suffix.lower()
    root.mkdir(parents=True)
    rows = []
    for i, (name, x, where, why) in enumerate(packs, 1):
        f = root / f"{i:02d}_{re.sub(r'[^0-9A-Za-z_一-鿿]+', '_', name)}{'.csv' if ext in ('.csv', '.txt') else '.xlsx'}"
        x.to_csv(f, index=False, encoding="utf-8-sig") if f.suffix == ".csv" else x.to_excel(f, index=False)
        rows.append({"檔案": f.name, "錯誤位置": where, "Expected": why + "，而且冇資料寫入", "Actual": "", "Result": ""})
    save({"Manifest": rows}, root / "00_Manifest.xlsx", a.good, "")
    print(f"✅ 產生 {len(rows)} 個錯誤檔 -> {root}")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='故意錯誤資料包產生器（負面測試）')
    ap.add_argument("--good", help='一份可以成功匯入嘅正確檔案（Excel 或 CSV）（必填）')
    ap.add_argument("--required", help='必填欄位，用 ; 分隔（留空就用冇空白嘅欄位）')
    ap.add_argument("--map", default="", help="欄名對照，例如 Case ID=個案號碼;Status=結果")
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--good', a.good),):
        if not value:
            fail(f"請填寫 {flag}")
    MAP.update(x.split("=", 1) for x in a.map.split(";") if "=" in x)
    run(a)


if __name__ == "__main__":
    main()
