#!/usr/bin/env python3
"""庫存數量與成本遷移核對 (covers n300_py_066)

按倉庫、產品同批號比較數量、單位成本同總值，列出負庫存同零成本項目。

Input :
    --old        舊系統庫存表，欄位：Warehouse、Item、Qty、Unit Cost，可加 Batch、Value（必填）
    --new        新系統庫存表，欄位同上（必填）
    --xref       產品對照表，欄位：Old Item、New Item（編號冇改就留空）
    --tol        容忍差額（預設 0.01）
    --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
Output:
    Inventory_Check.xlsx，工作表：Check、By Warehouse、Exceptions（負庫存同零成本）
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python mig_inventory.py --old old.xlsx --new new.xlsx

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
    K, tol = ["Warehouse", "Item", "Batch"], float(a.tol)
    def load(f):
        d = read(f, "Warehouse,Item,Qty,Unit Cost,Batch?,Value?")
        for c in ("Qty", "Unit Cost", "Value"):
            d[c] = num(d[c])
        if d["Qty"].isna().any():
            fail(f"{Path(f).name} 有 Qty 唔係數字，第 {'、'.join(str(i + 2) for i in d.index[d['Qty'].isna()][:10])} 列")
        d["Value"] = d["Value"].fillna(d["Qty"] * d["Unit Cost"].fillna(0))
        for c in K:
            d[c] = key(d[c])
        return d
    o, n = load(a.old), load(a.new)
    if a.xref:
        X = {k: txt(r["New Item"]) for k, r in keyed(read(a.xref, "Old Item,New Item"), ["Old Item"], "對照表").items()}
        o["Item"] = [X.get(v) or f"（未對照）{v}" for v in o["Item"]]
    m = o.groupby(K)[["Qty", "Value"]].sum().join(n.groupby(K)[["Qty", "Value"]].sum(), how="outer", lsuffix=" 舊", rsuffix=" 新")
    only_new, only_old = m["Qty 舊"].isna(), m["Qty 新"].isna()
    m = m.fillna(0).round(6)
    for s in ("舊", "新"):
        m[f"單位成本 {s}"] = (m[f"Value {s}"] / m[f"Qty {s}"].where(m[f"Qty {s}"] != 0)).round(6)
    m["數量差"], m["總值差"] = (m["Qty 新"] - m["Qty 舊"]).round(6), (m["Value 新"] - m["Value 舊"]).round(2)
    res = []
    for i, r in m.iterrows():
        P = ["❌ 新系統多出"] if only_new[i] else ["❌ 新系統缺少"] if only_old[i] else (["❌ 數量唔同"] if abs(r["數量差"]) > 1e-6 else []) + (["❌ 總值唔同"] if abs(r["總值差"]) > tol + 1e-9 else [])
        res.append("；".join(P) or "通過")
    m["結果"] = res
    m = m.reset_index()
    w = m.groupby("Warehouse")[["Qty 舊", "Qty 新", "Value 舊", "Value 新", "總值差"]].sum().round(2).reset_index()
    ex = [{**{c: r[c] for c in K}, "Qty": r["Qty"], "Unit Cost": r["Unit Cost"], "問題": q} for r in n.to_dict("records") for q in (["❌ 負庫存"] if r["Qty"] < 0 else []) + (["⚠ 有數量但零成本"] if r["Qty"] and not r["Value"] else [])]
    p = save({"Check": m, "By Warehouse": w, "Exceptions": ex or [{"結果": "冇"}]}, a.out, a.new, "Inventory_Check.xlsx")
    print(f"✅ {len(m)} 個庫存組合，{(m['結果'] != '通過').sum()} 個有差異；負庫存或零成本 {len(ex)} 項 -> {p}")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='庫存數量與成本遷移核對')
    ap.add_argument("--old", help='舊系統庫存表，欄位：Warehouse、Item、Qty、Unit Cost，可加 Batch、Value（必填）')
    ap.add_argument("--new", help='新系統庫存表，欄位同上（必填）')
    ap.add_argument("--xref", help='產品對照表，欄位：Old Item、New Item（編號冇改就留空）')
    ap.add_argument("--tol", default='0.01', help='容忍差額')
    ap.add_argument("--map", default="", help="欄名對照，例如 Case ID=個案號碼;Status=結果")
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--old', a.old), ('--new', a.new),):
        if not value:
            fail(f"請填寫 {flag}")
    MAP.update(x.split("=", 1) for x in a.map.split(";") if "=" in x)
    run(a)


if __name__ == "__main__":
    main()
