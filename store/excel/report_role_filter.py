#!/usr/bin/env python3
"""報表權限過濾結果核對 (covers n300_py_088)

比較不同角色匯出同一報表嘅公司、部門同列數，確認只見到獲授權資料。

Input :
    --folder     各角色匯出檔資料夾，檔名就係角色名稱（必填）
    --matrix     授權表，欄位：Role、Company，可加 Department（多個用 ; 分隔，* 代表全部）（必填）
    --full       完整報表（用嚟核對應該見到幾多列）
    --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
Output:
    Role_Filter_Check.xlsx，工作表：Summary、Unauthorised Rows、Missing Rows
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python report_role_filter.py --folder folder --matrix matrix.xlsx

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


def many(v):
    """將 A;B,C 或者換行分隔文字拆成清單。"""
    return [x.strip() for x in re.split(r"[;,、，；\n]+", txt(v)) if x.strip()]


def files(folder, *exts, deep=True):
    d = Path(folder or ".")
    if not d.is_dir():
        fail(f"搵唔到資料夾：{folder}")
    hits = sorted(p for p in (d.rglob("*") if deep else d.glob("*")) if p.is_file() and not p.name.startswith("~$")
                  and (not exts or p.suffix.lower() in exts))
    if not hits:
        fail(f"{d} 入面冇{'、'.join(exts)}檔案" if exts else f"{d} 入面冇檔案")
    return hits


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
    m = read(a.matrix, "Role,Company,Department?")
    A = {}
    for r in m.to_dict("records"):
        A.setdefault(txt(r["Role"]).casefold(), []).append(({x.casefold() for x in many(r["Company"])}, {x.casefold() for x in many(r["Department"])} or {"*"}))
    def allowed(rules, r):
        c, d = txt(r["Company"]).casefold(), txt(r["Department"]).casefold()
        return any(("*" in x or c in x) and ("*" in y or d in y) for x, y in rules)
    full = read(a.full, "Company,Department?") if a.full else None
    S, bad, miss, seen = [], [], [], set()
    for f in files(a.folder, ".xlsx", ".xlsm", ".csv", deep=False):
        if a.full and f.resolve() == Path(a.full).resolve() or f.resolve() == Path(a.matrix).resolve():
            continue
        k, d = f.stem.casefold(), read(f, "Company,Department?")
        seen.add(k)
        if k not in A:
            S.append({"Role": f.stem, "列數": len(d), "應見列數": None, "未授權列": None, "缺少列": None, "結果": "❌ 授權表冇呢個角色"})
            continue
        b = [i for i, r in enumerate(d.to_dict("records")) if not allowed(A[k], r)]
        bad += [{"Role": f.stem, "Excel 列": i + 2, "Company": txt(d["Company"][i]), "Department": txt(d["Department"][i]), "問題": "❌ 未獲授權"} for i in b]
        want = lost = None
        if full is not None:
            cols = [c for c in full.columns if c in d.columns]
            sig = lambda z: collections.Counter(tuple(show(r[c]) for c in cols) for r in z)
            E = [r for r in full.to_dict("records") if allowed(A[k], r)]
            want, gone = len(E), sig(E) - sig(d.to_dict("records"))
            lost = sum(gone.values())
            miss += [{"Role": f.stem, **dict(zip(cols, t)), "缺少次數": n} for t, n in gone.items()]
        S.append({"Role": f.stem, "列數": len(d), "應見列數": want, "未授權列": len(b), "缺少列": lost, "結果": "❌ 見到未授權資料" if b else "❌ 少咗資料" if lost else "通過"})
    S += [{"Role": txt(r), "列數": None, "應見列數": None, "未授權列": None, "缺少列": None, "結果": "⚠ 冇匯出檔"} for r in dict.fromkeys(m["Role"]) if txt(r).casefold() not in seen]
    e = [{"結果": "冇"}]
    p = save({"Summary": S, "Unauthorised Rows": bad or e, "Missing Rows": miss or e}, a.out, a.matrix, "Role_Filter_Check.xlsx")
    print(f"✅ {len(S)} 個角色，{sum(x['結果'] == '通過' for x in S)} 個通過；未授權 {len(bad)} 列，缺少 {len(miss)} 種資料 -> {p}")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='報表權限過濾結果核對')
    ap.add_argument("--folder", help='各角色匯出檔資料夾，檔名就係角色名稱（必填）')
    ap.add_argument("--matrix", help='授權表，欄位：Role、Company，可加 Department（多個用 ; 分隔，* 代表全部）（必填）')
    ap.add_argument("--full", help='完整報表（用嚟核對應該見到幾多列）')
    ap.add_argument("--map", default="", help="欄名對照，例如 Case ID=個案號碼;Status=結果")
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--folder', a.folder), ('--matrix', a.matrix),):
        if not value:
            fail(f"請填寫 {flag}")
    MAP.update(x.split("=", 1) for x in a.map.split(";") if "=" in x)
    run(a)


if __name__ == "__main__":
    main()
