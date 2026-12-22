#!/usr/bin/env python3
"""決策表轉測試個案 (covers n300_py_005)

讀取條件同動作決策表，每條規則變一個個案，並檢查有冇重複、矛盾或者漏咗嘅條件組合。

Input :
    --table      決策表，條件欄名以 C: 開頭，動作欄名以 A: 開頭，- 代表任何值（必填）
    --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
Output:
    UAT_Decision.xlsx，工作表：Cases、Problems（重複、矛盾、漏咗嘅組合）
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python uat_decision_table.py --table table.xlsx

Dependencies: pandas, openpyxl
"""
import argparse
import datetime as dt
import itertools
import math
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


def run(a):
    d = read(a.table)
    C, A = [c for c in d.columns if c.upper().startswith("C:")], [c for c in d.columns if c.upper().startswith("A:")]
    if not C or not A:
        fail("要有最少一個 C: 條件欄同一個 A: 動作欄，例如 C:金額大過一萬、A:要批核")
    rules = [([txt(r[c]) or "-" for c in C], [txt(r[c]) for c in A]) for r in d.to_dict("records")]
    def values(i):
        v = {r[0][i] for r in rules} - {"-"}
        for x, y in (("Y", "N"), ("Yes", "No"), ("是", "否"), ("True", "False")):
            if v and v <= {x, y}:
                v = {x, y}  # 只寫咗一邊都要檢查另一邊
        return sorted(v) or ["-"]
    vals = [values(i) for i in range(len(C))]
    if math.prod(map(len, vals)) > 50000:
        fail("條件組合超過 50,000 個，請拆細決策表")
    prob, hit = {}, lambda cond, combo: all(x in ("-", y) for x, y in zip(cond, combo))
    missing = []
    for combo in itertools.product(*vals):
        m = [i for i, r in enumerate(rules) if hit(r[0], combo)]
        if not m:
            missing.append({"問題": "❌ 漏咗組合", "規則": "", "內容": "，".join(f"{c[2:]}={v}" for c, v in zip(C, combo))})
        for i, j in itertools.combinations(m, 2):
            same = rules[i][1] == rules[j][1]
            prob.setdefault((i, j), {"問題": "⚠ 重複規則" if same else "❌ 矛盾規則", "規則": f"{i + 1} 同 {j + 1}", "內容": "例如 " + "，".join(f"{c[2:]}={v}" for c, v in zip(C, combo))})
    cases = [{"Case ID": f"DT-{i:03d}", "規則": i, "條件": "；".join(f"{c[2:]}={v if v != '-' else '任何值'}" for c, v in zip(C, r[0])), "Expected": "；".join(f"{c[2:]}={v}" for c, v in zip(A, r[1]) if v), "Result": ""} for i, r in enumerate(rules, 1)]
    issues = [*prob.values(), *missing]
    p = save({"Cases": cases, "Problems": issues or [{"結果": "冇重複、矛盾或者漏咗嘅組合"}]}, a.out, a.table, "UAT_Decision.xlsx")
    print(f"✅ {len(rules)} 條規則；重複或矛盾 {len(prob)} 對，漏咗組合 {len(missing)} 個 -> {p}")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='決策表轉測試個案')
    ap.add_argument("--table", help='決策表，條件欄名以 C: 開頭，動作欄名以 A: 開頭，- 代表任何值（必填）')
    ap.add_argument("--map", default="", help="欄名對照，例如 Case ID=個案號碼;Status=結果")
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--table', a.table),):
        if not value:
            fail(f"請填寫 {flag}")
    MAP.update(x.split("=", 1) for x in a.map.split(";") if "=" in x)
    run(a)


if __name__ == "__main__":
    main()
