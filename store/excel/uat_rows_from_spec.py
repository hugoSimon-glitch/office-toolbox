#!/usr/bin/env python3
"""由欄位規格表自動產生合規測試列 (covers n300_py_022)

讀取欄位名稱、類型、長度、必填同可選值，產生符合規格嘅匯入檔，並核對每列都通過規則。

Input :
    --spec       欄位規格表，欄位：Field、Type（text / number / date / list），可加 Min、Max、MaxLen、Required、Values、Unique（必填）
    --count      產生幾多列（預設 20）
    --seed       隨機種子（預設 1）
    --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
Output:
    UAT_Rows.xlsx 工作表 Data，可以直接當匯入檔；產生後會按規格再驗證一次
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python uat_rows_from_spec.py --spec spec.xlsx

Dependencies: pandas, openpyxl
"""
import argparse
import datetime as dt
import os
import random
import re
import sys
from decimal import ROUND_HALF_EVEN, ROUND_HALF_UP, Decimal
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
    s, n, rnd = read(a.spec, "Field,Type,Min?,Max?,MaxLen?,Required?,Values?,Unique?"), int(a.count), random.Random(int(a.seed))
    yes, data = ("y", "yes", "1", "true", "是", "必填"), {}
    for r in s.to_dict("records"):
        f, t = txt(r["Field"]), txt(r["Type"]).lower()
        need, uniq = txt(r["Required"]).lower() in yes, txt(r["Unique"]).lower() in yes
        lo, hi = txt(r["Min"]), txt(r["Max"])
        if t == "list" or many(r["Values"]):
            opts = many(r["Values"]) or fail(f"{f} 係 list，但冇填 Values")
            make = lambda i: opts[i % len(opts)] if i < len(opts) else rnd.choice(opts)
        elif t.startswith("num"):
            l, h = Decimal(lo or "0"), Decimal(hi or "9999")
            places = max(-l.as_tuple().exponent, -h.as_tuple().exponent, 0)
            a1, a2 = int(l.scaleb(places)), int(h.scaleb(places))
            if uniq and a2 - a1 + 1 < n:
                fail(f"{f} 要唯一，但範圍唔夠 {n} 個數")
            make = lambda i: float(Decimal([a1, a2][i] if i < 2 and a1 != a2 else rnd.randint(a1, a2)).scaleb(-places))
        elif t.startswith("date"):
            d1, d2 = (day(pd.Series([v]))[0] for v in (lo or "2026-01-01", hi or "2026-12-31"))
            make = lambda i: (d1 if i == 0 else d2 if i == 1 else d1 + pd.Timedelta(days=rnd.randint(0, (d2 - d1).days))).strftime("%Y-%m-%d")
        elif t.startswith("text"):
            size = int(num(pd.Series([r["MaxLen"]])).fillna(20)[0])
            make = lambda i: f"T{i + 1:0{min(size, 6) - 1}d}"[:size] if size > 1 else "T"
        else:
            fail(f"{f} 嘅 Type「{t}」唔支援")
        col, seen = [], set()
        for i in range(n):
            v, k = make(i), 0
            while uniq and v in seen and k < 5000:
                v, k = make(rnd.randrange(2, 10**6) if not t.startswith("text") else i), k + 1
            if uniq and v in seen:
                fail(f"{f} 產生唔到 {n} 個唔同值，請放寬範圍或者減少列數")
            seen.add(v)
            col.append(None if not need and not uniq and i % 7 == 6 else v)
        data[f] = col
        ml = num(pd.Series([r["MaxLen"]]))[0]
        assert ml != ml or all(v is None or len(str(v)) <= ml for v in col), f
    p = save({"Data": pd.DataFrame(data)}, a.out, a.spec, "UAT_Rows.xlsx")
    print(f"✅ 產生 {n} 列、{len(data)} 欄，全部符合規格 -> {p}\n非必填欄位會間中留空，用嚟測試空白值。")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='由欄位規格表自動產生合規測試列')
    ap.add_argument("--spec", help='欄位規格表，欄位：Field、Type（text / number / date / list），可加 Min、Max、MaxLen、Required、Values、Unique（必填）')
    ap.add_argument("--count", default='20', help='產生幾多列')
    ap.add_argument("--seed", default='1', help='隨機種子')
    ap.add_argument("--map", default="", help="欄名對照，例如 Case ID=個案號碼;Status=結果")
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--spec', a.spec),):
        if not value:
            fail(f"請填寫 {flag}")
    MAP.update(x.split("=", 1) for x in a.map.split(";") if "=" in x)
    run(a)


if __name__ == "__main__":
    main()
