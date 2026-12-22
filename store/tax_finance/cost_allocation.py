#!/usr/bin/env python3
"""共用成本分攤計算器 (covers n300_py_148)

按人數、面積或收入比例分攤成本，處理捨入尾差並輸出分錄草稿。

Input :
    --costs      共用成本表，欄位：Cost、Amount、Driver（分攤基準名稱），可加 Account、From Dept（必填）
    --drivers    分攤基準表：首欄 Department，其他每欄一個基準，例如 Headcount、Area、Revenue（必填）
    --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
Output:
    Cost_Allocation.xlsx，工作表：Allocation、Matrix、Journal；捨入尾差會處理，總額一定等於原成本
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python cost_allocation.py --costs costs.xlsx --drivers drivers.xlsx

Dependencies: pandas, openpyxl
"""
import argparse
import datetime as dt
import os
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
    c, v = read(a.costs, "Cost,Amount,Driver,Account?,From Dept?"), read(a.drivers, "Department")
    keyed(v, ["Department"], "分攤基準表")
    low, rows, J, amt = {x.casefold(): x for x in v.columns if x != "Department"}, [], [], num(c["Amount"])
    if amt.isna().any():
        fail(f"Amount 唔係數字：第 {'、'.join(str(i + 2) for i in c.index[amt.isna()][:10])} 列")
    for i, r in enumerate(c.to_dict("records")):
        n, k = txt(r["Cost"]), txt(r["Driver"]).casefold()
        if k not in low:
            fail(f"「{n}」用嘅基準「{txt(r['Driver'])}」唔喺分攤基準表，現有：{'、'.join(low.values())}")
        w = num(v[low[k]]).fillna(0)
        if (w < 0).any() or w.sum() <= 0:
            fail(f"基準「{low[k]}」有負數或者合計係 0")
        cents = int((Decimal(str(amt[i])) * 100).quantize(Decimal(1), ROUND_HALF_UP))
        raw = [Decimal(abs(cents)) * Decimal(str(x)) / Decimal(str(w.sum())) for x in w]
        q = [int(x) for x in raw]
        for j in sorted(range(len(q)), key=lambda j: (q[j] - raw[j], j))[:abs(cents) - sum(q)]:  # 尾差分俾小數最大嘅部門
            q[j] += 1
        for dep, x, y in zip(key(v["Department"]), w, q):
            if x or y:
                z = (y if cents >= 0 else -y) / 100
                rows.append({"Cost": n, "Driver": low[k], "Department": dep, "基準數量": x, "比例 %": round(x / w.sum() * 100, 4), "Amount": z})
                if z:
                    J.append({"科目": txt(r["Account"]) or n, "部門": dep, "借方": z if z > 0 else None, "貸方": -z if z < 0 else None, "摘要": f"分攤 {n}（{low[k]}）"})
        if cents:
            J.append({"科目": txt(r["Account"]) or n, "部門": txt(r["From Dept"]) or "共用成本", "借方": -cents / 100 if cents < 0 else None, "貸方": cents / 100 if cents > 0 else None, "摘要": f"轉出 {n}"})
    f = pd.DataFrame(rows)
    m = f.pivot_table(index="Department", columns="Cost", values="Amount", aggfunc="sum", fill_value=0, sort=False).round(2)
    m["合計"] = m.sum(axis=1).round(2)
    m = m.reset_index()
    m.loc[len(m)] = ["合計", *[round(m[x].sum(), 2) for x in m.columns[1:]]]
    p = save({"Allocation": f, "Matrix": m, "Journal": J}, a.out, a.costs, "Cost_Allocation.xlsx")
    print(f"✅ {len(c)} 項成本分攤去 {f['Department'].nunique()} 個部門，總額 {f['Amount'].sum():,.2f}（原成本 {amt.sum():,.2f}） -> {p}\nJournal 係分錄草稿，過帳前請覆核。")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='共用成本分攤計算器')
    ap.add_argument("--costs", help='共用成本表，欄位：Cost、Amount、Driver（分攤基準名稱），可加 Account、From Dept（必填）')
    ap.add_argument("--drivers", help='分攤基準表：首欄 Department，其他每欄一個基準，例如 Headcount、Area、Revenue（必填）')
    ap.add_argument("--map", default="", help="欄名對照，例如 Case ID=個案號碼;Status=結果")
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--costs', a.costs), ('--drivers', a.drivers),):
        if not value:
            fail(f"請填寫 {flag}")
    MAP.update(x.split("=", 1) for x in a.map.split(";") if "=" in x)
    run(a)


if __name__ == "__main__":
    main()
