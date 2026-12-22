#!/usr/bin/env python3
"""多輪試遷移結果比較表 (covers n300_py_071)

將每輪列數、錯誤數同差額並排，顯示改善或者倒退嘅資料範圍。

Input :
    --rounds     各輪結果表，欄位：Round、Table、Rows、Errors，可加 Expected Rows、Difference（必填）
    --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
Output:
    Migration_Rounds.xlsx，工作表：Compare（最近兩輪改善或倒退）、Errors、Rows
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python mig_round_compare.py --rounds rounds.xlsx

Dependencies: pandas, openpyxl
"""
import argparse
import collections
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


def run(a):
    d = read(a.rounds, "Round,Table,Rows,Errors,Expected Rows?,Difference?")
    for c in ("Rows", "Errors", "Expected Rows", "Difference"):
        d[c] = num(d[c])
    d["Round"], d["Table"] = key(d["Round"]), key(d["Table"])
    if d.duplicated(["Round", "Table"]).any():
        fail("同一輪同一個 Table 有重複列，請先合併")
    R = list(dict.fromkeys(d["Round"]))
    if len(R) < 2:
        fail("最少要有兩輪結果")
    d["Errors"], d["Difference"] = d["Errors"].fillna(0), d["Difference"].fillna(d["Rows"] - d["Expected Rows"])
    d["錯誤率"] = d["Errors"] / (d["Rows"].fillna(0) + d["Errors"]).replace(0, float("nan")) * 100
    P = {c: d.pivot(index="Table", columns="Round", values=c)[R] for c in ("Rows", "Errors", "Difference", "錯誤率")}
    x, y, rows = R[-2], R[-1], []
    for t in dict.fromkeys(d["Table"]):
        e1, e2, d1, d2 = P["Errors"].at[t, x], P["Errors"].at[t, y], abs(P["Difference"].at[t, x]), abs(P["Difference"].at[t, y])
        d1, d2 = (0 if pd.isna(v) else v for v in (d1, d2))
        if pd.isna(e2):
            st = "⚠ 最近一輪冇資料"
        elif pd.isna(e1):
            st = "新增範圍"
        else:
            worse, better = e2 > e1 or d2 > d1, e2 < e1 or d2 < d1
            st = "⚠ 錯誤同差額一升一跌" if worse and better else "❌ 倒退" if worse else "改善" if better else "已清零" if not e2 and not d2 else "冇變"
        rows.append({"Table": t, f"{x} 錯誤": e1, f"{y} 錯誤": e2, "錯誤變化": e2 - e1, f"{y} 錯誤率 %": round(P["錯誤率"].at[t, y], 2) if pd.notna(P["錯誤率"].at[t, y]) else None, f"{x} 差額": d1, f"{y} 差額": d2, "結果": st})
    tot = lambda c: P[c].sum().to_frame("合計").T.rename_axis("Table").reset_index()
    S = {n: pd.concat([P[c].reset_index(), tot(c)], ignore_index=True) for n, c in (("Errors", "Errors"), ("Rows", "Rows"))}
    p = save({"Compare": rows, **S}, a.out, a.rounds, "Migration_Rounds.xlsx")
    k = collections.Counter(r["結果"] for r in rows)
    print(f"✅ {x} 對 {y}：改善 {k['改善']}、倒退 {k['❌ 倒退']}、已清零 {k['已清零']}、冇變 {k['冇變']} -> {p}")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='多輪試遷移結果比較表')
    ap.add_argument("--rounds", help='各輪結果表，欄位：Round、Table、Rows、Errors，可加 Expected Rows、Difference（必填）')
    ap.add_argument("--map", default="", help="欄名對照，例如 Case ID=個案號碼;Status=結果")
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--rounds', a.rounds),):
        if not value:
            fail(f"請填寫 {flag}")
    MAP.update(x.split("=", 1) for x in a.map.split(";") if "=" in x)
    run(a)


if __name__ == "__main__":
    main()
