#!/usr/bin/env python3
"""集團合併抵銷分錄試算 (covers n300_py_149)

按公司試算表同抵銷規則產生合併工作底稿，列出未能抵銷嘅往來差額。

Input :
    --tb         各公司試算表，欄位：Company、Account、Amount（借正貸負，已轉做集團貨幣），可加 Name、Partner（往來公司）（必填）
    --rules      抵銷規則表，欄位：Rule、Account A、Account B（例如應收集團公司對應付集團公司）（必填）
    --tol        容忍差額（預設 1）
    --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
Output:
    Consolidation.xlsx，工作表：Worksheet、Eliminations、Unmatched
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python consolidation_elim.py --tb tb.xlsx --rules rules.xlsx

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
    d, R, tol = read(a.tb, "Company,Account,Amount,Name?,Partner?"), read(a.rules, "Rule,Account A,Account B"), float(a.tol)
    d["v"] = num(d["Amount"])
    if d["v"].isna().any():
        fail(f"Amount 唔係數字：第 {'、'.join(str(i + 2) for i in d.index[d['v'].isna()][:10])} 列")
    for c in ("Company", "Account", "Partner"):
        d[c] = key(d[c])
    cos, names = list(dict.fromkeys(d["Company"])), {k: n for k, n in zip(d["Account"], key(d["Name"])) if n}
    bal = d.groupby("Company")["v"].sum().round(2)
    off = bal[bal.abs() > .01]
    B = d.groupby(["Company", "Partner", "Account"])["v"].sum().round(2)
    E, U, elim = [], [], collections.Counter()
    for r in R.to_dict("records"):
        n, x, y = txt(r["Rule"]), {q for q in many(r["Account A"])}, {q for q in many(r["Account B"])}
        side = lambda acc: {k: v for k, v in ((k, sum(v for (c, p, z), v in B.items() if (c, p) == k and z in acc)) for k in dict.fromkeys((c, p) for c, p, z in B.index if z in acc)) if abs(v) > .004}
        A, Z = side(x), side(y)
        for (c, p) in dict.fromkeys([*A, *[(q, w) for w, q in Z]]):
            u, v = A.get((c, p), 0.0), Z.get((p, c), 0.0)
            diff = round(u + v, 2)
            if not p or not c:
                U.append({"Rule": n, "公司": c or "（空白）", "往來公司": p or "（空白）", "A 金額": u, "B 金額": v, "差額": diff, "原因": "❌ 冇填往來公司"})
                continue
            if u * v >= 0:
                U.append({"Rule": n, "公司": c, "往來公司": p, "A 金額": u, "B 金額": v, "差額": diff, "原因": "❌ 對方冇記錄" if not v or not u else "❌ 兩邊方向相同"})
                continue
            m = min(abs(u), abs(v))
            for who, other, acc, t in ((c, p, x, u), (p, c, y, v)):  # 每邊抵銷相同金額，差額留低跟進
                left = m
                for z in sorted(acc):
                    b = B.get((who, other, z), 0.0)
                    if b * t > 0 and left > .004:
                        q = round(min(abs(b), left), 2)
                        left = round(left - q, 2)
                        e = -q if b > 0 else q
                        elim[z] += e
                        E.append({"Rule": n, "公司": who, "往來公司": other, "Account": z, "借方": e if e > 0 else None, "貸方": -e if e < 0 else None})
            if abs(diff) > tol:
                U.append({"Rule": n, "公司": c, "往來公司": p, "A 金額": u, "B 金額": v, "差額": diff, "原因": "❌ 金額唔同，只抵銷較細一邊"})
    w = d.pivot_table(index="Account", columns="Company", values="v", aggfunc="sum", fill_value=0)[cos].round(2)
    w.insert(0, "Name", [names.get(k, "") for k in w.index])
    w["合計"] = w[cos].sum(axis=1).round(2)
    w["抵銷"] = [round(elim[k], 2) for k in w.index]
    w["合併"] = (w["合計"] + w["抵銷"]).round(2)
    w = w.reset_index()
    w.loc[len(w)] = ["合計", "", *[round(w[c].sum(), 2) for c in w.columns[2:]]]
    e = [{"結果": "冇"}]
    p = save({"Worksheet": w, "Eliminations": E or e, "Unmatched": U or e}, a.out, a.tb, "Consolidation.xlsx")
    print(f"✅ {len(cos)} 間公司，抵銷分錄 {len(E)} 行，未能完全抵銷 {len(U)} 項 -> {p}\n只處理往來餘額同交易；投資成本、少數股東權益同未實現利潤要另外處理。")
    if len(off):
        print("⚠ 試算表唔平衡：" + "、".join(f"{k} {v:,.2f}" for k, v in off.items()))


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='集團合併抵銷分錄試算')
    ap.add_argument("--tb", help='各公司試算表，欄位：Company、Account、Amount（借正貸負，已轉做集團貨幣），可加 Name、Partner（往來公司）（必填）')
    ap.add_argument("--rules", help='抵銷規則表，欄位：Rule、Account A、Account B（例如應收集團公司對應付集團公司）（必填）')
    ap.add_argument("--tol", default='1', help='容忍差額')
    ap.add_argument("--map", default="", help="欄名對照，例如 Case ID=個案號碼;Status=結果")
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--tb', a.tb), ('--rules', a.rules),):
        if not value:
            fail(f"請填寫 {flag}")
    MAP.update(x.split("=", 1) for x in a.map.split(";") if "=" in x)
    run(a)


if __name__ == "__main__":
    main()
