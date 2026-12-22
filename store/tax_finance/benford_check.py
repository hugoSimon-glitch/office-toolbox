#!/usr/bin/env python3
"""Benford 首位數分布審計檢查 (covers n300_py_140)

比較交易金額首位數分布同 Benford 理論值，標示值得抽查嘅範圍，唔會直接判定錯誤。

Input :
    --data       交易表，有金額欄（必填）
    --col        金額欄名（預設 Amount）
    --min        金額絕對值細過幾多就唔計（預設 10）
    --group      分組欄名，例如 Vendor（會逐組計偏差）
    --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
Output:
    Benford.xlsx，工作表：First Digit、First Two、Groups、Sample；只係抽查參考，唔代表有錯
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python benford_check.py --data data.xlsx

Dependencies: pandas, openpyxl
"""
import argparse
import collections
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
    d = read(a.data, a.col)
    if a.group and a.group not in d.columns:
        fail(f"搵唔到分組欄「{a.group}」")
    v = num(d[a.col]).abs()
    u = v[v >= max(float(a.min), 1e-9)]
    if len(u) < 50:
        fail(f"有效金額只有 {len(u)} 個，太少，唔適合用 Benford 檢查")
    def lead(x, k):
        return int(f"{x:.10e}".replace(".", "")[:k])
    def table(k):
        lo, n = 10 ** (k - 1), len(u)
        c, rows = collections.Counter(lead(x, k) for x in u), []
        for i in range(lo, lo * 10):
            e = math.log10(1 + 1 / i)
            z = max(abs(c[i] / n - e) - 1 / (2 * n), 0) / math.sqrt(e * (1 - e) / n)
            rows.append({"數字": i, "實際數量": c[i], "實際 %": round(c[i] / n * 100, 2), "理論 %": round(e * 100, 2), "差異 %": round((c[i] / n - e) * 100, 2), "Z": round(z, 2), "提示": "⚠ 值得抽查" if z > (1.96 if k == 1 else 2.57) and c[i] / n > e else ""})
        return rows, sum(abs(r["實際數量"] / n - math.log10(1 + 1 / r["數字"])) for r in rows) / len(rows)
    one, mad = table(1)
    two, _ = table(2)
    grade = "接近理論" if mad <= .006 else "可以接受" if mad <= .012 else "輕微偏離" if mad <= .015 else "明顯偏離"
    hot1, hot2 = ({r["數字"] for r in t if r["提示"]} for t in (one, two))
    s = d.loc[u.index].assign(首兩位=[lead(x, 2) for x in u])
    s = s[s["首兩位"].isin(hot2)] if hot2 else s[[lead(x, 1) in hot1 for x in u]] if hot1 else s.iloc[0:0]
    S = {"First Digit": one, "First Two": two}
    if a.group:
        G = []
        for g, x in u.groupby(key(d.loc[u.index, a.group])):
            if len(x) >= 50:
                c = collections.Counter(lead(y, 1) for y in x)
                G.append({a.group: g, "數量": len(x), "平均偏差": round(sum(abs(c[i] / len(x) - math.log10(1 + 1 / i)) for i in range(1, 10)) / 9, 4), "最多首位": c.most_common(1)[0][0]})
        S["Groups"] = sorted(G, key=lambda r: -r["平均偏差"]) or [{"結果": "冇一組有 50 個或以上"}]
    rep = u.value_counts()
    S["Repeated"] = [{"金額": k, "次數": n} for k, n in rep[rep > 2].head(50).items()] or [{"結果": "冇重複三次以上嘅金額"}]
    S["Sample"] = s.head(500) if len(s) else [{"結果": "冇特別要抽查嘅數字"}]
    p = save(S, a.out, a.data, "Benford.xlsx")
    print(f"✅ 分析 {len(u)} 個金額：{grade}（平均偏差 {mad:.4f}）；值得抽查首位：{'、'.join(map(str, sorted(hot1))) or '冇'} -> {p}\n偏離唔等於有錯；固定收費、有上限嘅金額本身就會偏離。")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='Benford 首位數分布審計檢查')
    ap.add_argument("--data", help='交易表，有金額欄（必填）')
    ap.add_argument("--col", default='Amount', help='金額欄名')
    ap.add_argument("--min", default='10', help='金額絕對值細過幾多就唔計')
    ap.add_argument("--group", help='分組欄名，例如 Vendor（會逐組計偏差）')
    ap.add_argument("--map", default="", help="欄名對照，例如 Case ID=個案號碼;Status=結果")
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--data', a.data),):
        if not value:
            fail(f"請填寫 {flag}")
    MAP.update(x.split("=", 1) for x in a.map.split(";") if "=" in x)
    run(a)


if __name__ == "__main__":
    main()
