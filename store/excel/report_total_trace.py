#!/usr/bin/env python3
"""報表總數回溯交易明細核對 (covers n300_py_077)

由明細重新計算小計同總計，對返系統報表，指出邊個分組對唔上。

Input :
    --report     系統報表，有分組欄同金額欄（必填）
    --detail     交易明細，有相同分組欄同金額欄（必填）
    --group      分組欄，用 ; 分隔，例如 Company;Account（必填）
    --amount-col 金額欄名（兩份表相同）（預設 Amount）
    --tol        容忍差額（預設 0.01）
    --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
Output:
    Report_Total_Trace.xlsx，工作表：Groups、Totals；報表入面寫住 Total 或合計嘅列會當總計
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python report_total_trace.py --report report.xlsx --detail detail --group group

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


def to_num(v):
    """單一值轉數字，轉唔到就係 None。"""
    n = num(pd.Series([v], dtype=object))[0]
    return None if n != n else float(n)


def sums(d, cols, amount):
    """按欄位組合加總，回傳 {(鍵…): 金額}；金額唔係數字就停低。"""
    v = num(d[amount])
    bad = v.isna() & (key(d[amount]) != "")
    if bad.any():
        fail(f"「{amount}」有唔係數字嘅值，請檢查 Excel 第 {'、'.join(str(i + 2) for i in d.index[bad][:10])} 列")
    out = {}
    for r, x in zip(d.to_dict("records"), v.fillna(0)):
        k = tuple(txt(r[c]) for c in cols)
        out[k] = round(out.get(k, 0) + x, 6)
    return out


def run(a):
    G, c, tol = many(a.group), a.amount_col, float(a.tol)
    r, d = read(a.report, ",".join([*G, c])), read(a.detail, ",".join([*G, c]))
    is_tot = r[G].apply(lambda row: any(re.search(r"(?i)\b(sub|grand)?\s*-?total\b|合計|總計|小計", txt(v)) for v in row), axis=1)
    T, R = r[is_tot], r[~is_tot]
    R = R[(R[G].map(txt) != "").any(axis=1)]
    S, D, rows = sums(R, G, c), sums(d, G, c), []
    n = collections.Counter(tuple(txt(x[g]) for g in G) for x in d.to_dict("records"))
    for k in sorted({*S, *D}):
        x, y = S.get(k), D.get(k)
        diff = round((x or 0) - (y or 0), 2)
        rows.append({**dict(zip(G, k)), "報表": x, "明細重計": y, "明細筆數": n[k], "差額": diff, "結果": "❌ 報表冇呢組" if x is None else "❌ 明細冇呢組" if y is None and abs(diff) > tol else "通過" if abs(diff) <= tol + 1e-9 else "❌ 對唔上"})
    full, tots = sum(D.values()), []
    for i, x in T.iterrows():
        v = to_num(x[c])
        names = [txt(x[g]) for g in G]
        # 小計：總計字眼之前已填嘅分組欄，用嚟揀明細
        fix = {g: s for g, s in zip(G, names) if s and not re.search(r"(?i)total|計", s)}
        want = sum(z for k, z in D.items() if all(k[G.index(g)] == s for g, s in fix.items()))
        tots.append({"Excel 列": i + 2, "名稱": " ".join(filter(None, names)), "報表": v, "明細重計": round(want, 2), "差額": round((v or 0) - want, 2), "結果": "通過" if v is not None and abs(v - want) <= tol + 1e-9 else "❌ 對唔上"})
    if not tots:
        tots = [{"名稱": "報表各組相加", "報表": round(sum(S.values()), 2), "明細重計": round(full, 2), "差額": round(sum(S.values()) - full, 2), "結果": "通過" if abs(sum(S.values()) - full) <= tol + 1e-9 else "❌ 對唔上"}]
    p = save({"Groups": rows, "Totals": tots}, a.out, a.report, "Report_Total_Trace.xlsx")
    print(f"✅ {len(rows)} 個分組，{sum(x['結果'] != '通過' for x in rows)} 個對唔上；總計 {sum(x['結果'] != '通過' for x in tots)} 個對唔上 -> {p}")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='報表總數回溯交易明細核對')
    ap.add_argument("--report", help='系統報表，有分組欄同金額欄（必填）')
    ap.add_argument("--detail", help='交易明細，有相同分組欄同金額欄（必填）')
    ap.add_argument("--group", help='分組欄，用 ; 分隔，例如 Company;Account（必填）')
    ap.add_argument("--amount-col", default='Amount', help='金額欄名（兩份表相同）')
    ap.add_argument("--tol", default='0.01', help='容忍差額')
    ap.add_argument("--map", default="", help="欄名對照，例如 Case ID=個案號碼;Status=結果")
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--report', a.report), ('--detail', a.detail), ('--group', a.group),):
        if not value:
            fail(f"請填寫 {flag}")
    MAP.update(x.split("=", 1) for x in a.map.split(";") if "=" in x)
    run(a)


if __name__ == "__main__":
    main()
