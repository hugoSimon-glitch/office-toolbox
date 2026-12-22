#!/usr/bin/env python3
"""期間關閉後入帳測試分析 (covers n300_py_099)

用期間狀態表核對入帳時間同會計日期，列出喺已關閉期間成功入帳嘅交易。

Input :
    --txns       入帳紀錄表，欄位：Document、Posting Date（會計日期）、Created（實際入帳時間），可加 Company、User、Module（必填）
    --periods    期間狀態表，欄位：Period（例如 2026-01）、Closed（關閉時間，未關就留空），可加 Reopened、Company（必填）
    --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
Output:
    Closed_Period_Check.xlsx，工作表：Violations、Summary
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python closed_period_test.py --txns txns.xlsx --periods periods.xlsx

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


def run(a):
    d, p0 = read(a.txns, "Document,Posting Date,Created,Company?,User?,Module?"), read(a.periods, "Period,Closed,Reopened?,Company?")
    post, made, P = day(d["Posting Date"]), day(d["Created"]), {}
    def period(v):
        if isinstance(v, (dt.datetime, pd.Timestamp)):
            return f"{v:%Y-%m}"
        m = re.fullmatch(r"(\d{4})[-/.]?(\d{1,2})", txt(v))
        return f"{m[1]}-{int(m[2]):02d}" if m and 1 <= int(m[2]) <= 12 else fail(f"期間格式認唔到：{txt(v)}，請用 2026-01")
    for r in p0.to_dict("records"):
        c, o = (day(pd.Series([r[x]], dtype=object))[0] for x in ("Closed", "Reopened"))
        if pd.isna(c) and txt(r["Closed"]):
            fail(f"期間 {txt(r['Period'])} 嘅 Closed 時間認唔到")
        P.setdefault((txt(r["Company"]).casefold(), period(r["Period"])), []).append((c, o))
    rows, none = [], collections.Counter()
    for i, r in d.iterrows():
        if pd.isna(post[i]) or pd.isna(made[i]):
            rows.append({"Document": txt(r["Document"]), "Company": txt(r["Company"]), "期間": "", "會計日期": txt(r["Posting Date"]), "入帳時間": txt(r["Created"]), "User": txt(r["User"]), "Module": txt(r["Module"]), "問題": "⚠ 日期認唔到"})
            continue
        m = f"{post[i]:%Y-%m}"
        W = P.get((txt(r["Company"]).casefold(), m)) or P.get(("", m))
        if W is None:
            none[m] += 1
            continue
        hit = [c for c, o in W if pd.notna(c) and made[i] > c and not (pd.notna(o) and made[i] >= o)]
        if hit:
            again = [c for c, _ in W if pd.notna(c) and c > max(hit) and made[i] < c]
            rows.append({"Document": txt(r["Document"]), "Company": txt(r["Company"]), "期間": m, "會計日期": post[i], "入帳時間": f"{made[i]:%Y-%m-%d %H:%M}", "User": txt(r["User"]), "Module": txt(r["Module"]), "問題": f"❌ 期間已喺 {max(hit):%Y-%m-%d %H:%M} 關閉"})
    bad = [r for r in rows if r["問題"].startswith("❌")]
    g = collections.Counter((r["期間"], r["Module"]) for r in bad)
    p = save({"Violations": rows or [{"結果": "冇交易喺關閉後入帳"}], "Summary": [{"期間": k[0], "Module": k[1], "數量": n} for k, n in g.most_common()] or [{"結果": "冇"}]}, a.out, a.txns, "Closed_Period_Check.xlsx")
    print(f"{'✅ 期間控制有效' if not bad else f'❌ 有 {len(bad)} 筆交易喺已關閉期間入帳'}，共檢查 {len(d)} 筆 -> {p}" + (f"\n⚠ 期間表冇列明：{'、'.join(f'{k}（{n} 筆）' for k, n in none.items())}" if none else ""))


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='期間關閉後入帳測試分析')
    ap.add_argument("--txns", help='入帳紀錄表，欄位：Document、Posting Date（會計日期）、Created（實際入帳時間），可加 Company、User、Module（必填）')
    ap.add_argument("--periods", help='期間狀態表，欄位：Period（例如 2026-01）、Closed（關閉時間，未關就留空），可加 Reopened、Company（必填）')
    ap.add_argument("--map", default="", help="欄名對照，例如 Case ID=個案號碼;Status=結果")
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--txns', a.txns), ('--periods', a.periods),):
        if not value:
            fail(f"請填寫 {flag}")
    MAP.update(x.split("=", 1) for x in a.map.split(";") if "=" in x)
    run(a)


if __name__ == "__main__":
    main()
