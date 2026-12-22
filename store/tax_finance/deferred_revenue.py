#!/usr/bin/env python3
"""遞延收入確認時間表 (covers n300_py_147)

按合約開始、結束日同收費計算每月確認收入、遞延餘額同提早終止影響。

Input :
    --contracts  合約表，欄位：Contract、Start、End、Amount，可加 Customer、Terminated（提早終止日）、Billed（開單日）（必填）
    --method     daily 按日、monthly 按月平均（預設 daily）
    --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
Output:
    Deferred_Revenue.xlsx，工作表：Recognition、Deferred Balance、Contracts、Journal
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python deferred_revenue.py --contracts contracts.xlsx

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
    d = read(a.contracts, "Contract,Start,End,Amount,Customer?,Terminated?,Billed?")
    if a.method not in ("daily", "monthly"):
        fail("--method 只可以係 daily 或 monthly")
    s, e, t, b, v = day(d["Start"]).dt.normalize(), day(d["End"]).dt.normalize(), day(d["Terminated"]).dt.normalize(), day(d["Billed"]).dt.normalize(), num(d["Amount"])
    bad = s.isna() | e.isna() | v.isna() | (e < s)
    if bad.any():
        fail(f"日期或金額有問題（結束日早過開始日都計）：第 {'、'.join(str(i + 2) for i in d.index[bad][:10])} 列")
    keyed(d, ["Contract"], "合約表")
    R, D, C, M = {}, {}, [], set()
    for i in d.index:
        k, amt = txt(d["Contract"][i]), Decimal(str(round(v[i], 2)))
        P = pd.period_range(s[i], e[i], freq="M")
        total, done, cut = (e[i] - s[i]).days + 1, Decimal(0), t[i] if pd.notna(t[i]) and t[i] < e[i] else None
        rec = {}
        for j, m in enumerate(P):
            hi = min(e[i], m.end_time.normalize())
            frac = Decimal((hi - s[i]).days + 1) / total if a.method == "daily" else Decimal(j + 1) / len(P)
            cum = (amt * frac).quantize(Decimal("0.01"), ROUND_HALF_UP)
            rec[m], done = cum - done, cum
        note, left = "", Decimal(0)
        if cut is not None:
            cm = cut.to_period("M")
            if cut < s[i]:
                keep, rec, cm = Decimal(0), {}, s[i].to_period("M")
            else:
                keep = (amt * Decimal((cut - s[i]).days + 1) / total).quantize(Decimal("0.01"), ROUND_HALF_UP) if a.method == "daily" else sum(x for m, x in rec.items() if m <= cm)
                rec = {m: x for m, x in rec.items() if m < cm}
                rec[cm] = keep - sum(rec.values())
            left, note = amt - keep, f"⚠ {cut.date()} 終止，未確認 {amt - keep:,.2f} 要決定退款或即時確認"
        bill = b[i].to_period("M") if pd.notna(b[i]) else s[i].to_period("M")
        R[k], M = rec, M | set(rec) | {bill}
        D[k] = (bill, amt, cut.to_period("M") if cut is not None else None, left)
        C.append({"Contract": k, "Customer": txt(d["Customer"][i]), "Start": s[i], "End": e[i], "Amount": float(amt), "已計劃確認": float(sum(rec.values())), "終止後未確認": float(left), "備註": note})
    months = pd.period_range(min(M), max(M), freq="M")
    A, B, J, last = [], [], [], {k: Decimal(0) for k in R}
    for k in R:
        bill, amt, cm, left = D[k]
        x, y, cum = {"Contract": k}, {"Contract": k}, Decimal(0)
        for m in months:
            cum += R[k].get(m, Decimal(0))
            x[str(m)] = float(R[k].get(m, 0))
            y[str(m)] = float((amt if m >= bill else 0) - cum - (left if cm is not None and m >= cm else 0))
        A.append(x)
        B.append(y)
    for z in (A, B):
        z.append({"Contract": "合計", **{str(m): round(sum(r[str(m)] for r in z), 2) for m in months}})
    for m in months:
        if A[-1][str(m)]:
            J += [{"月份": str(m), "科目": "遞延收入", "借方": A[-1][str(m)], "貸方": None, "摘要": f"確認 {m} 收入"}, {"月份": str(m), "科目": "收入", "借方": None, "貸方": A[-1][str(m)], "摘要": f"確認 {m} 收入"}]
    p = save({"Recognition": A, "Deferred Balance": B, "Contracts": C, "Journal": J}, a.out, a.contracts, "Deferred_Revenue.xlsx")
    print(f"✅ {len(R)} 份合約，{len(months)} 個月，共確認 {sum(r['已計劃確認'] for r in C):,.2f}；提早終止未處理 {sum(r['終止後未確認'] for r in C):,.2f} -> {p}\n負數餘額代表已確認但未開單；終止嘅未確認部分假設即月撇走，正式做法請按會計政策。")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='遞延收入確認時間表')
    ap.add_argument("--contracts", help='合約表，欄位：Contract、Start、End、Amount，可加 Customer、Terminated（提早終止日）、Billed（開單日）（必填）')
    ap.add_argument("--method", default='daily', help='daily 按日、monthly 按月平均')
    ap.add_argument("--map", default="", help="欄名對照，例如 Case ID=個案號碼;Status=結果")
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--contracts', a.contracts),):
        if not value:
            fail(f"請填寫 {flag}")
    MAP.update(x.split("=", 1) for x in a.map.split(";") if "=" in x)
    run(a)


if __name__ == "__main__":
    main()
