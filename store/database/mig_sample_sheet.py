#!/usr/bin/env python3
"""遷移抽樣核對表產生器 (covers n300_py_073)

按金額、類型同特殊狀態分層抽樣，產生附舊新值並排同簽核欄嘅人手核對表。

Input :
    --old        舊系統資料表（必填）
    --new        新系統資料表（必填）
    --id         編號欄名（預設 ID）
    --amount-col 金額欄名（預設 Amount）
    --type-col   類型欄名（按類型分層）
    --status-col 狀態欄名
    --special    必抽狀態，用 ; 分隔，例如 Blocked;On-Hold
    --count      抽樣數量（預設 30）
    --seed       隨機種子（預設 1）
    --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
Output:
    Migration_Sample.xlsx，工作表：Check Sheet（舊新值並排同簽核欄）、Sample（抽中原因）
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python mig_sample_sheet.py --old old.xlsx --new new.xlsx

Dependencies: pandas, openpyxl
"""
import argparse
import datetime as dt
import os
import random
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
    o, n, rnd = read(a.old, a.id), read(a.new, a.id), random.Random(int(a.seed))
    O, N, need = keyed(o, [a.id], "舊表"), keyed(n, [a.id], "新表"), int(a.count)
    for c in (a.amount_col, a.type_col, a.status_col):
        if c and c not in o.columns:
            fail(f"舊表冇「{c}」欄，現有：{'、'.join(o.columns)}")
    ids, pick = list(O), {}
    amt = {k: abs(to_num(r[a.amount_col]) or 0) for k, r in O.items()}
    sp = {s.replace("-", " ").casefold() for s in many(a.special)}
    def take(ks, why, m):
        for k in ks:
            if m <= 0 or len(pick) >= need:
                return
            if k not in pick:
                pick[k] = why
                m -= 1
    if a.status_col and sp:
        s = [k for k in ids if txt(O[k][a.status_col]).replace("-", " ").casefold() in sp]
        rnd.shuffle(s)
        take(s, "特殊狀態", max(1, need // 4))
    take(sorted(ids, key=lambda k: -amt[k]), "金額最大", max(1, need // 4))
    take([k for k in ids if amt[k] == 0], "零金額", 1)
    G = {}
    for k in ids:
        G.setdefault(txt(O[k][a.type_col]) if a.type_col else "全部", []).append(k)
    for g in G.values():
        rnd.shuffle(g)
    while len(pick) < min(need, len(ids)):  # 每個類型輪流抽
        for t, g in G.items():
            while g and g[-1] in pick:
                g.pop()
            if g:
                take([g.pop()], f"隨機（{t or '空白'}）", 1)
    cols = [c for c in o.columns if c in n.columns and c != a.id]
    rows = [{a.id: k, "欄位": c, "舊值": show(O[k][c]), "新值": show(N[k][c]) if k in N else "❌ 新系統冇", "系統比較": "" if k not in N else "一致" if same(O[k][c], N[k][c], .005) else "❌ 唔同", "人手核對（✓ / ✗）": "", "核對人": "", "日期": "", "備註": ""} for k in pick for c in cols]
    p = save({"Check Sheet": rows, "Sample": [{a.id: k, "抽中原因": v, "金額": amt[k]} for k, v in pick.items()]}, a.out, a.new, "Migration_Sample.xlsx")
    tot = sum(amt.values())
    print(f"✅ 由 {len(ids)} 筆抽 {len(pick)} 筆，覆蓋金額 {sum(amt[k] for k in pick) / tot * 100 if tot else 0:.1f}% -> {p}")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='遷移抽樣核對表產生器')
    ap.add_argument("--old", help='舊系統資料表（必填）')
    ap.add_argument("--new", help='新系統資料表（必填）')
    ap.add_argument("--id", default='ID', help='編號欄名')
    ap.add_argument("--amount-col", default='Amount', help='金額欄名')
    ap.add_argument("--type-col", help='類型欄名（按類型分層）')
    ap.add_argument("--status-col", help='狀態欄名')
    ap.add_argument("--special", help='必抽狀態，用 ; 分隔，例如 Blocked;On-Hold')
    ap.add_argument("--count", default='30', help='抽樣數量')
    ap.add_argument("--seed", default='1', help='隨機種子')
    ap.add_argument("--map", default="", help="欄名對照，例如 Case ID=個案號碼;Status=結果")
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--old', a.old), ('--new', a.new),):
        if not value:
            fail(f"請填寫 {flag}")
    MAP.update(x.split("=", 1) for x in a.map.split(";") if "=" in x)
    run(a)


if __name__ == "__main__":
    main()
