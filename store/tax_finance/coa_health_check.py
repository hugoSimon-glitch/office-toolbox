#!/usr/bin/env python3
"""會計科目表 (COA) 健康檢查 (covers n300_py_150)

列出長期冇使用、名稱相似、編號不規則同狀態停用但仍有餘額嘅科目。

Input :
    --coa        科目表，欄位：Account、Name，可加 Type、Status（必填）
    --activity   科目交易或餘額表，欄位：Account，可加 Date、Amount（餘額或交易金額）
    --months     幾多個月冇交易當作冇使用（預設 12）
    --similar    名稱相似度門檻（預設 0.85）
    --inactive   停用狀態（預設 Inactive;Blocked;停用）
    --asof       計至邊日（留空就係今日）
    --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
Output:
    COA_Health.xlsx，工作表：Issues、Similar Names、Summary
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python coa_health_check.py --coa coa.xlsx

Dependencies: pandas, openpyxl
"""
import argparse
import collections
import datetime as dt
import difflib
import itertools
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
    c, now, dead = read(a.coa, "Account,Name,Type?,Status?"), pd.Timestamp(a.asof) if a.asof else pd.Timestamp.today().normalize(), {x.casefold() for x in many(a.inactive)}
    c["k"], c["n"], c["t"] = key(c["Account"]), key(c["Name"]), key(c["Type"])
    off, rows = key(c["Status"]).str.casefold().isin(dead), []
    def add(i, m):
        rows.append({"Account": c["k"][i], "Name": c["n"][i], "Type": c["t"][i], "Status": txt(c["Status"][i]), "問題": m})
    size = c["k"].str.len().mode()
    std = int(size[0]) if len(size) else 0
    first = {t: collections.Counter(k[:1] for k in g if k).most_common(1)[0] for t, g in c.groupby("t")["k"] if t and len(g) > 2}
    for i in c.index:
        k = c["k"][i]
        if not k:
            add(i, "❌ 冇科目編號")
            continue
        if (c["k"] == k).sum() > 1:
            add(i, "❌ 科目編號重複")
        if not c["n"][i]:
            add(i, "❌ 冇科目名稱")
        if len(k) != std:
            add(i, f"⚠ 編號長度 {len(k)}，大部分係 {std}")
        if not re.fullmatch(r"[0-9A-Za-z.\-]+", k):
            add(i, "⚠ 編號有空格或特殊字元")
        f = first.get(c["t"][i])
        if f and f[1] >= (c["t"] == c["t"][i]).sum() * .8 and k[:1] != f[0]:
            add(i, f"⚠ {c['t'][i]} 類科目通常以 {f[0]} 開頭")
    if a.activity:
        v = read(a.activity, "Account,Date?,Amount?")
        v["k"], v["d"], v["x"] = key(v["Account"]), day(v["Date"]), num(v["Amount"])
        last, tot, have = v.groupby("k")["d"].max(), v.groupby("k")["x"].sum().round(2), set(v["k"])
        lim = now - pd.DateOffset(months=int(a.months))
        for i in c.index:
            k = c["k"][i]
            if not off[i] and k and k not in have:
                add(i, "⚠ 從未使用")
            elif not off[i] and k in have and pd.notna(last[k]) and last[k] < lim:
                add(i, f"⚠ 超過 {a.months} 個月冇交易（最後 {last[k]:%Y-%m-%d}）")
            if off[i] and k in have and abs(tot[k]) > .004:
                add(i, f"❌ 已停用但仍有餘額 {tot[k]:,.2f}")
        rows += [{"Account": k, "Name": "", "Type": "", "Status": "", "問題": "❌ 有交易但科目表冇呢個科目"} for k in sorted(have - set(c["k"])) if k]
    norm = lambda s: re.sub(r"[\W_]+", "", s.casefold())
    L, S = [(c["k"][i], c["n"][i], norm(c["n"][i]), c["t"][i]) for i in c.index if c["n"][i] and not off[i]], []
    for x, y in itertools.combinations(L, 2):
        if re.sub(r"\D", "", x[1]) != re.sub(r"\D", "", y[1]):  # 只係編號或年份唔同就唔當相似
            continue
        m = difflib.SequenceMatcher(None, x[2], y[2], autojunk=False)
        if m.real_quick_ratio() >= float(a.similar) and m.quick_ratio() >= float(a.similar) and m.ratio() >= float(a.similar):
            S.append({"Account 1": x[0], "Name 1": x[1], "Account 2": y[0], "Name 2": y[1], "相似度": round(m.ratio(), 3), "同類": "係" if x[3] == y[3] else "否", "決定": ""})
    S.sort(key=lambda r: -r["相似度"])
    g = collections.Counter(re.sub(r"[（(].*|[\d,.-]+", "", r["問題"]).strip() for r in rows)
    e = [{"結果": "冇問題"}]
    p = save({"Issues": rows or e, "Similar Names": S or e, "Summary": [{"問題": k, "數量": n} for k, n in g.most_common()] or e}, a.out, a.coa, "COA_Health.xlsx")
    print(f"✅ {len(c)} 個科目：問題 {len(rows)} 項，名稱相似 {len(S)} 對 -> {p}")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='會計科目表 (COA) 健康檢查')
    ap.add_argument("--coa", help='科目表，欄位：Account、Name，可加 Type、Status（必填）')
    ap.add_argument("--activity", help='科目交易或餘額表，欄位：Account，可加 Date、Amount（餘額或交易金額）')
    ap.add_argument("--months", default='12', help='幾多個月冇交易當作冇使用')
    ap.add_argument("--similar", default='0.85', help='名稱相似度門檻')
    ap.add_argument("--inactive", default='Inactive;Blocked;停用', help='停用狀態')
    ap.add_argument("--asof", help='計至邊日（留空就係今日）')
    ap.add_argument("--map", default="", help="欄名對照，例如 Case ID=個案號碼;Status=結果")
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--coa', a.coa),):
        if not value:
            fail(f"請填寫 {flag}")
    MAP.update(x.split("=", 1) for x in a.map.split(";") if "=" in x)
    run(a)


if __name__ == "__main__":
    main()
