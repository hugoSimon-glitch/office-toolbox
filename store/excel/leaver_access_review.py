#!/usr/bin/env python3
"""已離職與停用用戶權限覆核 (covers n300_py_097)

比較員工狀態檔同系統帳戶，列出離職仍啟用、冇對應員工同重複帳戶。

Input :
    --staff      員工狀態表，欄位：Staff ID、Status，可加 Name、Last Day（必填）
    --accounts   系統帳戶表，欄位：User、Staff ID、Status，可加 Last Login（必填）
    --left       視為離職嘅狀態（預設 Left;Terminated;Resigned;Inactive;離職）
    --active     視為帳戶仍然有效（預設 Active;Enabled;啟用）
    --idle       幾多日冇登入就提示（預設 90）
    --asof       計至邊日（留空就係今日）
    --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
Output:
    Leaver_Access.xlsx，工作表：Issues、Summary；只作覆核，唔會停用帳戶
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python leaver_access_review.py --staff staff.xlsx --accounts accounts.xlsx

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


def key(series):
    return series.map(txt)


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
    s, u = read(a.staff, "Staff ID,Status,Name?,Last Day?"), read(a.accounts, "User,Staff ID,Status,Last Login?")
    left, act, now = {x.casefold() for x in many(a.left)}, {x.casefold() for x in many(a.active)}, pd.Timestamp(a.asof) if a.asof else pd.Timestamp.today().normalize()
    S = {k.casefold(): r for k, r in keyed(s, ["Staff ID"], "員工表").items()}
    login, live = day(u["Last Login"]), key(u["Status"]).str.casefold().isin(act)
    cnt, rows = collections.Counter(k.casefold() for k, v in zip(key(u["Staff ID"]), live) if v and k), []
    for i, r in u.iterrows():
        if not live[i]:
            continue
        k, e = txt(r["Staff ID"]).casefold(), None
        e, P = S.get(k), []
        ld = day(pd.Series([e["Last Day"]], dtype=object))[0] if e else pd.NaT
        gone = e and (txt(e["Status"]).casefold() in left or (pd.notna(ld) and ld < now))
        if not k:
            P.append("⚠ 冇填 Staff ID，可能係共用或系統帳戶")
        elif e is None:
            P.append("❌ 搵唔到對應員工")
        elif gone:
            P.append("❌ 已離職但帳戶仍啟用")
            if pd.notna(ld) and pd.notna(login[i]) and login[i].normalize() > ld:
                P.append("❌ 離職後仍有登入")
        if cnt[k] > 1:
            P.append(f"⚠ 同一員工有 {cnt[k]} 個有效帳戶")
        if pd.notna(login[i]) and (now - login[i]).days > int(a.idle):
            P.append(f"⚠ {(now - login[i]).days} 日冇登入")
        rows += [{"User": txt(r["User"]), "Staff ID": txt(r["Staff ID"]), "Name": txt(e["Name"]) if e else "", "Last Day": ld, "Last Login": login[i], "問題": m, "跟進": ""} for m in P]
    rows.sort(key=lambda r: not r["問題"].startswith("❌"))
    c = collections.Counter(re.sub(r"\d+", "N", r["問題"]) for r in rows)
    p = save({"Issues": rows or [{"結果": "冇問題"}], "Summary": [{"問題": k, "數量": n} for k, n in c.most_common()] or [{"結果": "冇問題"}]}, a.out, a.accounts, "Leaver_Access.xlsx")
    print(f"✅ 有效帳戶 {int(live.sum())} 個，問題 {len(rows)} 項，其中離職仍啟用 {sum('已離職' in r['問題'] for r in rows)} 個 -> {p}")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='已離職與停用用戶權限覆核')
    ap.add_argument("--staff", help='員工狀態表，欄位：Staff ID、Status，可加 Name、Last Day（必填）')
    ap.add_argument("--accounts", help='系統帳戶表，欄位：User、Staff ID、Status，可加 Last Login（必填）')
    ap.add_argument("--left", default='Left;Terminated;Resigned;Inactive;離職', help='視為離職嘅狀態')
    ap.add_argument("--active", default='Active;Enabled;啟用', help='視為帳戶仍然有效')
    ap.add_argument("--idle", default='90', help='幾多日冇登入就提示')
    ap.add_argument("--asof", help='計至邊日（留空就係今日）')
    ap.add_argument("--map", default="", help="欄名對照，例如 Case ID=個案號碼;Status=結果")
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--staff', a.staff), ('--accounts', a.accounts),):
        if not value:
            fail(f"請填寫 {flag}")
    MAP.update(x.split("=", 1) for x in a.map.split(";") if "=" in x)
    run(a)


if __name__ == "__main__":
    main()
