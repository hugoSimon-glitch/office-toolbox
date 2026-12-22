#!/usr/bin/env python3
"""銀行付款檔測試驗證器 (covers n300_py_086)

按銀行提供欄位規格核對測試付款檔嘅總數、總額、日期同戶口格式，結果只作 UAT 檢查。

Input :
    --file       測試付款檔（CSV 或 Excel，有標題列）（必填）
    --spec       銀行規格表，欄位：Field、Type（text / number / date），可加 Required、MaxLen、Pattern、Format（必填）
    --count      預期付款筆數
    --total      預期付款總額
    --pay-date   預期付款日
    --amount-col 金額欄名（預設 Amount）
    --date-col   付款日欄名（預設 Date）
    --account-col 收款戶口欄名（預設 Account）
    --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
Output:
    Bank_File_Check.xlsx，只作 UAT 檢查，唔會連去銀行或者付款；戶口號碼會遮蓋
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python bank_file_check.py --file file.xlsx --spec spec.xlsx

Dependencies: pandas, openpyxl
"""
import argparse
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


def to_num(v):
    """單一值轉數字，轉唔到就係 None。"""
    n = num(pd.Series([v], dtype=object))[0]
    return None if n != n else float(n)


def show(v):
    """報告用文字：日期只顯示日子。"""
    return f"{v:%Y-%m-%d}" if isinstance(v, (dt.datetime, pd.Timestamp)) and not pd.isna(v) and v == v.normalize() else txt(v)


def run(a):
    d, s = read(a.file, a.amount_col), read(a.spec, "Field,Type,Required?,MaxLen?,Pattern?,Format?")
    yes, rows, T = ("y", "yes", "1", "true", "是", "必填"), [], []
    def add(i, f, v, m):
        v = show(v)
        rows.append({"列": i + 2, "欄位": f, "內容": "*" * max(len(v) - 3, 0) + v[-3:] if f == a.account_col and v else v[:60], "問題": m})
    for q in s.to_dict("records"):
        f, t = txt(q["Field"]), txt(q["Type"]).lower()
        if f not in d.columns:
            rows.append({"列": 1, "欄位": f, "內容": "", "問題": "❌ 付款檔冇呢欄"})
            continue
        try:
            rx = re.compile(txt(q["Pattern"])) if txt(q["Pattern"]) else None
        except re.error:
            fail(f"{f} 嘅 Pattern 唔係有效正規表示式")
        ml, fmt = to_num(q["MaxLen"]), txt(q["Format"]).lower()
        for i, v in enumerate(d[f]):
            z = txt(v)
            if not z:
                if txt(q["Required"]).lower() in yes:
                    add(i, f, v, "❌ 必填但空白")
                continue
            if t.startswith("num"):
                n = to_num(v)
                if n is None:
                    add(i, f, v, "❌ 唔係數字")
                elif abs(round(n, 2) - n) > 1e-9:
                    add(i, f, v, "❌ 多過兩個小數位")
            if t.startswith("date"):
                ok = pd.notna(day(pd.Series([v], dtype=object))[0])
                if fmt and isinstance(v, str):
                    try:
                        dt.datetime.strptime(z, fmt.replace("yyyy", "%Y").replace("yy", "%y").replace("mm", "%m").replace("dd", "%d"))
                        ok = True
                    except ValueError:
                        ok = False
                if not ok:
                    add(i, f, v, f"❌ 日期無效{f'或唔係 {fmt}' if fmt else ''}")
            if ml and len(z) > ml:
                add(i, f, v, f"❌ 超過 {ml:g} 字")
            if rx and not rx.fullmatch(z):
                add(i, f, v, "❌ 唔符合規格格式")
    amt = num(d[a.amount_col])
    for i in d.index[(amt <= 0)]:
        add(i, a.amount_col, d[a.amount_col][i], "❌ 金額要大過 0")
    if a.account_col in d.columns:
        x = pd.DataFrame({"k": key(d[a.account_col]), "v": amt})
        for i in d.index[x.duplicated(keep="first") & (x["k"] != "")]:
            add(i, a.account_col, d[a.account_col][i], "⚠ 同一戶口有相同金額，確認係咪重複")
    def ctl(name, want, got, ok):
        T.append({"核對": name, "預期": want, "實際": got, "結果": "通過" if ok else "❌ 唔同"})
    if a.count:
        ctl("筆數", int(a.count), len(d), int(a.count) == len(d))
    if a.total:
        ctl("總額", to_num(a.total), round(float(amt.sum()), 2), to_num(a.total) is not None and abs(to_num(a.total) - amt.sum()) < .005)
    if a.pay_date:
        if a.date_col not in d.columns:
            fail(f"付款檔冇「{a.date_col}」欄，請用 --date-col 指明")
        fm = next((txt(q["Format"]).lower() for q in s.to_dict("records") if txt(q["Field"]) == a.date_col), "")
        p8 = [pd.to_datetime(txt(v), format=fm.replace("yyyy", "%Y").replace("yy", "%y").replace("mm", "%m").replace("dd", "%d"), errors="coerce") if fm and isinstance(v, str) else day(pd.Series([v], dtype=object))[0] for v in d[a.date_col]]
        got = sorted({show(v) for v in p8})
        ctl("付款日", show(pd.Timestamp(a.pay_date)), "、".join(got), got == [show(pd.Timestamp(a.pay_date))])
    T = T or [{"核對": "筆數", "預期": "冇提供", "實際": len(d), "結果": ""}, {"核對": "總額", "預期": "冇提供", "實際": round(float(amt.sum()), 2), "結果": ""}]
    p = save({"Control": T, "Issues": rows or [{"結果": "冇問題"}]}, a.out, a.file, "Bank_File_Check.xlsx")
    bad = sum(x["結果"].startswith("❌") for x in T) + sum(x["問題"].startswith("❌") for x in rows)
    print(f"{'✅ 格式檢查通過' if not bad else f'❌ 發現 {bad} 個問題'}：{len(d)} 筆，總額 {amt.sum():,.2f} -> {p}\n只作 UAT 檢查，唔代表銀行一定接受。")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='銀行付款檔測試驗證器')
    ap.add_argument("--file", help='測試付款檔（CSV 或 Excel，有標題列）（必填）')
    ap.add_argument("--spec", help='銀行規格表，欄位：Field、Type（text / number / date），可加 Required、MaxLen、Pattern、Format（必填）')
    ap.add_argument("--count", help='預期付款筆數')
    ap.add_argument("--total", help='預期付款總額')
    ap.add_argument("--pay-date", help='預期付款日')
    ap.add_argument("--amount-col", default='Amount', help='金額欄名')
    ap.add_argument("--date-col", default='Date', help='付款日欄名')
    ap.add_argument("--account-col", default='Account', help='收款戶口欄名')
    ap.add_argument("--map", default="", help="欄名對照，例如 Case ID=個案號碼;Status=結果")
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--file', a.file), ('--spec', a.spec),):
        if not value:
            fail(f"請填寫 {flag}")
    MAP.update(x.split("=", 1) for x in a.map.split(";") if "=" in x)
    run(a)


if __name__ == "__main__":
    main()
