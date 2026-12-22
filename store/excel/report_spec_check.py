#!/usr/bin/env python3
"""報表欄位規格符合度檢查 (covers n300_py_078)

核對報表欄名、次序、日期格式、小數位同必有欄位是否符合規格表。

Input :
    --report     系統匯出報表（必填）
    --spec       規格表，欄位：Field、Type（text / number / date），可加 Required、Decimals、Format（日期，例如 yyyy-mm-dd）、MaxLen（必填）
    --header     標題喺第幾列（預設 1）
    --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
Output:
    Report_Spec_Check.xlsx，工作表：Columns（欄名同次序）、Values（內容問題，每欄最多 200 個）
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python report_spec_check.py --report report.xlsx --spec spec.xlsx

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
    r, s = read(a.report, header=int(a.header) - 1), read(a.spec, "Field,Type,Required?,Decimals?,Format?,MaxLen?")
    raw, yes, C, V = list(r.columns), ("y", "yes", "1", "true", "是", "必填"), [], []
    low = {c.casefold(): c for c in raw}
    for i, x in enumerate(s.to_dict("records")):
        f, t, need = txt(x["Field"]), txt(x["Type"]).lower(), txt(x["Required"]).lower() in yes
        c = f if f in raw else None
        if c is None:
            near = low.get(f.casefold())
            C.append({"欄位": f, "規格次序": i + 1, "報表次序": raw.index(near) + 1 if near else None, "結果": f"⚠ 大小寫唔同：{near}" if near else "❌ 報表冇呢欄" if need else "⚠ 冇呢欄（非必填）"})
            if not near:
                continue
            c = near
        else:
            C.append({"欄位": f, "規格次序": i + 1, "報表次序": raw.index(c) + 1, "結果": "通過" if raw.index(c) == i else "❌ 次序唔同"})
        dec, ml, fmt, n = to_num(x["Decimals"]), to_num(x["MaxLen"]), txt(x["Format"]).lower(), 0
        rx = re.sub(r"yyyy|mmm|yy|mm|dd|hh|ss", lambda m: {"yyyy": r"\\d{4}", "mmm": "[A-Za-z]{3}"}.get(m[0], r"\\d{2}").replace("\\\\", "\\"), re.escape(fmt).replace(r"\-", "-")) if fmt else ""
        for j, v in enumerate(r[c]):
            z, m = txt(v), ""
            if not z:
                m = "❌ 必填但空白" if need else ""
            elif t.startswith("num"):
                q = to_num(v)
                if q is None:
                    m = "❌ 唔係數字"
                elif isinstance(v, str) and dec is not None and len(z.rstrip(")-").partition(".")[2]) != dec:
                    m = f"❌ 小數位唔係 {dec:g}"
                elif dec is not None and abs(round(q, int(dec)) - q) > 1e-9:
                    m = f"❌ 小數多過 {dec:g} 位"
            elif t.startswith("date"):
                if pd.isna(day(pd.Series([v], dtype=object))[0]):
                    m = "❌ 日期無效"
                elif isinstance(v, str) and rx and not re.fullmatch(rx, z):
                    m = f"❌ 格式唔係 {fmt}"
            if z and ml and len(z) > ml:
                m = f"❌ 超過 {ml:g} 字"
            if m and n < 200:
                V.append({"Excel 列": j + int(a.header) + 1, "欄位": f, "值": show(v), "問題": m})
                n += 1
    F = {txt(v).casefold() for v in s["Field"]}
    C += [{"欄位": c, "規格次序": None, "報表次序": raw.index(c) + 1, "結果": "⚠ 規格冇列明"} for c in raw if c.casefold() not in F]
    p = save({"Columns": C, "Values": V or [{"結果": "內容全部符合"}]}, a.out, a.report, "Report_Spec_Check.xlsx")
    print(f"✅ 規格 {len(s)} 欄：欄位問題 {sum(x['結果'] != '通過' for x in C)} 個，內容問題 {len(V)} 個 -> {p}")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='報表欄位規格符合度檢查')
    ap.add_argument("--report", help='系統匯出報表（必填）')
    ap.add_argument("--spec", help='規格表，欄位：Field、Type（text / number / date），可加 Required、Decimals、Format（日期，例如 yyyy-mm-dd）、MaxLen（必填）')
    ap.add_argument("--header", default='1', help='標題喺第幾列')
    ap.add_argument("--map", default="", help="欄名對照，例如 Case ID=個案號碼;Status=結果")
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--report', a.report), ('--spec', a.spec),):
        if not value:
            fail(f"請填寫 {flag}")
    MAP.update(x.split("=", 1) for x in a.map.split(";") if "=" in x)
    run(a)


if __name__ == "__main__":
    main()
