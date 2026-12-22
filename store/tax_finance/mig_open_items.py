#!/usr/bin/env python3
"""未清 AR / AP 項目遷移核對 (covers n300_py_064)

逐張未清單據比較原額、餘額、到期日同幣別，並核對總額是否等於總帳控制科目。

Input :
    --old        舊系統未清單據表，欄位：Document、Open Amount，可加 Party、Amount、Due Date、Currency、Account（必填）
    --new        新系統未清單據表，欄位同上（必填）
    --gl         新系統總帳餘額表，欄位：Account、Amount（用嚟核對控制科目）
    --tol        容忍差額（預設 0.01）
    --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
Output:
    Open_Items_Check.xlsx，工作表：Differences、Totals、Control Account
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python mig_open_items.py --old old.xlsx --new new.xlsx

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
    cols, tol = "Document,Open Amount,Party?,Amount?,Due Date?,Currency?,Account?", float(a.tol)
    o, n = read(a.old, cols), read(a.new, cols)
    ks = ["Party", "Document"] if (key(o["Party"]) != "").any() and (key(n["Party"]) != "").any() else ["Document"]
    O, N = keyed(o, ks, "舊未清單據"), keyed(n, ks, "新未清單據")
    rows = []
    for k in [*O, *[k for k in N if k not in O]]:
        if k not in N or k not in O:
            r = O.get(k) or N.get(k)
            rows.append({"單據": k, "欄位": "整張單", "舊值": show(r["Open Amount"]) if k in O else "", "新值": show(r["Open Amount"]) if k in N else "", "問題": "❌ 新系統缺少" if k in O else "❌ 新系統多出"})
            continue
        for c in ("Amount", "Open Amount", "Due Date", "Currency"):
            u, v = O[k][c], N[k][c]
            if c == "Due Date":
                z = day(pd.Series([u, v], dtype=object))
                ok = bool(z[0] == z[1] or z.isna().all())
            else:
                ok = same(u, v, tol)
            if not ok:
                rows.append({"單據": k, "欄位": c, "舊值": show(u), "新值": show(v), "問題": "❌ 唔同"})
    SO, SN = sums(o, ["Account", "Currency"], "Open Amount"), sums(n, ["Account", "Currency"], "Open Amount")
    T = [{"Account": k[0], "Currency": k[1], "舊總額": SO.get(k, 0), "新總額": SN.get(k, 0), "差額": round(SN.get(k, 0) - SO.get(k, 0), 2), "結果": "通過" if abs(SN.get(k, 0) - SO.get(k, 0)) <= tol + 1e-9 else "❌ 唔同"} for k in sorted({*SO, *SN})]
    S = {"Differences": rows or [{"結果": "全部一致"}], "Totals": T}
    if a.gl:
        if (key(n["Account"]) == "").any():
            fail("要核對總帳，新系統未清單據每張都要有 Account（控制科目）")
        G, A = sums(read(a.gl, "Account,Amount"), ["Account"], "Amount"), sums(n, ["Account"], "Open Amount")
        S["Control Account"] = [{"Account": k[0], "明細總額": v, "總帳餘額": G.get(k), "差額": round(v - G.get(k, 0), 2), "結果": "❌ 總帳冇呢個科目" if k not in G else "通過" if abs(v - G[k]) <= tol + 1e-9 else "⚠ 正負號相反，請確認慣例" if abs(v + G[k]) <= tol + 1e-9 else "❌ 對唔上"} for k, v in sorted(A.items())]
    p = save(S, a.out, a.new, "Open_Items_Check.xlsx")
    bad = sum(r["結果"] != "通過" for r in S.get("Control Account", []))
    print(f"✅ 舊 {len(O)} 張、新 {len(N)} 張，差異 {len(rows)} 項" + (f"，控制科目 {bad} 個要跟進" if a.gl else "") + f" -> {p}")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='未清 AR / AP 項目遷移核對')
    ap.add_argument("--old", help='舊系統未清單據表，欄位：Document、Open Amount，可加 Party、Amount、Due Date、Currency、Account（必填）')
    ap.add_argument("--new", help='新系統未清單據表，欄位同上（必填）')
    ap.add_argument("--gl", help='新系統總帳餘額表，欄位：Account、Amount（用嚟核對控制科目）')
    ap.add_argument("--tol", default='0.01', help='容忍差額')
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
