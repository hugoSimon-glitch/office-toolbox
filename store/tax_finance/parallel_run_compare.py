#!/usr/bin/env python3
"""並行運行每日結果比較 (Parallel Run) (covers n300_py_075)

逐日比較舊新系統交易數、金額同重要報表，將已解釋時差同真正差異分開。

Input :
    --old        舊系統每日結果表，欄位：Date、Report、Amount，可加 Count（必填）
    --new        新系統每日結果表，欄位同上（必填）
    --explained  已解釋差異表，欄位：Date、Report、Amount（新減舊）、Reason
    --tol        容忍差額（預設 0.01）
    --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
Output:
    Parallel_Run.xlsx，工作表：Daily、By Report、Unexplained
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python parallel_run_compare.py --old old.xlsx --new new.xlsx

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
    tol = float(a.tol)
    def load(f, cols="Date,Report,Amount,Count?"):
        d = read(f, cols)
        t = day(d["Date"])
        if t.isna().any():
            fail(f"{Path(f).name} 有日期認唔到，第 {'、'.join(str(i + 2) for i in d.index[t.isna()][:10])} 列")
        d["Date"] = t.dt.strftime("%Y-%m-%d")
        return d
    o, n, K = load(a.old), load(a.new), ["Date", "Report"]
    O, N, CO, CN = sums(o, K, "Amount"), sums(n, K, "Amount"), sums(o, K, "Count"), sums(n, K, "Count")
    E, why = {}, {}
    if a.explained:
        x = load(a.explained, "Date,Report,Amount,Reason")
        E = sums(x, K, "Amount")
        for r in x.to_dict("records"):
            why.setdefault((txt(r["Date"]), txt(r["Report"])), []).append(txt(r["Reason"]) or "（冇填原因）")
    rows = []
    for k in sorted({*O, *N}):
        d = round(N.get(k, 0) - O.get(k, 0), 2)
        left, dc = round(d - E.get(k, 0), 2), int(CN.get(k, 0) - CO.get(k, 0))
        st = "❌ 新系統冇結果" if k not in N else "❌ 舊系統冇結果" if k not in O else "❌ 未解釋差異" if abs(left) > tol + 1e-9 else "已解釋" if k in E else "⚠ 金額一致但筆數唔同" if dc else "一致"
        rows.append({"Date": k[0], "Report": k[1], "舊金額": O.get(k), "新金額": N.get(k), "差額": d, "筆數差": dc, "已解釋": E.get(k, 0), "未解釋": left, "原因": "；".join(why.get(k, [])), "結果": st})
    f = pd.DataFrame(rows)
    ok = f["結果"].isin(["一致", "已解釋"])
    g = f.assign(ok=ok).groupby("Report").agg(日數=("Date", "size"), 正常日數=("ok", "sum"), 未解釋總差=("未解釋", "sum"), 最後結果=("結果", "last")).reset_index()
    run = []
    for r in g["Report"]:
        c = 0
        for v in ok[f["Report"] == r][::-1]:
            if not v:
                break
            c += 1
        run.append(c)
    g.insert(3, "最近連續正常日數", run)
    u = f[~ok]
    lost = [k for k in E if k not in O and k not in N]
    p = save({"Daily": f, "By Report": g, "Unexplained": u if len(u) else [{"結果": "冇"}]}, a.out, a.new, "Parallel_Run.xlsx")
    print(f"✅ {f['Date'].nunique()} 日、{len(g)} 份報表：一致或已解釋 {ok.sum()} 項，要跟進 {len(u)} 項 -> {p}" + (f"\n⚠ {len(lost)} 項已解釋差異搵唔到對應結果" if lost else ""))


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='並行運行每日結果比較 (Parallel Run)')
    ap.add_argument("--old", help='舊系統每日結果表，欄位：Date、Report、Amount，可加 Count（必填）')
    ap.add_argument("--new", help='新系統每日結果表，欄位同上（必填）')
    ap.add_argument("--explained", help='已解釋差異表，欄位：Date、Report、Amount（新減舊）、Reason')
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
