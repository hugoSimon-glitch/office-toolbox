#!/usr/bin/env python3
"""付款分拆避開審批上限偵測 (covers n300_py_141)

搵出同一供應商短時間內多筆貼近審批上限嘅付款，合計後列作覆核清單。

Input :
    --payments   付款表，欄位：Vendor、Date、Amount，可加 Document、Approver、Description（必填）
    --limit      審批上限金額（必填）
    --near       達到上限幾多百分比就當貼近（預設 80）
    --days       幾多日內當作短時間（預設 7）
    --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
Output:
    Split_Payments.xlsx，工作表：Groups、Details、Just Below；只作覆核，唔代表違規
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python payment_split_detect.py --payments payments.xlsx --limit limit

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


def run(a):
    d, L, k = read(a.payments, "Vendor,Date,Amount,Document?,Approver?,Description?"), float(a.limit), int(a.days)
    d["t"], d["v"], d["Vendor"] = day(d["Date"]), num(d["Amount"]), key(d["Vendor"])
    bad = d["t"].isna() | d["v"].isna()
    u, G, D = d[~bad & (d["v"] > 0) & (d["v"] <= L)].sort_values("t", kind="stable"), [], []
    for ven, g in u.groupby("Vendor", sort=False):
        R, i = g.to_dict("records"), 0
        while i < len(R):
            j = i
            while j + 1 < len(R) and (R[j + 1]["t"] - R[i]["t"]).days <= k:
                j += 1
            w = R[i:j + 1]
            tot = sum(r["v"] for r in w)
            if len(w) > 1 and tot > L:
                close = sum(r["v"] >= L * float(a.near) / 100 for r in w)
                same_day, same_who = len({r["t"].normalize() for r in w}) == 1, len({txt(r["Approver"]) for r in w}) == 1 and txt(w[0]["Approver"])
                sc = close * 2 + same_day + bool(same_who) + (len({r["v"] for r in w}) < len(w))
                n = len(G) + 1
                G.append({"組別": n, "Vendor": ven, "由": w[0]["t"], "至": w[-1]["t"], "筆數": len(w), "合計": round(tot, 2), "上限": L, "超出": round(tot - L, 2), "貼近上限筆數": close, "提示": "、".join(x for x, y in (("貼近上限", close), ("同日", same_day), ("同一批核人", same_who), ("有相同金額", len({r["v"] for r in w}) < len(w))) if y), "關注程度": "❌ 高" if sc >= 4 else "⚠ 中" if sc >= 2 else "低", "覆核結果": "", "s": sc})
                D += [{"組別": n, "Vendor": ven, "Date": r["t"], "Document": txt(r["Document"]), "Amount": r["v"], "Approver": txt(r["Approver"]), "Description": txt(r["Description"])} for r in w]
                i = j + 1
            else:
                i += 1
    G.sort(key=lambda r: (-r.pop("s"), -r["合計"]))
    b = u[u["v"] >= L * float(a.near) / 100]
    c = b.groupby("Vendor").agg(貼近上限筆數=("v", "size"), 合計=("v", "sum")).reset_index().sort_values("貼近上限筆數", ascending=False)
    e = [{"結果": "冇"}]
    p = save({"Groups": G or e, "Details": D or e, "Just Below": c if len(c) else e}, a.out, a.payments, "Split_Payments.xlsx")
    print(f"✅ 檢查 {len(d)} 筆付款，{len(G)} 組合計超過上限，其中高關注 {sum(r['關注程度'] == '❌ 高' for r in G)} 組 -> {p}" + (f"\n⚠ {bad.sum()} 列日期或金額無效，已略過" if bad.any() else ""))


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='付款分拆避開審批上限偵測')
    ap.add_argument("--payments", help='付款表，欄位：Vendor、Date、Amount，可加 Document、Approver、Description（必填）')
    ap.add_argument("--limit", help='審批上限金額（必填）')
    ap.add_argument("--near", default='80', help='達到上限幾多百分比就當貼近')
    ap.add_argument("--days", default='7', help='幾多日內當作短時間')
    ap.add_argument("--map", default="", help="欄名對照，例如 Case ID=個案號碼;Status=結果")
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--payments', a.payments), ('--limit', a.limit),):
        if not value:
            fail(f"請填寫 {flag}")
    MAP.update(x.split("=", 1) for x in a.map.split(";") if "=" in x)
    run(a)


if __name__ == "__main__":
    main()
