#!/usr/bin/env python3
"""參數表改動前後追蹤 (covers n300_py_103)

比較每輪 UAT 前後設定表快照，列出改動欄位、舊值新值同受影響模組。

Input :
    --before     改動前設定表快照（Excel 可以有多張工作表）（必填）
    --after      改動後設定表快照（必填）
    --id         鍵值欄名，用 ; 分隔（預設 Key）
    --impact     影響對照表，欄位：Field、Module（Field 可以係欄名、鍵值或者工作表名）
    --round      輪次名稱
    --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
Output:
    Param_Changes.xlsx，工作表：Changes、By Module
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python param_change_track.py --before before.xlsx --after after.xlsx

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
    K, IM = many(a.id), {}
    if a.impact:
        for r in read(a.impact, "Field,Module").to_dict("records"):
            IM.setdefault(txt(r["Field"]).casefold(), []).extend(many(r["Module"]))
    def tabs(f):
        if not Path(f).is_file():
            fail(f"搵唔到檔案：{f}")
        if Path(f).suffix.lower() == ".csv":
            return {"設定": None}
        b = pd.ExcelFile(f)
        n = b.sheet_names
        b.close()
        return {x: x for x in n}
    X, Y = tabs(a.before), tabs(a.after)
    if len(X) == len(Y) == 1:
        names = [(next(iter(X)), next(iter(X)), next(iter(Y)))]
    else:
        names = [(n, n if n in X else None, n if n in Y else None) for n in dict.fromkeys([*X, *Y])]
    rows = []
    def add(t, k, act, c="", u="", v=""):
        mods = [m for q in (c, k, t) for m in IM.get(q.casefold(), [])]
        rows.append({"Round": a.round or "", "設定表": t, "鍵值": k, "改動": act, "欄位": c, "舊值": u, "新值": v, "受影響模組": "; ".join(dict.fromkeys(mods)) or ("⚠ 未有對照" if IM else ""), "批准人": ""})
    for t, i, j in names:
        if i is None or j is None:
            add(t, "", "❌ 成張設定表被刪除" if j is None else "⚠ 新增設定表")
            continue
        o, n = (read(f, ",".join(K), sheet=z[s]) for f, z, s in ((a.before, X, i), (a.after, Y, j)))
        O, N = keyed(o, K, f"{t} 舊表"), keyed(n, K, f"{t} 新表")
        for k in [*O, *[k for k in N if k not in O]]:
            if k not in N or k not in O:
                r = O.get(k) or N[k]
                text = "；".join(f"{c}={show(v)}" for c, v in r.items() if c not in K and txt(v))
                add(t, k, "❌ 刪除" if k in O else "⚠ 新增", "", text if k in O else "", text if k in N else "")
                continue
            for c in dict.fromkeys([*o.columns, *n.columns]):
                u, v = O[k].get(c), N[k].get(c)
                if c not in K and not same(u, v):
                    add(t, k, "修改", c, show(u), show(v))
    g = collections.Counter(m for r in rows for m in many(r["受影響模組"]))
    p = save({"Changes": rows or [{"結果": "冇改動"}], "By Module": [{"Module": k, "改動": n} for k, n in g.most_common()] or [{"結果": "冇"}]}, a.out, a.after, "Param_Changes.xlsx")
    print(f"✅ 發現 {len(rows)} 項設定改動，涉及 {len({r['設定表'] for r in rows})} 張表 -> {p}")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='參數表改動前後追蹤')
    ap.add_argument("--before", help='改動前設定表快照（Excel 可以有多張工作表）（必填）')
    ap.add_argument("--after", help='改動後設定表快照（必填）')
    ap.add_argument("--id", default='Key', help='鍵值欄名，用 ; 分隔')
    ap.add_argument("--impact", help='影響對照表，欄位：Field、Module（Field 可以係欄名、鍵值或者工作表名）')
    ap.add_argument("--round", help='輪次名稱')
    ap.add_argument("--map", default="", help="欄名對照，例如 Case ID=個案號碼;Status=結果")
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--before', a.before), ('--after', a.after),):
        if not value:
            fail(f"請填寫 {flag}")
    MAP.update(x.split("=", 1) for x in a.map.split(";") if "=" in x)
    run(a)


if __name__ == "__main__":
    main()
