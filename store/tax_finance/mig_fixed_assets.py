#!/usr/bin/env python3
"""固定資產遷移核對工具 (covers n300_py_065)

比較成本、累計折舊、剩餘年期同帳面淨值，並試算遷移後首月折舊。

Input :
    --old        舊系統固定資產表，欄位：Asset、Cost、Acc Dep、Remaining Months，可加 NBV、Residual、Class（必填）
    --new        新系統固定資產表，欄位同上，可加 First Dep（系統首月折舊）（必填）
    --tol        容忍差額（預設 0.01）
    --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
Output:
    Fixed_Asset_Check.xlsx，工作表：Differences、First Month Dep（直線法）、By Class
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python mig_fixed_assets.py --old old.xlsx --new new.xlsx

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
    cols, tol = "Asset,Cost,Acc Dep,Remaining Months,NBV?,Residual?,Class?,First Dep?", float(a.tol)
    o, n = read(a.old, cols), read(a.new, cols)
    for d, name in ((o, "舊表"), (n, "新表")):
        for c in ("Cost", "Acc Dep", "Remaining Months", "NBV", "Residual", "First Dep"):
            d[c] = num(d[c])
        if d[["Cost", "Acc Dep"]].isna().any().any():
            fail(f"{name} 有 Cost 或 Acc Dep 唔係數字")
        d["Acc Dep"] = d["Acc Dep"].abs()
    O, N, rows, dep = keyed(o, ["Asset"], "舊表"), keyed(n, ["Asset"], "新表"), [], []
    near = lambda x, y: (pd.isna(x) and pd.isna(y)) or abs((0 if pd.isna(x) else x) - (0 if pd.isna(y) else y)) <= tol + 1e-9
    def add(k, c, u, v, m="❌ 唔同"):
        rows.append({"Asset": k, "欄位": c, "舊值": u, "新值": v, "問題": m})
    for k, r in O.items():
        if k not in N:
            add(k, "資產", "有", "冇", "❌ 新系統缺少")
            continue
        for c in ("Cost", "Acc Dep", "Remaining Months", "Residual"):
            if not near(r[c], N[k][c]):
                add(k, c, r[c], N[k][c])
    for k, r in N.items():
        if k not in O:
            add(k, "資產", "冇", "有", "❌ 新系統多出")
        nbv, res, life = r["Cost"] - r["Acc Dep"], 0 if pd.isna(r["Residual"]) else r["Residual"], r["Remaining Months"]
        if pd.notna(r["NBV"]) and not near(r["NBV"], nbv):
            add(k, "NBV", round(nbv, 2), r["NBV"], "❌ 新系統 NBV 唔等於成本減累計折舊")
        if nbv < -tol:
            add(k, "NBV", "", round(nbv, 2), "❌ 帳面淨值係負數")
        base = max(nbv - res, 0)
        first = round(base / life, 2) if life and life > 0 else 0.0
        note = "⚠ 仲有淨值但冇剩餘年期" if base > tol and not (life and life > 0) else "" if pd.isna(r["First Dep"]) else "通過" if near(first, r["First Dep"]) else "❌ 首月折舊唔同"
        dep.append({"Asset": k, "Class": txt(r["Class"]), "NBV": round(nbv, 2), "Residual": res, "Remaining Months": life, "預期首月折舊": first, "系統首月折舊": r["First Dep"], "結果": note})
    g = pd.concat([o.assign(來源="舊"), n.assign(來源="新")])
    g["Class"] = key(g["Class"]).replace("", "（空白）")
    g = g.pivot_table(index="Class", columns="來源", values=["Cost", "Acc Dep"], aggfunc="sum", fill_value=0)
    g.columns = [f"{y} {x}" for x, y in g.columns]
    p = save({"Differences": rows or [{"結果": "全部一致"}], "First Month Dep": dep, "By Class": g.reset_index()}, a.out, a.new, "Fixed_Asset_Check.xlsx")
    print(f"✅ 舊 {len(O)} 項、新 {len(N)} 項，差異 {len(rows)} 項；預期首月折舊合計 {sum(r['預期首月折舊'] for r in dep):,.2f} -> {p}\n首月折舊以直線法計算。")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='固定資產遷移核對工具')
    ap.add_argument("--old", help='舊系統固定資產表，欄位：Asset、Cost、Acc Dep、Remaining Months，可加 NBV、Residual、Class（必填）')
    ap.add_argument("--new", help='新系統固定資產表，欄位同上，可加 First Dep（系統首月折舊）（必填）')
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
