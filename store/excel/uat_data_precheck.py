#!/usr/bin/env python3
"""測試資料完整性預檢 (covers n300_py_025)

開始 UAT 前檢查每個個案引用嘅客戶、產品同訂單喺主檔入面係咪存在同有效。

Input :
    --cases      個案引用表，欄位：Case ID、Data Type、Data ID（多個用 ; 分隔）（必填）
    --master     主檔 Excel，每種資料一張工作表，表名等於 Data Type（必填）
    --id-col     主檔編號欄名（預設 ID）
    --status-col 主檔狀態欄名（預設 Status）
    --active     視為有效嘅狀態（預設 Active;啟用;有效;Open）
    --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
Output:
    UAT_Data_Precheck.xlsx，工作表：Issues、Cases（可以開始或要處理）
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python uat_data_precheck.py --cases cases.xlsx --master master.xlsx

Dependencies: pandas, openpyxl
"""
import argparse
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
    c, bk = read(a.cases, "Case ID,Data Type,Data ID"), pd.ExcelFile(a.master) if Path(a.master).is_file() else fail(f"搵唔到檔案：{a.master}")
    names, ok, M = {s.casefold(): s for s in bk.sheet_names}, {x.casefold() for x in many(a.active)}, {}
    bk.close()
    rows, state = [], {}
    for r in c.to_dict("records"):
        i, t = txt(r["Case ID"]), txt(r["Data Type"])
        state.setdefault(i, 0)
        if t.casefold() not in names:
            probs = [("", f"❌ 主檔冇工作表「{t}」")]
        else:
            if t not in M:
                m = read(a.master, f"{a.id_col},{a.status_col}?", sheet=names[t.casefold()])
                M[t] = dict(zip(key(m[a.id_col]), key(m[a.status_col])))
            ids = many(r["Data ID"])
            probs = [] if ids else [("", "❌ 冇填 Data ID")]
            for x in ids:
                if x not in M[t]:
                    probs.append((x, "❌ 主檔搵唔到"))
                elif M[t][x] and M[t][x].casefold() not in ok:
                    probs.append((x, f"⚠ 狀態係「{M[t][x]}」"))
        state[i] += len(probs)
        rows += [{"Case ID": i, "Data Type": t, "Data ID": x, "問題": m} for x, m in probs]
    p = save({"Issues": rows or [{"結果": "全部資料存在同有效"}], "Cases": [{"Case ID": k, "問題數": v, "狀態": "❌ 要處理" if v else "可以開始"} for k, v in state.items()]}, a.out, a.cases, "UAT_Data_Precheck.xlsx")
    print(f"✅ {len(state)} 個個案，{sum(v > 0 for v in state.values())} 個要先處理資料 -> {p}")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='測試資料完整性預檢')
    ap.add_argument("--cases", help='個案引用表，欄位：Case ID、Data Type、Data ID（多個用 ; 分隔）（必填）')
    ap.add_argument("--master", help='主檔 Excel，每種資料一張工作表，表名等於 Data Type（必填）')
    ap.add_argument("--id-col", default='ID', help='主檔編號欄名')
    ap.add_argument("--status-col", default='Status', help='主檔狀態欄名')
    ap.add_argument("--active", default='Active;啟用;有效;Open', help='視為有效嘅狀態')
    ap.add_argument("--map", default="", help="欄名對照，例如 Case ID=個案號碼;Status=結果")
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--cases', a.cases), ('--master', a.master),):
        if not value:
            fail(f"請填寫 {flag}")
    MAP.update(x.split("=", 1) for x in a.map.split(";") if "=" in x)
    run(a)


if __name__ == "__main__":
    main()
