#!/usr/bin/env python3
"""API UAT 個案批量執行器 (covers n300_py_083)

由 Excel 讀取測試網址、方法、內容同預期結果，只容許已列明測試網域，輸出通過或失敗。

Input :
    --cases      個案表，欄位：Case ID、Method、URL、Expected Status，可加 Body（JSON）、Contains（必填）
    --hosts      容許嘅測試網域，用 ; 分隔，例如 uat.example.com（必填）
    --timeout    每個請求最多等幾多秒（預設 30）
    --send       真正發送（唔填就只檢查個案表同網域）
    --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
Output:
    API_UAT_Results.xlsx；Token 請放環境變數 UAT_API_TOKEN，唔會寫入報告
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python api_uat_runner.py --cases cases.xlsx --hosts hosts

Dependencies: pandas, openpyxl, requests
"""
import argparse
import json
import os
import re
import sys
import time
from pathlib import Path

import pandas as pd
import requests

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


def run(a):
    from urllib.parse import urlsplit
    c, H, rows = read(a.cases, "Case ID,Method,URL,Expected Status,Body?,Contains?"), {h.casefold() for h in many(a.hosts)}, []
    token = os.environ.get("UAT_API_TOKEN", "")
    for r in c.to_dict("records"):
        u, m, body, word = txt(r["URL"]), txt(r["Method"]).upper() or "GET", txt(r["Body"]), txt(r["Contains"])
        want, z = to_num(r["Expected Status"]), urlsplit(u)
        row = {"Case ID": txt(r["Case ID"]), "Method": m, "URL": u.split("?")[0], "預期": want, "實際": None, "秒": None, "結果": "", "回應摘要": ""}
        rows.append(row)
        data = None
        if z.scheme not in ("http", "https") or (z.hostname or "").casefold() not in H:
            row["結果"] = f"❌ 網域「{z.hostname or u}」唔喺容許清單，冇發送"
            continue
        if m not in ("GET", "POST", "PUT", "PATCH", "DELETE", "HEAD") or want is None:
            row["結果"] = "❌ Method 或 Expected Status 唔啱，冇發送"
            continue
        if body:
            try:
                data = json.loads(body)
            except ValueError:
                row["結果"] = "❌ Body 唔係有效 JSON，冇發送"
                continue
        if not a.send:
            row["結果"] = "可以發送"
            continue
        t = time.time()
        try:
            q = requests.request(m, u, json=data, timeout=float(a.timeout), allow_redirects=False, headers={"Authorization": f"Bearer {token}"} if token else {})
        except requests.exceptions.RequestException as e:
            row["結果"] = f"❌ 連線失敗（{type(e).__name__}）"
            continue
        row["實際"], row["秒"] = q.status_code, round(time.time() - t, 2)
        show_text = q.text.replace(token, "***") if token else q.text
        row["回應摘要"] = show_text[:300]
        P = ([f"❌ 狀態碼唔同"] if q.status_code != want else []) + ([f"❌ 回應冇「{word}」"] if word and word not in q.text else [])
        row["結果"] = "；".join(P) or "通過"
    p = save({"Results": rows}, a.out, a.cases, "API_UAT_Results.xlsx")
    ok = sum(r["結果"] in ("通過", "可以發送") for r in rows)
    print(f"✅ {len(rows)} 個個案，{'通過' if a.send else '可以發送'} {ok}，有問題 {len(rows) - ok} -> {p}" + ("" if a.send else "\n而家只係檢查，未有發送任何請求；確認後加 --send"))


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='API UAT 個案批量執行器')
    ap.add_argument("--cases", help='個案表，欄位：Case ID、Method、URL、Expected Status，可加 Body（JSON）、Contains（必填）')
    ap.add_argument("--hosts", help='容許嘅測試網域，用 ; 分隔，例如 uat.example.com（必填）')
    ap.add_argument("--timeout", default='30', help='每個請求最多等幾多秒')
    ap.add_argument("--send", action="store_true", help='真正發送（唔填就只檢查個案表同網域）')
    ap.add_argument("--map", default="", help="欄名對照，例如 Case ID=個案號碼;Status=結果")
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--cases', a.cases), ('--hosts', a.hosts),):
        if not value:
            fail(f"請填寫 {flag}")
    MAP.update(x.split("=", 1) for x in a.map.split(";") if "=" in x)
    run(a)


if __name__ == "__main__":
    main()
