#!/usr/bin/env python3
"""截圖檔按個案步驟自動改名 (covers n300_py_032)

按拍攝時間將截圖對應到執行紀錄，改名為個案、步驟同時間格式，改名前先預覽。

Input :
    --folder     截圖資料夾（必填）
    --log        執行紀錄表，欄位：Case ID、Start，可加 End、Step（必填）
    --gap        冇填 End 時，最多當幾多分鐘內屬於該個案（預設 10）
    --apply      真正改名（唔填就只預覽）
    --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
Output:
    UAT_Screenshot_Plan.xlsx；加 --apply 先會改名，未配對嘅圖片唔會郁
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python uat_rename_screenshots.py --folder folder --log log.xlsx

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


def files(folder, *exts, deep=True):
    d = Path(folder or ".")
    if not d.is_dir():
        fail(f"搵唔到資料夾：{folder}")
    hits = sorted(p for p in (d.rglob("*") if deep else d.glob("*")) if p.is_file() and not p.name.startswith("~$")
                  and (not exts or p.suffix.lower() in exts))
    if not hits:
        fail(f"{d} 入面冇{'、'.join(exts)}檔案" if exts else f"{d} 入面冇檔案")
    return hits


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
    d = read(a.log, "Case ID,Start,End?,Step?")
    d["s"], d["e"] = day(d["Start"]), day(d["End"])
    if d["s"].isna().any():
        fail(f"Start 時間認唔到，請檢查 Excel 第 {'、'.join(str(i + 2) for i in d.index[d['s'].isna()][:10])} 列（格式例如 2026-01-31 14:30）")
    d["e"] = d["e"].fillna(d["s"] + pd.Timedelta(minutes=float(a.gap)))
    plan, count = [], collections.Counter()
    def when(f):
        m = re.search(r"(20\d\d)[-_.]?(\d\d)[-_.]?(\d\d)[^\d]{0,3}(\d\d)[-_.:]?(\d\d)[-_.:]?(\d\d)", f.name)
        try:
            return dt.datetime(*map(int, m.groups())), "檔名"
        except (AttributeError, ValueError):
            return dt.datetime.fromtimestamp(f.stat().st_mtime), "修改時間"
    shots = sorted(((*when(f), f) for f in files(a.folder, ".png", ".jpg", ".jpeg", ".bmp", deep=False)), key=lambda z: (z[0], z[2].name))
    for t, how, f in shots:
        m = d[(d["s"] <= t) & (d["e"] >= t)]
        row = {"原檔名": f.name, "時間": t, "時間來源": how, "Case ID": "", "新檔名": "", "狀態": "⚠ 冇個案配對"}
        if len(m):
            r = m.sort_values("s").iloc[-1]
            case = re.sub(r'[\\/:*?"<>|]+', "_", txt(r["Case ID"]))
            step = txt(r["Step"])
            count[case, step] += 1
            row.update({"Case ID": txt(r["Case ID"]), "新檔名": f"{case}_{'S' + step + '_' if step else ''}{count[case, step]:02d}_{t:%Y%m%d-%H%M%S}{f.suffix.lower()}", "狀態": "可以改名" if len(m) == 1 else "⚠ 多過一個個案，用最近開始嗰個"})
        plan.append(row)
    done = 0
    if a.apply:
        for row in plan:
            if row["新檔名"] and row["新檔名"] != row["原檔名"]:
                q = Path(a.folder) / row["新檔名"]
                if q.exists():
                    row["狀態"] = "❌ 新檔名已存在，冇改名"
                else:
                    (Path(a.folder) / row["原檔名"]).rename(q)
                    row["狀態"] = "已改名"
                    done += 1
    p = save({"Plan": plan}, a.out, a.log, "UAT_Screenshot_Plan.xlsx")
    print(f"✅ {len(plan)} 張截圖，配對到 {sum(bool(r['新檔名']) for r in plan)} 張" + (f"，已改名 {done} 張" if a.apply else "，只係預覽，確認後加 --apply") + f" -> {p}")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='截圖檔按個案步驟自動改名')
    ap.add_argument("--folder", help='截圖資料夾（必填）')
    ap.add_argument("--log", help='執行紀錄表，欄位：Case ID、Start，可加 End、Step（必填）')
    ap.add_argument("--gap", default='10', help='冇填 End 時，最多當幾多分鐘內屬於該個案')
    ap.add_argument("--apply", action="store_true", help='真正改名（唔填就只預覽）')
    ap.add_argument("--map", default="", help="欄名對照，例如 Case ID=個案號碼;Status=結果")
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--folder', a.folder), ('--log', a.log),):
        if not value:
            fail(f"請填寫 {flag}")
    MAP.update(x.split("=", 1) for x in a.map.split(";") if "=" in x)
    run(a)


if __name__ == "__main__":
    main()
