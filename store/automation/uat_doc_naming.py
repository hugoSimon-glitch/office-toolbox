#!/usr/bin/env python3
"""UAT 文件版本齊全與命名檢查 (covers n300_py_120)

按命名規則檢查計劃、個案、報告同簽收檔，列出錯名、舊版本同缺少文件。

Input :
    --folder     UAT 文件資料夾（必填）
    --pattern    命名規則，可用 {type}、{module}、{version}、{date}（預設 {type}_{module}_v{version}）
    --required   必備文件表，欄位：Type、Module
    --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
Output:
    UAT_Doc_Check.xlsx，工作表：Files（錯名同舊版本）、Missing；唔會改名或刪除
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python uat_doc_naming.py --folder folder

Dependencies: pandas, openpyxl, python-docx
"""
import argparse
import collections
import datetime as dt
import os
import re
import sys
from pathlib import Path

import pandas as pd
from docx import Document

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
    part = {"type": r"(?P<type>[^_]+)", "module": r"(?P<module>[^_]+)", "version": r"(?P<version>\d+(?:\.\d+)*)", "date": r"(?P<date>\d{8})"}
    names = re.findall(r"\{(\w+)\}", a.pattern)
    if wrong := [x for x in names if x not in part] or ([] if len(set(names)) == len(names) and "type" in names else ["type"]):
        fail(f"--pattern 有問題（{'、'.join(wrong)}），每個變數只可以出現一次，而且要有 {{type}}")
    rx = re.compile("".join(part[x[1:-1]] if x.startswith("{") else re.escape(x) for x in re.split(r"(\{\w+\})", a.pattern)), re.I)
    fs = files(a.folder, ".docx", ".xlsx", ".xlsm", ".pdf", ".pptx", ".doc", ".xls")
    rows, G = [], {}
    for f in fs:
        m = rx.fullmatch(f.stem)
        g = m.groupdict() if m else {}
        r = {"檔案": f.relative_to(a.folder).as_posix(), "Type": g.get("type", ""), "Module": g.get("module", ""), "Version": g.get("version", ""), "修改日期": dt.datetime.fromtimestamp(f.stat().st_mtime).strftime("%Y-%m-%d"), "結果": "正確"}
        if not m:
            r["結果"] = "⚠ 似副本或暫存檔" if re.search(r"(?i)copy|副本|\(\d+\)|final|temp|~", f.stem) else "❌ 唔符合命名規則"
        elif g.get("date") and pd.isna(pd.to_datetime(g["date"], format="%Y%m%d", errors="coerce")):
            r["結果"] = "❌ 檔名日期無效"
        else:
            G.setdefault((r["Type"].casefold(), r["Module"].casefold(), f.suffix.lower()), []).append((tuple(map(int, (g.get("version") or "0").split("."))), g.get("date") or "", r))
        rows.append(r)
    for v in G.values():
        top = max(x[:2] for x in v)
        same_v = [x for x in v if x[:2] == top]
        for x in v:
            if x[:2] != top:
                x[2]["結果"] = "⚠ 舊版本"
            elif len(same_v) > 1:
                x[2]["結果"] = "❌ 同一版本有多過一個檔案"
    have, S = {k[:2] for k in G}, {"Files": rows}
    miss = []
    if a.required:
        miss = [{"Type": txt(r["Type"]), "Module": txt(r["Module"]), "結果": "❌ 缺少"} for r in read(a.required, "Type,Module").to_dict("records") if (txt(r["Type"]).casefold(), txt(r["Module"]).casefold()) not in have]
        S["Missing"] = miss or [{"結果": "文件齊全"}]
    p = save(S, a.out, a.folder, "UAT_Doc_Check.xlsx")
    c = collections.Counter(r["結果"][0] for r in rows)
    print(f"✅ {len(rows)} 個文件：錯名或重複 {c['❌']}、舊版本或副本 {c['⚠']}，缺少 {len(miss)} 份 -> {p}")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='UAT 文件版本齊全與命名檢查')
    ap.add_argument("--folder", help='UAT 文件資料夾（必填）')
    ap.add_argument("--pattern", default='{type}_{module}_v{version}', help='命名規則，可用 {type}、{module}、{version}、{date}')
    ap.add_argument("--required", help='必備文件表，欄位：Type、Module')
    ap.add_argument("--map", default="", help="欄名對照，例如 Case ID=個案號碼;Status=結果")
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--folder', a.folder),):
        if not value:
            fail(f"請填寫 {flag}")
    MAP.update(x.split("=", 1) for x in a.map.split(";") if "=" in x)
    run(a)


if __name__ == "__main__":
    main()
