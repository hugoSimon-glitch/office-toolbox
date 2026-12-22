#!/usr/bin/env python3
"""狀態流程轉換個案產生器 (covers n300_py_006)

輸入單據狀態轉換表（草稿、待批、已批、已過帳、已取消），產生合法路徑同應該被拒絕嘅非法轉換個案。

Input :
    --flow       狀態轉換表，欄位：From、To，可加 Action、Role（必填）
    --start      起始狀態（留空就用冇其他狀態會去到嘅狀態）
    --max-paths  最多列出幾多條完整路徑（預設 200）
    --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
Output:
    UAT_States.xlsx，工作表：Transitions、Paths、Problems
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python uat_state_cases.py --flow flow.xlsx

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
    d = read(a.flow, "From,To,Action?,Role?")
    E = [(txt(r["From"]), txt(r["To"]), txt(r["Action"]), txt(r["Role"])) for r in d.to_dict("records")]
    S = list(dict.fromkeys(x for e in E for x in e[:2] if x))
    nxt = {s: list(dict.fromkeys(t for f, t, *_ in E if f == s)) for s in S}
    starts = [a.start] if a.start else [s for s in S if not any(t == s and f != s for f, t, *_ in E)]
    if not starts or any(s not in S for s in starts):
        fail("搵唔到起始狀態，請用 --start 指明，現有：" + "、".join(S))
    ok = {e[:2] for e in E}
    rows = [{"類型": "合法", "From": f, "To": t, "操作": act or f"由{f}轉做{t}", "Role": role, "Expected": f"狀態變成{t}，並有操作紀錄"} for f, t, act, role in E]
    rows += [{"類型": "非法", "From": f, "To": t, "操作": f"嘗試由{f}直接轉做{t}", "Role": "", "Expected": f"系統拒絕，狀態保持{f}"} for f in S for t in S if f != t and (f, t) not in ok]
    for i, r in enumerate(rows, 1):
        rows[i - 1] = {"Case ID": f"ST-{i:04d}", **r, "Result": ""}
    paths, stack = [], [[s] for s in reversed(starts)]
    while stack and len(paths) < int(a.max_paths):
        path = stack.pop()
        more = [t for t in nxt[path[-1]] if t not in path]
        if more:
            stack += [path + [t] for t in reversed(more)]
        else:
            paths.append({"路徑": len(paths) + 1, "步數": len(path) - 1, "流程": " → ".join(path)})
    seen, todo = set(), list(starts)
    while todo:
        s = todo.pop()
        if s not in seen:
            seen.add(s)
            todo += nxt[s]
    prob = [{"問題": "❌ 由起始狀態去唔到", "狀態": s} for s in S if s not in seen] + [{"問題": "⚠ 終點狀態，請確認係咪正確", "狀態": s} for s in S if not nxt[s]]
    p = save({"Transitions": rows, "Paths": paths, "Problems": prob or [{"結果": "冇問題"}]}, a.out, a.flow, "UAT_States.xlsx")
    print(f"✅ {len(S)} 個狀態：合法 {len(E)} 個、非法 {len(rows) - len(E)} 個個案，完整路徑 {len(paths)} 條 -> {p}")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='狀態流程轉換個案產生器')
    ap.add_argument("--flow", help='狀態轉換表，欄位：From、To，可加 Action、Role（必填）')
    ap.add_argument("--start", help='起始狀態（留空就用冇其他狀態會去到嘅狀態）')
    ap.add_argument("--max-paths", default='200', help='最多列出幾多條完整路徑')
    ap.add_argument("--map", default="", help="欄名對照，例如 Case ID=個案號碼;Status=結果")
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--flow', a.flow),):
        if not value:
            fail(f"請填寫 {flag}")
    MAP.update(x.split("=", 1) for x in a.map.split(";") if "=" in x)
    run(a)


if __name__ == "__main__":
    main()
