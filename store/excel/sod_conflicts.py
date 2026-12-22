#!/usr/bin/env python3
"""職責分離 (SoD) 衝突檢查 (covers n300_py_092)

按衝突規則表（例如建立供應商同批核付款）檢查每個用戶，列出涉及角色同權限。

Input :
    --users      用戶角色表，欄位：User、Role（多個用 ; 分隔）（必填）
    --roles      角色權限表，欄位：Role、Permission（必填）
    --rules      衝突規則表，欄位：Permission A、Permission B，可加 Risk、Description（必填）
    --approved   已批准例外表，欄位：User、Permission A、Permission B
    --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
Output:
    SoD_Conflicts.xlsx，工作表：Conflicts、By User、Role Conflicts（單一角色本身有衝突）
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python sod_conflicts.py --users users.xlsx --roles roles.xlsx --rules rules.xlsx

Dependencies: pandas, openpyxl
"""
import argparse
import collections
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
    P, U = {}, {}
    for r in read(a.roles, "Role,Permission").to_dict("records"):
        P.setdefault(txt(r["Role"]).casefold(), set()).update(x.casefold() for x in many(r["Permission"]))
    for r in read(a.users, "User,Role").to_dict("records"):
        U.setdefault(txt(r["User"]), {}).update({x.casefold(): x for x in many(r["Role"])})
    R = [(txt(r["Permission A"]), txt(r["Permission B"]), txt(r["Risk"]), txt(r["Description"])) for r in read(a.rules, "Permission A,Permission B,Risk?,Description?").to_dict("records")]
    OK = {(txt(r["User"]).casefold(), frozenset((txt(r["Permission A"]).casefold(), txt(r["Permission B"]).casefold()))) for r in read(a.approved, "User,Permission A,Permission B").to_dict("records")} if a.approved else set()
    rows, unknown = [], sorted({n for rs in U.values() for k, n in rs.items() if k not in P})
    for u, rs in U.items():
        who = lambda x: [n for k, n in rs.items() if x.casefold() in P.get(k, ())]
        for x, y, risk, desc in R:
            i, j = who(x), who(y)
            if i and j:
                ok = (u.casefold(), frozenset((x.casefold(), y.casefold()))) in OK
                rows.append({"User": u, "Permission A": x, "由角色": "; ".join(i), "Permission B": y, "由角色 ": "; ".join(j), "Risk": risk, "說明": desc, "狀態": "已批准例外" if ok else "❌ 衝突"})
    one = [{"Role": r, "Permission A": x, "Permission B": y, "Risk": k} for r, ps in P.items() for x, y, k, _ in R if x.casefold() in ps and y.casefold() in ps]
    bad = [r for r in rows if r["狀態"].startswith("❌")]
    c = collections.Counter(r["User"] for r in bad)
    e = [{"結果": "冇衝突"}]
    p = save({"Conflicts": rows or e, "By User": [{"User": k, "衝突": n} for k, n in c.most_common()] or e, "Role Conflicts": one or e}, a.out, a.users, "SoD_Conflicts.xlsx")
    print(f"✅ 檢查 {len(U)} 個用戶、{len(R)} 條規則：未批准衝突 {len(bad)} 個，涉及 {len(c)} 人 -> {p}" + (f"\n⚠ 角色權限表冇呢啲角色，未能檢查：{'、'.join(unknown[:10])}" if unknown else ""))


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='職責分離 (SoD) 衝突檢查')
    ap.add_argument("--users", help='用戶角色表，欄位：User、Role（多個用 ; 分隔）（必填）')
    ap.add_argument("--roles", help='角色權限表，欄位：Role、Permission（必填）')
    ap.add_argument("--rules", help='衝突規則表，欄位：Permission A、Permission B，可加 Risk、Description（必填）')
    ap.add_argument("--approved", help='已批准例外表，欄位：User、Permission A、Permission B')
    ap.add_argument("--map", default="", help="欄名對照，例如 Case ID=個案號碼;Status=結果")
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--users', a.users), ('--roles', a.roles), ('--rules', a.rules),):
        if not value:
            fail(f"請填寫 {flag}")
    MAP.update(x.split("=", 1) for x in a.map.split(";") if "=" in x)
    run(a)


if __name__ == "__main__":
    main()
