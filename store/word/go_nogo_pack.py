#!/usr/bin/env python3
"""Go / No-Go 決策資料包 (covers n300_py_113)

整合完成準則、未關閉缺陷、遷移差異同風險，產生 Word 決策摘要，建議由負責人填寫。

Input :
    --criteria   完成準則表，欄位：準則、門檻、實際、結果（可以直接用完成準則評估工具嘅輸出）（必填）
    --defects    缺陷表，欄位：Defect ID、Severity、Status，可加 Title、Workaround
    --migration  遷移核對表，欄位：資料表、結果（可以直接用控制總數核對工具嘅輸出）
    --risks      風險表，欄位：Risk、Impact、Likelihood（1 至 5），可加 Mitigation、Owner
    --project    項目名稱（預設 項目）
    --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
Output:
    Go_NoGo.docx，列出事實同未符合項；決定同簽署由負責人填寫
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python go_nogo_pack.py --criteria criteria.xlsx

Dependencies: pandas, openpyxl, python-docx
"""
import argparse
import collections
import datetime as dt
import os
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


def show(v):
    """報告用文字：日期只顯示日子。"""
    return f"{v:%Y-%m-%d}" if isinstance(v, (dt.datetime, pd.Timestamp)) and not pd.isna(v) and v == v.normalize() else txt(v)


def is_closed(v):
    return txt(v).casefold() in ("closed", "done", "verified", "關閉", "已關閉", "完成", "已完成")


def severity(v):
    """嚴重程度統一做 Critical、High、Medium、Low。"""
    s = txt(v).casefold()
    for name, words in (("Critical", "critical|blocker|嚴重|致命|1"), ("High", "high|major|高|2"), ("Medium", "medium|normal|中|3"), ("Low", "low|minor|trivial|低|4")):
        if s in words.split("|"):
            return name
    return txt(v) or "（空白）"


def add_table(doc, head, rows):
    """喺 Word 加有格線同粗體標題嘅表。"""
    t = doc.add_table(rows=1, cols=len(head))
    t.style = "Table Grid"
    for c, h in zip(t.rows[0].cells, head):
        c.text = ""
        c.paragraphs[0].add_run(str(h)).bold = True
    for r in rows:
        for c, v in zip(t.add_row().cells, r):
            c.text = show(v)
    return t


def run(a):
    c = read(a.criteria, "準則,門檻,實際,結果")
    doc = Document()
    doc.add_heading(f"{a.project}　Go / No-Go 決策資料", 0)
    doc.add_paragraph(f"資料日期：{dt.date.today()}")
    bad, facts = c[key(c["結果"]).str.startswith("❌")], []
    facts.append(f"完成準則：{len(c) - len(bad)}/{len(c)} 項符合" + (f"，未符合：{'、'.join(key(bad['準則']))}" if len(bad) else ""))
    parts = [("1. 完成準則", ["準則", "門檻", "實際", "結果"], [[r[k] for k in ("準則", "門檻", "實際", "結果")] for r in c.to_dict("records")])]
    if a.defects:
        d = read(a.defects, "Defect ID,Severity,Status,Title?,Workaround?")
        d["s"] = d["Severity"].map(severity)
        op = d[~d["Status"].map(is_closed)]
        k = collections.Counter(op["s"])
        facts.append(f"未關閉缺陷：{len(op)} 張" + (f"（{'、'.join(f'{x} {n}' for x, n in k.most_common())}）" if len(op) else ""))
        top = op[op["s"].isin(["Critical", "High"])]
        parts.append(("2. 未關閉 Critical / High 缺陷", ["缺陷", "嚴重程度", "標題", "臨時方法"], [[txt(r["Defect ID"]), r["s"], txt(r["Title"]), txt(r["Workaround"]) or "【待補充】"] for r in top.to_dict("records")]))
    if a.migration:
        m = read(a.migration, "資料表,結果")
        f = m[key(m["結果"]).str.startswith("❌")]
        facts.append(f"資料遷移：{len(m) - len(f)}/{len(m)} 個資料表通過")
        parts.append(("3. 遷移差異", ["資料表", "結果"], [[txt(r["資料表"]), txt(r["結果"])] for r in f.to_dict("records")]))
    if a.risks:
        r0 = read(a.risks, "Risk,Impact,Likelihood,Mitigation?,Owner?")
        r0["x"] = (num(r0["Impact"]) * num(r0["Likelihood"])).fillna(0)
        facts.append(f"高風險（15 分或以上）：{int((r0['x'] >= 15).sum())} 項")
        parts.append(("4. 主要風險", ["風險", "分數", "應對", "負責人"], [[txt(r["Risk"]), f"{r['x']:g}", txt(r["Mitigation"]) or "【待補充】", txt(r["Owner"]) or "【待補充】"] for r in r0.sort_values("x", ascending=False).head(10).to_dict("records")]))
    doc.add_heading("重點", 1)
    for x in facts:
        doc.add_paragraph(x, style="List Bullet")
    for title, head, rows in parts:
        doc.add_heading(title, 1)
        add_table(doc, head, rows) if rows else doc.add_paragraph("冇")
    doc.add_heading("建議同決定（由負責人填寫）", 1)
    add_table(doc, ["項目", "內容"], [["建議（Go / 有條件 Go / No-Go）", ""], ["條件", ""], ["理由", ""], ["決定人", ""], ["簽名及日期", ""]])
    p = out_path(a.out, a.criteria, "Go_NoGo.docx")
    doc.save(p)
    print("✅ 已產生決策資料：\n  " + "\n  ".join(facts) + f"\n-> {p}")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='Go / No-Go 決策資料包')
    ap.add_argument("--criteria", help='完成準則表，欄位：準則、門檻、實際、結果（可以直接用完成準則評估工具嘅輸出）（必填）')
    ap.add_argument("--defects", help='缺陷表，欄位：Defect ID、Severity、Status，可加 Title、Workaround')
    ap.add_argument("--migration", help='遷移核對表，欄位：資料表、結果（可以直接用控制總數核對工具嘅輸出）')
    ap.add_argument("--risks", help='風險表，欄位：Risk、Impact、Likelihood（1 至 5），可加 Mitigation、Owner')
    ap.add_argument("--project", default='項目', help='項目名稱')
    ap.add_argument("--map", default="", help="欄名對照，例如 Case ID=個案號碼;Status=結果")
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--criteria', a.criteria),):
        if not value:
            fail(f"請填寫 {flag}")
    MAP.update(x.split("=", 1) for x in a.map.split(";") if "=" in x)
    run(a)


if __name__ == "__main__":
    main()
