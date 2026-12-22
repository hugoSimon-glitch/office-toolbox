#!/usr/bin/env python3
"""UAT 經驗總結報告初稿 (covers n300_py_119)

整合缺陷原因、延誤同問卷意見，產生做得好、要改善同跟進事項初稿。

Input :
    --defects    缺陷表，欄位：Defect ID、Cause（原因），可加 Severity、Module、Created、Closed（必填）
    --delays     延誤表，欄位：Task、Planned、Actual，可加 Reason
    --survey     問卷表，欄位：Module、Score，可加 Comment
    --project    項目名稱（預設 UAT）
    --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
Output:
    UAT_Lessons.docx，初稿有數據依據，具體做法由團隊補充
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python uat_lessons_report.py --defects defects.xlsx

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


def show(v):
    """報告用文字：日期只顯示日子。"""
    return f"{v:%Y-%m-%d}" if isinstance(v, (dt.datetime, pd.Timestamp)) and not pd.isna(v) and v == v.normalize() else txt(v)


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
    d = read(a.defects, "Defect ID,Cause,Severity?,Module?,Created?,Closed?")
    if d.empty:
        fail("缺陷表冇資料")
    doc, good, bad, act = Document(), [], [], []
    cause, n = collections.Counter(key(d["Cause"]).replace("", "（未分類）")), len(d)
    for k, v in cause.most_common(3):
        bad.append(f"「{k}」佔缺陷 {v / n:.0%}（{v}/{n}）")
        act.append((f"減少「{k}」類缺陷", f"{v} 張"))
    if (key(d["Module"]) != "").any():
        k, v = collections.Counter(x for x in key(d["Module"]) if x).most_common(1)[0]
        bad.append(f"{k} 模組缺陷最多（{v} 張）")
    fix = (day(d["Closed"]) - day(d["Created"])).dt.days.dropna()
    fix = fix[fix >= 0]
    if len(fix):
        (good if fix.median() <= 5 else bad).append(f"缺陷修復中位數 {fix.median():g} 日，九成喺 {fix.quantile(.9):.0f} 日內完成")
    tabs = [("缺陷原因", ["原因", "數量", "佔比"], [[k, v, f"{v / n:.0%}"] for k, v in cause.most_common()])]
    if a.delays:
        t = read(a.delays, "Task,Planned,Actual,Reason?")
        t["d"] = (day(t["Actual"]) - day(t["Planned"])).dt.days
        late, known = t[t["d"] > 0].sort_values("d", ascending=False), t["d"].notna().sum()
        if known:
            (good if len(late) <= known * .2 else bad).append(f"{known} 項工作有 {known - len(late)} 項準時，{len(late)} 項延誤")
        for r in late.head(3).to_dict("records"):
            act.append((f"檢討「{txt(r['Task'])}」延誤", f"遲 {r['d']:g} 日；{txt(r['Reason']) or '原因待補'}"))
        tabs.append(("延誤工作", ["工作", "遲幾多日", "原因"], [[txt(r["Task"]), f"{r['d']:g}", txt(r["Reason"]) or "【待補充】"] for r in late.to_dict("records")]))
    if a.survey:
        s = read(a.survey, "Module,Score,Comment?")
        s["s"] = num(s["Score"])
        g = s.groupby(key(s["Module"]))["s"].mean().dropna().sort_values(ascending=False)
        if len(g):
            good.append(f"用戶對 {g.index[0]} 評分最高（{g.iloc[0]:.1f}）")
            if len(g) > 1:
                bad.append(f"用戶對 {g.index[-1]} 評分最低（{g.iloc[-1]:.1f}）")
        tabs.append(("用戶意見", ["模組", "評分", "意見"], [[txt(r["Module"]), txt(r["Score"]), txt(r["Comment"])] for r in s.to_dict("records") if txt(r["Comment"])]))
    doc.add_heading(f"{a.project} 經驗總結（初稿）", 0)
    doc.add_paragraph(f"日期：{dt.date.today()}。以下重點由數據自動整理，請由團隊確認並補充原因同做法。")
    for title, items in (("做得好", good), ("要改善", bad)):
        doc.add_heading(title, 1)
        for x in [*items, "【待團隊補充】"]:
            doc.add_paragraph(x, style="List Bullet")
    doc.add_heading("跟進事項", 1)
    add_table(doc, ["事項", "依據", "具體做法", "負責人", "限期"], [[x, y, "【待補充】", "", ""] for x, y in act])
    doc.add_heading("附錄", 1)
    for title, head, rows in tabs:
        doc.add_heading(title, 2)
        add_table(doc, head, rows) if rows else doc.add_paragraph("冇")
    p = out_path(a.out, a.defects, "UAT_Lessons.docx")
    doc.save(p)
    print(f"✅ 做得好 {len(good)} 點、要改善 {len(bad)} 點、跟進 {len(act)} 項 -> {p}")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='UAT 經驗總結報告初稿')
    ap.add_argument("--defects", help='缺陷表，欄位：Defect ID、Cause（原因），可加 Severity、Module、Created、Closed（必填）')
    ap.add_argument("--delays", help='延誤表，欄位：Task、Planned、Actual，可加 Reason')
    ap.add_argument("--survey", help='問卷表，欄位：Module、Score，可加 Comment')
    ap.add_argument("--project", default='UAT', help='項目名稱')
    ap.add_argument("--map", default="", help="欄名對照，例如 Case ID=個案號碼;Status=結果")
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--defects', a.defects),):
        if not value:
            fail(f"請填寫 {flag}")
    MAP.update(x.split("=", 1) for x in a.map.split(";") if "=" in x)
    run(a)


if __name__ == "__main__":
    main()
