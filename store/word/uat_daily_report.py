#!/usr/bin/env python3
"""UAT 每日狀態報告產生器 (covers n300_py_106)

由執行表同缺陷表產生一頁 Word 日報，包括完成率、通過率、阻塞事項同明日計劃。

Input :
    --cases      執行表，欄位：Case ID、Result，可加 Date、Module、Title、Remark、Round（必填）
    --defects    缺陷表，欄位：Defect ID、Severity、Status，可加 Title、Owner、Created
    --round      只計邊一輪，例如 R2（留空就每個個案計最新一輪；冇 Round 欄就全部計）
    --date       報告日期（留空就係今日）
    --plan       明日計劃，多項用 ; 分隔
    --project    項目名稱（預設 UAT）
    --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
Output:
    UAT_Daily_日期.docx，一頁式日報
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python uat_daily_report.py --cases cases.xlsx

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


def show(v):
    """報告用文字：日期只顯示日子。"""
    return f"{v:%Y-%m-%d}" if isinstance(v, (dt.datetime, pd.Timestamp)) and not pd.isna(v) and v == v.normalize() else txt(v)


def verdict(v):
    """將各種寫法嘅測試結果統一做：通過、失敗、阻塞、未執行。"""
    s = txt(v).casefold()
    if s in ("pass", "passed", "ok", "通過", "合格", "p"):
        return "通過"
    if s in ("fail", "failed", "失敗", "不合格", "f"):
        return "失敗"
    if s in ("blocked", "block", "阻塞", "受阻"):
        return "阻塞"
    return "未執行"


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


def pick_round(df, want):
    """回傳（要計嘅個案, 說明）。同 UAT 主頁一樣：揀咗輪次就只計嗰輪，否則每個個案只計最新一輪。"""
    r = key(df["Round"])
    if want:
        hit = df[r.str.casefold() == want.strip().casefold()]
        if hit.empty:
            fail(f"執行表冇輪次「{want}」，現有：{'、'.join(sorted(set(r) - {''})) or '冇 Round 欄或者全部空白'}")
        return hit.reset_index(drop=True), f"輪次 {want}"
    if (r == "").all():
        return df, ""
    def order(x):
        n = re.search(r"\d+", x)
        return (int(n.group()) if n else -1, x)
    ranked = df.assign(_r=r.map(order), _id=key(df["Case ID"])).sort_values("_r", kind="stable")
    old = ranked["_id"].ne("") & ranked.duplicated("_id", keep="last")
    return df.loc[sorted(ranked.index[~old])].reset_index(drop=True), "每個個案最新一輪"


def run(a):
    c, D = read(a.cases, "Case ID,Result,Date?,Module?,Title?,Remark?,Round?"), pd.Timestamp(a.date) if a.date else pd.Timestamp.today().normalize()
    c["v"] = c["Result"].map(verdict)
    everything = c
    c, scope = pick_round(c, a.round)
    ran = c if a.round else everything  # 今日執行要計埋今日做過嘅舊輪次
    n, k = len(c), collections.Counter(c["v"])
    today = collections.Counter(ran["v"][day(ran["Date"]).dt.normalize() == D])
    run = n - k["未執行"]
    doc = Document()
    doc.add_heading(f"{a.project} UAT 日報　{D:%Y-%m-%d}", 0)
    if scope:
        doc.add_paragraph(f"範圍：{scope}")
    judged = k["通過"] + k["失敗"]
    add_table(doc, ["總個案", "已執行", "完成率", "通過", "失敗", "阻塞", "通過率", "今日執行"], [[n, run, f"{run / n:.0%}" if n else "-", k["通過"], k["失敗"], k["阻塞"], f"{k['通過'] / judged:.0%}" if judged else "-", sum(v for x, v in today.items() if x != "未執行")]])
    if (key(c["Module"]) != "").any():
        doc.add_heading("按模組", 1)
        t = pd.crosstab(key(c["Module"]).replace("", "（空白）"), c["v"]).reindex(columns=["通過", "失敗", "阻塞", "未執行"], fill_value=0)
        add_table(doc, ["模組", *t.columns, "完成率"], [[m, *r, f"{1 - r['未執行'] / r.sum():.0%}"] for m, r in t.iterrows()])
    doc.add_heading("阻塞事項", 1)
    B = c[c["v"] == "阻塞"].to_dict("records")
    for r in B[:10]:
        doc.add_paragraph(f"{txt(r['Case ID'])}　{txt(r['Title'])}　{txt(r['Remark'])}".strip(), style="List Bullet")
    if len(B) > 10:
        doc.add_paragraph(f"另有 {len(B) - 10} 個，請睇執行表。")
    if not B:
        doc.add_paragraph("冇")
    if a.defects:
        d = read(a.defects, "Defect ID,Severity,Status,Title?,Owner?,Created?")
        d["s"], op = d["Severity"].map(severity), ~d["Status"].map(is_closed)
        doc.add_heading("缺陷", 1)
        s = collections.Counter(d["s"][op])
        doc.add_paragraph(f"未關閉 {int(op.sum())} 張（" + "、".join(f"{x} {v}" for x, v in s.most_common()) + f"）；今日新開 {int((day(d['Created']).dt.normalize() == D).sum())} 張。")
        top = d[op & d["s"].isin(["Critical", "High"])]
        if len(top):
            add_table(doc, ["缺陷", "嚴重程度", "標題", "負責人"], [[txt(r["Defect ID"]), r["s"], txt(r["Title"]), txt(r["Owner"])] for r in top.head(10).to_dict("records")])
    doc.add_heading("明日計劃", 1)
    for x in many(a.plan) or ["【待補充】"]:
        doc.add_paragraph(x, style="List Bullet")
    p = out_path(a.out, a.cases, f"UAT_Daily_{D:%Y%m%d}.docx")
    doc.save(p)
    shown = f"（{scope}）" if scope else ""
    print(f"✅ 完成率 {run}/{n}，通過 {k['通過']}、失敗 {k['失敗']}、阻塞 {k['阻塞']}{shown} -> {p}")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='UAT 每日狀態報告產生器')
    ap.add_argument("--cases", help='執行表，欄位：Case ID、Result，可加 Date、Module、Title、Remark、Round（必填）')
    ap.add_argument("--defects", help='缺陷表，欄位：Defect ID、Severity、Status，可加 Title、Owner、Created')
    ap.add_argument("--round", default="", help="只計邊一輪，例如 R2（留空就每個個案計最新一輪；冇 Round 欄就全部計）")
    ap.add_argument("--date", help='報告日期（留空就係今日）')
    ap.add_argument("--plan", help='明日計劃，多項用 ; 分隔')
    ap.add_argument("--project", default='UAT', help='項目名稱')
    ap.add_argument("--map", default="", help="欄名對照，例如 Case ID=個案號碼;Status=結果")
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--cases', a.cases),):
        if not value:
            fail(f"請填寫 {flag}")
    MAP.update(x.split("=", 1) for x in a.map.split(";") if "=" in x)
    run(a)


if __name__ == "__main__":
    main()
