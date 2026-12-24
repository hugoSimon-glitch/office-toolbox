#!/usr/bin/env python3
"""UAT 完成準則 (Exit Criteria) 評估 (covers n300_py_107)

按設定門檻檢查執行率、通過率同嚴重缺陷，逐項顯示符合或未符合同證據位置。

Input :
    --cases      執行表，欄位：Case ID、Result，可加 Priority、Module、Evidence、Round（必填）
    --defects    缺陷表，欄位：Defect ID、Severity、Status（必填）
    --round      只計邊一輪，例如 R2（留空就每個個案計最新一輪；冇 Round 欄就全部計）
    --min-exec   最低執行率（百分比）（預設 100）
    --min-pass   最低通過率（通過 ÷ 已執行，百分比）（預設 95）
    --max-critical 最多幾多張未關閉 Critical（預設 0）
    --max-high   最多幾多張未關閉 High（預設 0）
    --max-medium 最多幾多張未關閉 Medium（預設 10）
    --must       必須全部通過嘅優先級（預設 P1;Must;必測;High）
    --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
Output:
    UAT_Exit_Criteria.xlsx，工作表：Criteria、Open Items、By Module
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python uat_exit_criteria.py --cases cases.xlsx --defects defects.xlsx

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
    c, d = read(a.cases, "Case ID,Result,Priority?,Module?,Evidence?,Round?"), read(a.defects, "Defect ID,Severity,Status")
    if c.empty:
        fail("執行表冇個案")
    c, scope = pick_round(c, a.round)
    c["v"], d["s"] = c["Result"].map(verdict), d["Severity"].map(severity)
    n, run, ok = len(c), int((c["v"] != "未執行").sum()), int((c["v"] == "通過").sum())
    op = d[~d["Status"].map(is_closed)]
    sev, R, src = collections.Counter(op["s"]), [], Path(a.cases).name + (f"（{scope}）" if scope else "")
    def add(name, want, got, good, where):
        R.append({"準則": name, "門檻": want, "實際": got, "結果": "符合" if good else "❌ 未符合", "證據位置": where})
    ex, ps = run / n * 100, ok / run * 100 if run else 0
    add("執行率", f"≥ {a.min_exec}%", f"{ex:.1f}%（{run}/{n}）", ex + 1e-9 >= float(a.min_exec), f"{src}：Result 欄")
    add("通過率", f"≥ {a.min_pass}%", f"{ps:.1f}%（{ok}/{run}）", bool(run) and ps + 1e-9 >= float(a.min_pass), f"{src}：Result 欄")
    must = {x.casefold() for x in many(a.must)}
    m = c[key(c["Priority"]).str.casefold().isin(must)]
    if len(m):
        bad = int((m["v"] != "通過").sum())
        add("必測個案全部通過", "0 個未通過", f"{bad} 個未通過（共 {len(m)} 個）", not bad, f"{src}：Priority 欄")
    for s, lim in (("Critical", a.max_critical), ("High", a.max_high), ("Medium", a.max_medium)):
        add(f"未關閉 {s} 缺陷", f"≤ {lim}", sev[s], sev[s] <= int(lim), Path(a.defects).name)
    odd = [s for s in sev if s not in ("Critical", "High", "Medium", "Low")]
    if odd:
        add("缺陷嚴重程度齊全", "全部已分級", f"{sum(sev[s] for s in odd)} 張未能分級", False, Path(a.defects).name)
    if (key(c["Evidence"]) != "").any():
        miss = int(((key(c["Evidence"]) == "") & (c["v"] == "通過")).sum())
        add("通過個案有證據", "0 個欠證據", f"{miss} 個", not miss, f"{src}：Evidence 欄")
    I = [{"類型": "個案", "編號": txt(r["Case ID"]), "狀態": r["v"], "Module": txt(r["Module"])} for r in c.to_dict("records") if r["v"] != "通過"] + [{"類型": "缺陷", "編號": txt(r["Defect ID"]), "狀態": f"{r['s']}／{txt(r['Status'])}", "Module": ""} for r in op.to_dict("records")]
    g = pd.crosstab(key(c["Module"]).replace("", "（空白）"), c["v"]).rename_axis("Module").reset_index()
    p = save({"Criteria": R, "Open Items": I or [{"結果": "冇"}], "By Module": g}, a.out, a.cases, "UAT_Exit_Criteria.xlsx")
    bad = [r["準則"] for r in R if r["結果"] != "符合"]
    shown = f"範圍：{scope}（{n} 個個案）。" if scope else ""
    print(f"{'✅ 全部準則符合' if not bad else '❌ 未符合：' + '、'.join(bad)} -> {p}\n{shown}結果只供參考，最終決定由業務負責人作出。")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='UAT 完成準則 (Exit Criteria) 評估')
    ap.add_argument("--cases", help='執行表，欄位：Case ID、Result，可加 Priority、Module、Evidence、Round（必填）')
    ap.add_argument("--defects", help='缺陷表，欄位：Defect ID、Severity、Status（必填）')
    ap.add_argument("--round", default="", help="只計邊一輪，例如 R2（留空就每個個案計最新一輪；冇 Round 欄就全部計）")
    ap.add_argument("--min-exec", default='100', help='最低執行率（百分比）')
    ap.add_argument("--min-pass", default='95', help='最低通過率（通過 ÷ 已執行，百分比）')
    ap.add_argument("--max-critical", default='0', help='最多幾多張未關閉 Critical')
    ap.add_argument("--max-high", default='0', help='最多幾多張未關閉 High')
    ap.add_argument("--max-medium", default='10', help='最多幾多張未關閉 Medium')
    ap.add_argument("--must", default='P1;Must;必測;High', help='必須全部通過嘅優先級')
    ap.add_argument("--map", default="", help="欄名對照，例如 Case ID=個案號碼;Status=結果")
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--cases', a.cases), ('--defects', a.defects),):
        if not value:
            fail(f"請填寫 {flag}")
    MAP.update(x.split("=", 1) for x in a.map.split(";") if "=" in x)
    run(a)


if __name__ == "__main__":
    main()
