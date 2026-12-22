#!/usr/bin/env python3
"""多語言畫面文字匯出檔檢查 (covers n300_py_089)

比較中英文翻譯檔，列出漏譯、變數標記唔一致、過長文字同繁簡混用。

Input :
    --file       翻譯表，要有 Key 同各語言欄（必填）
    --base       原文欄名（預設 EN）
    --target     譯文欄名（預設 ZH）
    --script     譯文應該用嘅字體：trad 繁體、simp 簡體、none 唔檢查（預設 trad）
    --max-len    譯文最多字數（留空唔檢查）
    --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
Output:
    Translation_Check.xlsx，列出漏譯、變數標記唔同、太長同繁簡混用
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python ui_translation_check.py --file file.xlsx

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
    d, rows = read(a.file, f"Key,{a.base},{a.target}"), []
    if a.script not in ("trad", "simp", "none"):
        fail("--script 只可以係 trad、simp 或 none")
    def can(c, enc):
        try:
            c.encode(enc)
            return True
        except UnicodeEncodeError:
            return False
    TAG = re.compile(r"\{\{?\s*[\w.]*\s*\}?\}|%(?:\d+\$)?[sdif]|%\w+%|\$\{\w+\}|</?\w+[^>]*>|\\n")
    dup = key(d["Key"]).duplicated(keep=False)
    for i, r in enumerate(d.to_dict("records")):
        k, s, t = txt(r["Key"]), txt(r[a.base]), txt(r[a.target])
        P = ["❌ Key 重複"] if dup[i] and k else ["❌ 冇 Key"] if not k else []
        if s and not t:
            P.append("❌ 漏譯")
        elif t and not s:
            P.append("⚠ 有譯文但冇原文")
        elif s and t:
            x, y = (collections.Counter(re.sub(r"\s", "", z) for z in TAG.findall(q)) for q in (s, t))
            if x != y:
                P.append("❌ 變數或標籤唔一致：" + "、".join([f"少咗 {z}" for z in (x - y)] + [f"多咗 {z}" for z in (y - x)]))
            if s == t and re.search(r"[A-Za-z]{3}", TAG.sub("", s)):
                P.append("⚠ 同原文一樣，可能未翻譯")
            wrong = [c for c in dict.fromkeys(t) if "\u4e00" <= c <= "\u9fff" and (can(c, "gb2312") and not can(c, "big5") if a.script == "trad" else can(c, "big5") and not can(c, "gb2312") if a.script == "simp" else False)]
            if wrong:
                P.append(f"❌ 有{'簡體' if a.script == 'trad' else '繁體'}字：{''.join(wrong)}")
            if a.max_len and len(t) > int(a.max_len):
                P.append(f"⚠ 超過 {a.max_len} 字（{len(t)}）")
            if (s.rstrip()[-1:] in ":：") != (t.rstrip()[-1:] in ":："):
                P.append("⚠ 結尾冒號唔一致")
        rows += [{"Excel 列": i + 2, "Key": k, a.base: s, a.target: t, "問題": m} for m in P]
    kinds = collections.Counter(re.split(r"[：（]", r["問題"])[0] for r in rows)
    p = save({"Issues": rows or [{"結果": "冇問題"}], "Summary": [{"問題": k, "數量": n} for k, n in kinds.most_common()] or [{"結果": "冇問題"}]}, a.out, a.file, "Translation_Check.xlsx")
    print(f"✅ 檢查 {len(d)} 個字串，問題 {len(rows)} 個 -> {p}")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='多語言畫面文字匯出檔檢查')
    ap.add_argument("--file", help='翻譯表，要有 Key 同各語言欄（必填）')
    ap.add_argument("--base", default='EN', help='原文欄名')
    ap.add_argument("--target", default='ZH', help='譯文欄名')
    ap.add_argument("--script", default='trad', help='譯文應該用嘅字體：trad 繁體、simp 簡體、none 唔檢查')
    ap.add_argument("--max-len", help='譯文最多字數（留空唔檢查）')
    ap.add_argument("--map", default="", help="欄名對照，例如 Case ID=個案號碼;Status=結果")
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--file', a.file),):
        if not value:
            fail(f"請填寫 {flag}")
    MAP.update(x.split("=", 1) for x in a.map.split(";") if "=" in x)
    run(a)


if __name__ == "__main__":
    main()
