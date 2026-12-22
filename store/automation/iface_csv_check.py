#!/usr/bin/env python3
"""CSV 介面檔規格驗證器 (covers n300_py_080)

檢查編碼、分隔符、欄數、必填、日期、可選值同結尾控制列，並輸出錯誤明細。

Input :
    --file       CSV 介面檔（必填）
    --spec       規格表，欄位：Field、Type（text / number / date），可加 Required、MaxLen、Values、Format、Unique（必填）
    --delimiter  分隔符（Tab 請填 tab）（預設 ,）
    --encoding   預期編碼（預設 utf-8）
    --trailer    結尾控制列開頭文字，例如 TRL；格式：TRL,列數,總額
    --total-col  用嚟核對控制總額嘅欄名
    --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
Output:
    CSV_Interface_Check.xlsx，工作表：Errors、Summary
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python iface_csv_check.py --file file.xlsx --spec spec.xlsx

Dependencies: pandas, openpyxl
"""
import argparse
import csv
import datetime as dt
import io
import os
import re
import sys
from decimal import ROUND_HALF_EVEN, ROUND_HALF_UP, Decimal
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
    if not Path(a.file).is_file():
        fail(f"搵唔到檔案：{a.file}")
    raw, rows, yes = Path(a.file).read_bytes(), [], ("y", "yes", "1", "true", "是", "必填")
    def add(i, f, v, m):
        rows.append({"列號": i, "欄位": f, "內容": str(v)[:200], "錯誤": m})
    bom = raw.startswith(b"\xef\xbb\xbf")
    try:
        text = raw.decode("utf-8-sig" if bom else a.encoding)
    except LookupError:
        fail(f"唔認識編碼：{a.encoding}")
    except UnicodeDecodeError as e:
        add(raw[:e.start].count(b"\n") + 1, "檔案", "", f"❌ 唔係 {a.encoding} 編碼")
        text = raw.decode(a.encoding, "replace")
    sep = "\t" if a.delimiter.lower() in ("tab", "\\t") else a.delimiter
    R = csv.reader(io.StringIO(text, newline=""), delimiter=sep)
    L = [(R.line_num, r) for r in R if any(c.strip() for c in r)]
    if not L:
        fail("檔案冇內容")
    s = read(a.spec, "Field,Type,Required?,MaxLen?,Values?,Format?,Unique?").to_dict("records")
    want, head = [txt(r["Field"]) for r in s], [c.strip() for c in L[0][1]]
    if head != want:
        miss, more = [c for c in want if c not in head], [c for c in head if c not in want]
        add(1, "標題", sep.join(head), "❌ 標題同規格唔同" + (f"；少咗 {'、'.join(miss)}" if miss else "") + (f"；多咗 {'、'.join(more)}" if more else "") + ("；次序唔同" if not miss and not more else ""))
    body, trl = L[1:], None
    if a.trailer:
        if body and body[-1][1][0].startswith(a.trailer):
            trl, body = body[-1], body[:-1]
        else:
            add(L[-1][0], "控制列", "", f"❌ 最後一列唔係以 {a.trailer} 開頭")
    total, seen, cols = Decimal(0), {}, {c: i for i, c in enumerate(head)}
    if a.total_col and a.total_col not in cols:
        fail(f"檔案冇「{a.total_col}」欄")
    for i, r in body:
        if len(r) != len(head):
            add(i, "整列", sep.join(r), f"❌ 有 {len(r)} 欄，應該係 {len(head)} 欄")
            continue
        if a.total_col and re.fullmatch(r"-?\d+(\.\d+)?", r[cols[a.total_col]].strip()):
            total += Decimal(r[cols[a.total_col]].strip())
        for q in s:
            f = txt(q["Field"])
            if f not in cols:
                continue
            v, t = r[cols[f]].strip(), txt(q["Type"]).lower()
            if not v:
                if txt(q["Required"]).lower() in yes:
                    add(i, f, v, "❌ 必填但空白")
                continue
            if t.startswith("num") and not re.fullmatch(r"-?\d+(\.\d+)?", v):
                add(i, f, v, "❌ 唔係純數字")
            if t.startswith("date"):
                fmt = txt(q["Format"]).lower() or "yyyy-mm-dd"
                try:
                    dt.datetime.strptime(v, fmt.replace("yyyy", "%Y").replace("mm", "%m").replace("dd", "%d"))
                except ValueError:
                    add(i, f, v, f"❌ 日期無效或唔係 {fmt}")
            if (ml := to_num(q["MaxLen"])) and len(v) > ml:
                add(i, f, v, f"❌ 超過 {ml:g} 字")
            if many(q["Values"]) and v not in many(q["Values"]):
                add(i, f, v, "❌ 唔喺可選值入面")
            if txt(q["Unique"]).lower() in yes:
                if (f, v) in seen:
                    add(i, f, v, f"❌ 同第 {seen[f, v]} 列重複")
                seen.setdefault((f, v), i)
    if trl:
        i, r = trl
        if len(r) < 2 or to_num(r[1]) != len(body):
            add(i, "控制列", sep.join(r), f"❌ 控制列數唔啱，實際 {len(body)} 列")
        if a.total_col and (len(r) < 3 or to_num(r[2]) is None or abs(Decimal(str(to_num(r[2]))) - total) > Decimal("0.005")):
            add(i, "控制列", sep.join(r), f"❌ 控制總額唔啱，實際 {total}")
    S = [{"項目": "資料列數", "值": len(body)}, {"項目": "總額", "值": str(total) if a.total_col else "冇指定"}, {"項目": "BOM", "值": "有" if bom else "冇"}, {"項目": "換行", "值": "CRLF" if b"\r\n" in raw else "LF"}, {"項目": "錯誤數", "值": len(rows)}]
    p = save({"Errors": rows or [{"結果": "全部符合規格"}], "Summary": S}, a.out, a.file, "CSV_Interface_Check.xlsx")
    print(f"✅ 檢查 {len(body)} 列，錯誤 {len(rows)} 個 -> {p}")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='CSV 介面檔規格驗證器')
    ap.add_argument("--file", help='CSV 介面檔（必填）')
    ap.add_argument("--spec", help='規格表，欄位：Field、Type（text / number / date），可加 Required、MaxLen、Values、Format、Unique（必填）')
    ap.add_argument("--delimiter", default=',', help='分隔符（Tab 請填 tab）')
    ap.add_argument("--encoding", default='utf-8', help='預期編碼')
    ap.add_argument("--trailer", help='結尾控制列開頭文字，例如 TRL；格式：TRL,列數,總額')
    ap.add_argument("--total-col", help='用嚟核對控制總額嘅欄名')
    ap.add_argument("--map", default="", help="欄名對照，例如 Case ID=個案號碼;Status=結果")
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--file', a.file), ('--spec', a.spec),):
        if not value:
            fail(f"請填寫 {flag}")
    MAP.update(x.split("=", 1) for x in a.map.split(";") if "=" in x)
    run(a)


if __name__ == "__main__":
    main()
