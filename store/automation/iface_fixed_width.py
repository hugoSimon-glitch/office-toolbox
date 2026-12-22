#!/usr/bin/env python3
"""介面檔固定長度格式驗證器 (covers n300_py_079)

按欄位起點、長度同類型規格檢查固定長度文字檔，列出列號、欄位同錯誤原因。

Input :
    --file       固定長度文字檔（必填）
    --spec       規格表，欄位：Field、Start、Length、Type（text / number / date），可加 Required、Format（例如 yyyymmdd）、Values（必填）
    --length     每列總長度（留空就用規格最尾位置）
    --prefix     只檢查以呢啲字開頭嘅列，例如 D
    --encoding   檔案編碼，例如 utf-8、big5、cp950（預設 utf-8）
    --bytes      按 byte 計位置（主機或銀行檔常用）
    --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
Output:
    Fixed_Width_Check.xlsx，工作表：Errors、Summary
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python iface_fixed_width.py --file file.xlsx --spec spec.xlsx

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
    s, yes = read(a.spec, "Field,Start,Length,Type,Required?,Format?,Values?"), ("y", "yes", "1", "true", "是", "必填")
    S = []
    for r in s.to_dict("records"):
        b, n = to_num(r["Start"]), to_num(r["Length"])
        if not b or not n or b < 1 or n < 1:
            fail(f"{txt(r['Field'])} 嘅 Start / Length 要係大過 0 嘅數字")
        S.append((txt(r["Field"]), int(b) - 1, int(n), txt(r["Type"]).lower(), txt(r["Required"]).lower() in yes, txt(r["Format"]).lower() or "yyyymmdd", many(r["Values"])))
    S.sort(key=lambda x: x[1])
    for x, y in zip(S, S[1:]):
        if x[1] + x[2] > y[1]:
            fail(f"規格有重疊：{x[0]} 同 {y[0]}")
    size, enc = int(a.length or S[-1][1] + S[-1][2]), a.encoding
    try:
        "".encode(enc)
    except LookupError:
        fail(f"唔認識編碼：{enc}")
    raw = Path(a.file).read_bytes()
    raw = raw[3:] if raw.startswith(b"\xef\xbb\xbf") else raw
    rows, cnt, total = [], collections.Counter(), 0
    def add(i, f, v, m):
        cnt[f, m] += 1
        if len(rows) < 20000:
            rows.append({"列號": i, "欄位": f, "開始位置": pos, "內容": v, "錯誤": m})
    for i, b in enumerate(raw.split(b"\n"), 1):
        b, pos = b.rstrip(b"\r"), 1
        if not b:
            continue
        try:
            line = b.decode(enc)
        except UnicodeDecodeError as e:
            total += 1
            pos = e.start + 1
            add(i, "整列", "", f"❌ 唔係 {enc} 編碼")
            continue
        if a.prefix and not line.startswith(a.prefix):
            continue
        total += 1
        src = b if a.bytes else line
        if len(src) != size:
            add(i, "整列", "", f"❌ 長度唔係 {size}（實際 {len(src)}）")
        for f, st, n, t, need, fmt, vals in S:
            part = src[st:st + n]
            v, pos = part.decode(enc, "replace") if a.bytes else part, st + 1
            z = v.strip()
            if not z:
                if need:
                    add(i, f, v, "❌ 必填但空白")
                continue
            if t.startswith("num") and not re.fullmatch(r"[+-]?\d+(\.\d+)?", z):
                add(i, f, v, "❌ 唔係數字")
            elif t.startswith("date"):
                py = fmt.replace("yyyy", "%Y").replace("yy", "%y").replace("mm", "%m").replace("dd", "%d")
                try:
                    dt.datetime.strptime(z, py)
                except ValueError:
                    add(i, f, v, f"❌ 日期無效或唔係 {fmt}")
            if vals and z not in vals:
                add(i, f, v, "❌ 唔喺可選值入面")
    if not total:
        fail("冇任何列可以檢查，請檢查 --prefix")
    p = save({"Errors": rows or [{"結果": "全部符合規格"}], "Summary": [{"欄位": f, "錯誤": m, "列數": n} for (f, m), n in cnt.most_common()] or [{"結果": "冇錯誤"}]}, a.out, a.file, "Fixed_Width_Check.xlsx")
    print(f"✅ 檢查 {total} 列，錯誤 {sum(cnt.values())} 個 -> {p}")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='介面檔固定長度格式驗證器')
    ap.add_argument("--file", help='固定長度文字檔（必填）')
    ap.add_argument("--spec", help='規格表，欄位：Field、Start、Length、Type（text / number / date），可加 Required、Format（例如 yyyymmdd）、Values（必填）')
    ap.add_argument("--length", help='每列總長度（留空就用規格最尾位置）')
    ap.add_argument("--prefix", help='只檢查以呢啲字開頭嘅列，例如 D')
    ap.add_argument("--encoding", default='utf-8', help='檔案編碼，例如 utf-8、big5、cp950')
    ap.add_argument("--bytes", action="store_true", help='按 byte 計位置（主機或銀行檔常用）')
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
