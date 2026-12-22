#!/usr/bin/env python3
"""合約到期與續約通知日曆檔 (covers n300_py_137)

由合約表計算通知期限，產生 ICS 日曆檔同九十、六十、三十日跟進清單。

Input :
    --contracts  合約表，欄位：Contract、End Date，可加 Notice Days（通知期日數）、Party、Owner、Auto Renew（必填）
    --remind     通知期限之前幾多日提醒，用 ; 分隔（預設 90;60;30）
    --asof       計至邊日（留空就係今日）
    --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
Output:
    Contracts.ics（可匯入 Outlook / Google 日曆）同 Contracts_Followup.xlsx
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python contract_calendar.py --contracts contracts.xlsx

Dependencies: pandas, openpyxl
"""
import argparse
import datetime as dt
import hashlib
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
    d, now = read(a.contracts, "Contract,End Date,Notice Days?,Party?,Owner?,Auto Renew?"), pd.Timestamp(a.asof) if a.asof else pd.Timestamp.today().normalize()
    end, nd, R = day(d["End Date"]).dt.normalize(), num(d["Notice Days"]).fillna(0), sorted((int(x) for x in many(a.remind)), reverse=True)
    rows, E = [], []
    def esc(s):
        return s.replace("\\", "\\\\").replace(";", "\\;").replace(",", "\\,").replace("\n", "\\n")
    def fold(s):
        out, cur = [], b""
        for ch in s:
            b = ch.encode()
            if len(cur) + len(b) > 73:
                out.append(cur)
                cur = b" "
            cur += b
        return b"\r\n".join([*out, cur])
    def event(k, date, title, text):
        uid = hashlib.sha256(f"{k}|{title}".encode()).hexdigest()[:24]
        E.extend(["BEGIN:VEVENT", f"UID:{uid}@office-toolbox", f"DTSTAMP:{dt.datetime.now(dt.timezone.utc):%Y%m%dT%H%M%SZ}", f"DTSTART;VALUE=DATE:{date:%Y%m%d}", f"DTEND;VALUE=DATE:{date + pd.Timedelta(days=1):%Y%m%d}", f"SUMMARY:{esc(title)}", f"DESCRIPTION:{esc(text)}", "TRANSP:TRANSPARENT", "BEGIN:VALARM", "ACTION:DISPLAY", "DESCRIPTION:Reminder", "TRIGGER:PT9H", "END:VALARM", "END:VEVENT"])
    for i, r in enumerate(d.to_dict("records")):
        c, base = txt(r["Contract"]), {"Contract": txt(r["Contract"]), "Party": txt(r["Party"]), "Owner": txt(r["Owner"]), "End Date": end[i]}
        if pd.isna(end[i]):
            rows.append({**base, "通知期限": None, "剩餘日數": None, "狀態": "❌ 到期日認唔到", "下次提醒": None})
            continue
        last = end[i] - pd.Timedelta(days=int(nd[i]))
        left, auto = (last - now).days, txt(r["Auto Renew"]).casefold() in ("y", "yes", "1", "是", "自動")
        st = "已到期" if end[i] < now else "❌ 已過通知期限" + ("，會自動續約" if auto else "") if left < 0 else f"❌ {R[-1]} 日內要決定" if left <= R[-1] else "⚠ 就到期限" if left <= R[0] else "正常"
        D = [last - pd.Timedelta(days=x) for x in R]
        rows.append({**base, "通知期限": last, "剩餘日數": left, "狀態": st, "下次提醒": next((x for x in D if x >= now), None)})
        text = f"合約：{c}\n對方：{base['Party']}\n負責人：{base['Owner']}\n到期日：{end[i]:%Y-%m-%d}\n最遲通知日：{last:%Y-%m-%d}" + ("\n自動續約" if auto else "")
        for x, q in zip(R, D):
            if q >= now:
                event(f"{c}{end[i]}", q, f"{c}：{x} 日後係通知期限", text)
        if last >= now:
            event(f"{c}{end[i]}", last, f"{c}：最遲通知日", text)
        if end[i] >= now and end[i] != last:
            event(f"{c}{end[i]}", end[i], f"{c}：合約到期", text)
    f = pd.DataFrame(rows).sort_values("剩餘日數", na_position="first")
    p = save({"Follow-up": f}, a.out, a.contracts, "Contracts_Followup.xlsx")
    q = out_path(p.with_suffix(".ics") if a.out else None, a.contracts, "Contracts.ics")
    q.write_bytes(b"\r\n".join(fold(x) for x in ["BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//Office Toolbox//Contracts//ZH", "CALSCALE:GREGORIAN", *E, "END:VCALENDAR"]) + b"\r\n")
    print(f"✅ {len(d)} 份合約，要即刻處理 {f['狀態'].str.startswith('❌').sum()} 份，日曆 {E.count('BEGIN:VEVENT')} 個事項\n-> {p}\n-> {q}")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='合約到期與續約通知日曆檔')
    ap.add_argument("--contracts", help='合約表，欄位：Contract、End Date，可加 Notice Days（通知期日數）、Party、Owner、Auto Renew（必填）')
    ap.add_argument("--remind", default='90;60;30', help='通知期限之前幾多日提醒，用 ; 分隔')
    ap.add_argument("--asof", help='計至邊日（留空就係今日）')
    ap.add_argument("--map", default="", help="欄名對照，例如 Case ID=個案號碼;Status=結果")
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--contracts', a.contracts),):
        if not value:
            fail(f"請填寫 {flag}")
    MAP.update(x.split("=", 1) for x in a.map.split(";") if "=" in x)
    run(a)


if __name__ == "__main__":
    main()
