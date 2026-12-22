#!/usr/bin/env python3
"""XML 介面檔 XSD 驗證與摘要 (covers n300_py_081)

用 XSD 規格批量驗證 XML 檔，列出錯誤行號同重要交易欄位摘要。

Input :
    --folder     XML 檔案資料夾（必填）
    --xsd        XSD 規格檔（必填）
    --fields     要抽取嘅欄位名稱，用 ; 分隔，例如 InvoiceNo;Amount
Output:
    XML_Check.xlsx，工作表：Files、Errors、Fields
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python iface_xml_xsd.py --folder folder --xsd xsd.xlsx

Dependencies: pandas, openpyxl, lxml
"""
import argparse
import os
import re
import sys
from pathlib import Path

import pandas as pd
from lxml import etree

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


def many(v):
    """將 A;B,C 或者換行分隔文字拆成清單。"""
    return [x.strip() for x in re.split(r"[;,、，；\n]+", txt(v)) if x.strip()]


def files(folder, *exts, deep=True):
    d = Path(folder or ".")
    if not d.is_dir():
        fail(f"搵唔到資料夾：{folder}")
    hits = sorted(p for p in (d.rglob("*") if deep else d.glob("*")) if p.is_file() and not p.name.startswith("~$")
                  and (not exts or p.suffix.lower() in exts))
    if not hits:
        fail(f"{d} 入面冇{'、'.join(exts)}檔案" if exts else f"{d} 入面冇檔案")
    return hits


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
    def parser():
        return etree.XMLParser(resolve_entities=False, no_network=True, load_dtd=False)
    if not Path(a.xsd).is_file():
        fail(f"搵唔到 XSD：{a.xsd}")
    try:
        X = etree.XMLSchema(etree.parse(str(Path(a.xsd)), parser()))
    except (etree.XMLSchemaParseError, etree.XMLSyntaxError) as e:
        fail(f"XSD 有問題：{e}")
    F, E, V, want = [], [], [], many(a.fields)
    for f in files(a.folder, ".xml"):
        try:
            t = etree.parse(str(f), parser())
        except etree.XMLSyntaxError as e:
            E.append({"檔案": f.name, "行": e.lineno, "錯誤": f"❌ XML 格式錯誤：{e.msg}"})
            F.append({"檔案": f.name, "根元素": "", "錯誤": 1, "結果": "❌ 讀唔到"})
            continue
        ok = X.validate(t)
        es = [] if ok else list(X.error_log)
        E += [{"檔案": f.name, "行": e.line, "錯誤": "❌ " + re.sub(r"\{[^}]*\}", "", e.message)} for e in es]
        F.append({"檔案": f.name, "根元素": etree.QName(t.getroot()).localname, "錯誤": len(es), "結果": "通過" if ok else "❌ 唔符合"})
        if want:
            got = {w: [] for w in want}
            for el in t.iter():
                if isinstance(el.tag, str) and etree.QName(el).localname in got:
                    got[etree.QName(el).localname].append((el.text or "").strip())
            V += [{"檔案": f.name, "第幾個": i + 1, **{w: v[i] if i < len(v) else "" for w, v in got.items()}} for i in range(max(map(len, got.values())))]
    S = {"Files": F, "Errors": E or [{"結果": "全部通過"}]}
    if want:
        S["Fields"] = V or [{"結果": "搵唔到指定欄位"}]
    p = save(S, a.out, a.folder, "XML_Check.xlsx", widths=100)
    print(f"✅ {len(F)} 個 XML，{sum(x['結果'] != '通過' for x in F)} 個唔合格，錯誤 {len(E)} 個 -> {p}")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='XML 介面檔 XSD 驗證與摘要')
    ap.add_argument("--folder", help='XML 檔案資料夾（必填）')
    ap.add_argument("--xsd", help='XSD 規格檔（必填）')
    ap.add_argument("--fields", help='要抽取嘅欄位名稱，用 ; 分隔，例如 InvoiceNo;Amount')
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--folder', a.folder), ('--xsd', a.xsd),):
        if not value:
            fail(f"請填寫 {flag}")
    run(a)


if __name__ == "__main__":
    main()
