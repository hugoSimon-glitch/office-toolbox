#!/usr/bin/env python3
"""Excel 跨工作表公式依賴關係清單 (covers py2_xl_02)

Input : --file workbook.xlsx (or .xlsm; macros are not run or changed).
Output: Excel (--out, default "<name>_dependencies.xlsx") with
          "Formulas"  every formula that points outside its own sheet: sheet,
                      cell, formula, sheets it reads, external file it reads
          "Sheet map" from-sheet x to-sheet: number of formulas linking them
          "External"  external workbooks referenced ([1], [2] ... resolved to
                      file names) and how many formulas use each
          "Names"     defined names and what they point to
          "Summary"   formula count per sheet, cross-sheet and external counts,
                      #REF! formulas
        Read-only: the workbook is not changed.

Example
    python formula_dependency_map.py --file group_consol.xlsx
    python formula_dependency_map.py --file budget.xlsm --out budget_links.xlsx

Dependencies: openpyxl, re (pandas to write Excel)
"""
import argparse
import os
import re
import zipfile
from pathlib import Path

import pandas as pd
from lxml import etree
from openpyxl import load_workbook

def default_out(src, name):
    """Default output: PYSTORE_DATA_OUT when run from the toolbox, else next to the input."""
    return Path(os.environ.get("PYSTORE_DATA_OUT") or Path(src).parent) / name


def save_excel(sheets, out, money_cols=(), pct_cols=()):
    """Write {sheet name: DataFrame} to a formatted .xlsx (bold header, frozen row 1,
    auto column width, #,##0.00 on money columns, 0.0% on percent columns)."""
    from openpyxl.styles import Font
    from openpyxl.utils import get_column_letter
    with pd.ExcelWriter(out, engine="openpyxl") as xw:
        for name, df in sheets.items():
            df.to_excel(xw, sheet_name=name[:31], index=False)
            ws = xw.sheets[name[:31]]
            for i, col in enumerate(df.columns, 1):  # text starting with "=" stays text, never a formula
                if not pd.api.types.is_numeric_dtype(df[col]) and df[col].astype(str).str.startswith("=").any():
                    for cell in ws[get_column_letter(i)][1:]:
                        if isinstance(cell.value, str) and cell.value.startswith("="):
                            cell.data_type = "s"
            for c in ws[1]:
                c.font = Font(bold=True)
            ws.freeze_panes = "A2"
            for i, col in enumerate(df.columns, 1):
                letter = get_column_letter(i)
                width = max([len(str(col))] + [len(str(v)) for v in df[col].head(500)]) + 2
                ws.column_dimensions[letter].width = min(max(width, 8), 60)
                fmt = "#,##0.00" if col in money_cols else ("0.0%" if col in pct_cols else None)
                if fmt:
                    for cell in ws[letter][1:]:
                        cell.number_format = fmt
    return out


def read_table(path, sheet=None):
    """Read .xlsx/.xls/.csv into a DataFrame with stripped column names."""
    p = Path(path)
    if p.suffix.lower() in (".csv", ".txt"):
        df = pd.read_csv(p, encoding="utf-8-sig")
    else:
        df = pd.read_excel(p, sheet_name=sheet or 0)
    df.columns = [str(c).strip() for c in df.columns]
    return df


def to_date(series):
    """Parse dates: ISO (2026-12-31) first, then day-first (31/12/2026)."""
    s = series.astype(str).str.strip()
    iso = pd.to_datetime(s.where(s.str.match(r"^\d{4}-\d{1,2}-\d{1,2}")), errors="coerce", format="%Y-%m-%d")
    iso = iso.fillna(pd.to_datetime(s.where(s.str.match(r"^\d{4}-\d{1,2}-\d{1,2}")).str[:10], errors="coerce", format="%Y-%m-%d"))
    rest = pd.to_datetime(s.where(iso.isna()), errors="coerce", dayfirst=True, format="mixed")
    return iso.fillna(rest)

# 'Sheet name'!A1, Sheet1!A1:B9, [1]Sheet1!A1, '[1]Sheet 1'!A1, 'C:\path\[Book.xlsx]Sheet'!A1
REF = re.compile(r"(?:'((?:[^']|'')+)'|([A-Za-z0-9_.\[\]\u3400-\u9fff]+))!\$?[A-Z]{1,3}\$?\d*")


def external_files(path):
    out = {}
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
        wb_rels = etree.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        wb = etree.fromstring(z.read("xl/workbook.xml"))
        ns = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
              "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"}
        rid_to_target = {r.get("Id"): r.get("Target") for r in wb_rels}
        for i, er in enumerate(wb.findall("m:externalReferences/m:externalReference", ns), 1):
            target = rid_to_target.get(er.get("{%s}id" % ns["r"]), "")
            rel = "xl/" + target.replace("externalLinks/", "externalLinks/_rels/") + ".rels"
            if rel in names:
                for r in etree.fromstring(z.read(rel)):
                    out[str(i)] = r.get("Target")
    return out


def main():
    ap = argparse.ArgumentParser(description="Map formulas that point to other sheets or files")
    ap.add_argument("--file", required=True)
    ap.add_argument("--out")
    a = ap.parse_args()
    wb = load_workbook(a.file, keep_vba=False)
    ext = external_files(a.file)
    rows, summ, sheet_map = [], [], {}
    for ws in wb.worksheets:
        n_f = n_x = n_e = n_ref = 0
        for row in ws.iter_rows():
            for c in row:
                f = c.value
                if not (isinstance(f, str) and f.startswith("=")):
                    continue
                n_f += 1
                if "#REF!" in f:
                    n_ref += 1
                targets, files = set(), set()
                for q, plain in REF.findall(f):
                    name = (q or plain).replace("''", "'")
                    m = re.match(r"(?:.*\\)?\[([^\]]+)\](.*)", name)
                    if m:
                        files.add(ext.get(m.group(1), m.group(1)))
                        targets.add(f"[{ext.get(m.group(1), m.group(1))}]{m.group(2)}")
                    elif name != ws.title:
                        targets.add(name)
                if targets or files or "#REF!" in f:
                    n_x += bool(targets - {f"[{x}]" for x in files})
                    n_e += bool(files)
                    rows.append({"Sheet": ws.title, "Cell": c.coordinate, "Formula": f,
                                 "Reads Sheets": ", ".join(sorted(t for t in targets if not t.startswith("["))),
                                 "External File": ", ".join(sorted(files)), "Has #REF!": "#REF!" in f})
                    for t in targets:
                        sheet_map[(ws.title, t)] = sheet_map.get((ws.title, t), 0) + 1
        summ.append({"Sheet": ws.title, "Formulas": n_f, "Cross-sheet": n_x, "External": n_e, "#REF!": n_ref})
    fdf = pd.DataFrame(rows)
    smap = pd.DataFrame([{"From": k[0], "To": k[1], "Formulas": v} for k, v in sheet_map.items()])
    matrix = smap.pivot_table(index="From", columns="To", values="Formulas", aggfunc="sum", fill_value=0).reset_index() if len(smap) else pd.DataFrame([{"From": "no cross-sheet formulas"}])
    exts = []
    for k, v in ext.items():
        cnt = int(fdf["External File"].str.contains(re.escape(v), regex=True).sum()) if len(fdf) else 0
        exts.append({"Index": f"[{k}]", "File": v, "Formulas": cnt})
    names = []
    try:
        for n, dn in wb.defined_names.items():
            names.append({"Name": n, "Refers To": dn.attr_text})
    except AttributeError:
        for dn in wb.defined_names.definedName:
            names.append({"Name": dn.name, "Refers To": dn.attr_text})
    for ws in wb.worksheets:
        for n, dn in getattr(ws, "defined_names", {}).items():
            names.append({"Name": f"{ws.title}!{n}", "Refers To": dn.attr_text})
    out = a.out or str(default_out(Path(a.file), Path(a.file).stem + "_dependencies.xlsx"))
    save_excel({"Formulas": fdf if len(fdf) else pd.DataFrame([{"Sheet": "no cross-sheet formulas"}]),
                "Sheet map": matrix, "External": pd.DataFrame(exts) if exts else pd.DataFrame([{"File": "none"}]),
                "Names": pd.DataFrame(names) if names else pd.DataFrame([{"Name": "none"}]),
                "Summary": pd.DataFrame(summ)}, out)
    print(f"{sum(s['Formulas'] for s in summ)} formulas, {len(fdf)} cross-sheet / external, {len(ext)} external file(s) -> {out}")


if __name__ == "__main__":
    main()
