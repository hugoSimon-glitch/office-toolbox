#!/usr/bin/env python3
"""動態下拉選單 Data Validation 批量加入 (covers py2_xl_05)

Input : --file input template (.xlsx), and the lists, either
          a sheet in the same file (default "Lists"): each column is one list,
          row 1 = list name, e.g. "Accounts", "Departments", "Tax Codes"
          or --lists-file another Excel file laid out the same way (the lists are
          copied into a hidden "Lists" sheet in the output)
        and one --rule per range:  "Sheet!C2:C500=Accounts"
        (whole column without a sheet name: "C2:C500=Accounts" uses the first sheet)
        --strict blocks typing anything not in the list (default: warning only).
Output: copy of the template (--out, default "<name>_dropdowns.xlsx") with
        a named range for each list (e.g. LIST_Accounts) sized to the list, so
        you can add items by extending the Lists column and the named range,
        and the drop-down on each rule's range with an input hint and error alert.

Example
    python add_dropdowns.py --file je_template.xlsx --rule "JE!C2:C1000=Accounts" --rule "JE!D2:D1000=Departments"
    python add_dropdowns.py --file claim_form.xlsx --lists-file master_lists.xlsx --rule "B5:B50=Expense Types" --strict

Dependencies: openpyxl
"""
import argparse
import os
import re
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter, quote_sheetname
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation


def default_out(src, name):
    """Default output: PYSTORE_DATA_OUT when run from the toolbox, else next to the input."""
    return Path(os.environ.get("PYSTORE_DATA_OUT") or Path(src).parent) / name


def read_lists(ws):
    lists = {}
    for c in range(1, ws.max_column + 1):
        name = ws.cell(1, c).value
        if not name:
            continue
        last = 1
        for r in range(2, ws.max_row + 1):
            if ws.cell(r, c).value not in (None, ""):
                last = r
        if last > 1:
            lists[str(name).strip()] = (c, last)
    return lists


def add_name(wb, name, ref):
    try:
        wb.defined_names[name] = DefinedName(name, attr_text=ref)
    except TypeError:
        wb.defined_names.append(DefinedName(name, attr_text=ref))


def main():
    ap = argparse.ArgumentParser(description="Add drop-down lists (data validation) to a template")
    ap.add_argument("--file", required=True)
    ap.add_argument("--lists-sheet", default="Lists")
    ap.add_argument("--lists-file")
    ap.add_argument("--rule", action="append", required=True, help='"Sheet!C2:C500=ListName"')
    ap.add_argument("--strict", action="store_true")
    ap.add_argument("--out")
    a = ap.parse_args()
    wb = load_workbook(a.file)
    if a.lists_file:
        src = load_workbook(a.lists_file, data_only=True)
        sws = src[a.lists_sheet] if a.lists_sheet in src.sheetnames else src.worksheets[0]
        if a.lists_sheet in wb.sheetnames:
            del wb[a.lists_sheet]
        ls = wb.create_sheet(a.lists_sheet)
        for row in sws.iter_rows(values_only=True):
            ls.append(list(row))
        ls.sheet_state = "hidden"
    if a.lists_sheet not in wb.sheetnames:
        raise SystemExit(f"no '{a.lists_sheet}' sheet: add one, or give --lists-file")
    ls = wb[a.lists_sheet]
    lists = read_lists(ls)
    done = 0
    for rule in a.rule:
        target, lname = rule.rsplit("=", 1)
        lname = lname.strip()
        if lname not in lists:
            raise SystemExit(f"list '{lname}' not found in {a.lists_sheet} (have: {', '.join(lists)})")
        sheet, rng = target.split("!", 1) if "!" in target else (wb.worksheets[0].title, target)
        ws = wb[sheet.strip("'")]
        col, last = lists[lname]
        L = get_column_letter(col)
        nm = "LIST_" + re.sub(r"\W+", "_", lname).strip("_")
        add_name(wb, nm, f"{quote_sheetname(ls.title)}!${L}$2:${L}${last}")
        dv = DataValidation(type="list", formula1=f"={nm}", allow_blank=True, showDropDown=False)
        dv.promptTitle, dv.prompt = lname[:32], f"Pick from the {lname} list"[:255]
        dv.showInputMessage = True
        dv.errorTitle, dv.error = "Not in list", f"Choose a value from {lname}."
        dv.showErrorMessage = True
        dv.errorStyle = "stop" if a.strict else "warning"
        ws.add_data_validation(dv)
        dv.add(rng)
        done += 1
        print(f"{sheet}!{rng}: drop-down from {lname} ({last - 1} items)")
    out = a.out or str(default_out(Path(a.file), Path(a.file).stem + "_dropdowns.xlsx"))
    wb.save(out)
    print(f"{done} rule(s) -> {out}")


if __name__ == "__main__":
    main()
