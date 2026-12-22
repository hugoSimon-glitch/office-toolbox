#!/usr/bin/env python3
"""Add native Excel line / column charts of monthly trends (covers py_xl_10).

The charts are real Excel charts (not pictures), so they update if you
change the numbers later.

Input : a workbook with a table: first column = month / label, other
        columns = series (e.g. Revenue, Cost, Profit), header in row 1.
        Or --from-transactions: a transaction list (Date, Amount[, Category])
        is first summed by month into a new sheet "Monthly".
Output: same workbook saved as <name>_charts.xlsx with
          - a line chart of all series
          - a clustered column chart of all series
        placed to the right of the table (or on sheet --chart-sheet).

Example
    python monthly_trend_chart.py --input kpi.xlsx --sheet KPI
    python monthly_trend_chart.py --input gl.xlsx --from-transactions --date-col Date --value-col Amount --cat-col Type

Dependencies: openpyxl (pandas only for --from-transactions)
"""
import argparse
import os
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.utils import get_column_letter


def default_out(src, name):
    """Default output: PYSTORE_DATA_OUT when run from the toolbox, else next to the input."""
    return Path(os.environ.get("PYSTORE_DATA_OUT") or Path(src).parent) / name


def build_monthly(path, sheet, date_col, value_col, cat_col):
    import pandas as pd
    df = pd.read_excel(path, sheet_name=sheet or 0)
    df["_m"] = pd.to_datetime(df[date_col], errors="coerce").dt.to_period("M").astype(str)
    df["_v"] = pd.to_numeric(df[value_col], errors="coerce")
    df = df[df["_m"] != "NaT"]
    if cat_col:
        t = df.pivot_table(index="_m", columns=cat_col, values="_v", aggfunc="sum", fill_value=0)
    else:
        t = df.groupby("_m")[["_v"]].sum().rename(columns={"_v": value_col})
    t = t.round(2).reset_index().rename(columns={"_m": "Month"})
    wb = load_workbook(path)
    if "Monthly" in wb.sheetnames:
        del wb["Monthly"]
    ws = wb.create_sheet("Monthly")
    ws.append([str(c) for c in t.columns])
    for row in t.itertuples(index=False):
        ws.append(list(row))
    return wb, "Monthly"


def main():
    ap = argparse.ArgumentParser(description="Insert monthly trend charts")
    ap.add_argument("--input", required=True)
    ap.add_argument("--sheet")
    ap.add_argument("--from-transactions", action="store_true")
    ap.add_argument("--date-col", default="Date")
    ap.add_argument("--value-col", default="Amount")
    ap.add_argument("--cat-col")
    ap.add_argument("--title", default="Monthly trend")
    ap.add_argument("--chart-sheet", help="put charts on this (new) sheet")
    ap.add_argument("--out")
    a = ap.parse_args()

    if a.from_transactions:
        wb, sheet = build_monthly(a.input, a.sheet, a.date_col, a.value_col, a.cat_col)
    else:
        wb = load_workbook(a.input)
        sheet = a.sheet or wb.sheetnames[0]
    ws = wb[sheet]
    max_row = ws.max_row
    max_col = ws.max_column
    while max_row > 1 and ws.cell(max_row, 1).value in (None, ""):
        max_row -= 1
    if max_row < 2 or max_col < 2:
        raise SystemExit("Need a header row and at least one data row / series column.")

    data = Reference(ws, min_col=2, max_col=max_col, min_row=1, max_row=max_row)
    cats = Reference(ws, min_col=1, min_row=2, max_row=max_row)
    target = wb[a.chart_sheet] if a.chart_sheet and a.chart_sheet in wb.sheetnames else (
        wb.create_sheet(a.chart_sheet) if a.chart_sheet else ws)
    anchor_col = get_column_letter(max_col + 2) if target is ws else "A"

    line = LineChart()
    line.title = a.title
    line.y_axis.title = "Amount"
    line.y_axis.number_format = "#,##0"
    line.height, line.width = 8, 18
    line.add_data(data, titles_from_data=True)
    line.set_categories(cats)
    target.add_chart(line, f"{anchor_col}2")

    bar = BarChart()
    bar.type = "col"
    bar.grouping = "clustered"
    bar.title = a.title + " (columns)"
    bar.y_axis.number_format = "#,##0"
    bar.height, bar.width = 8, 18
    bar.add_data(data, titles_from_data=True)
    bar.set_categories(cats)
    target.add_chart(bar, f"{anchor_col}20")

    out = a.out or str(default_out(Path(a.input), Path(a.input).stem + "_charts.xlsx"))
    wb.save(out)
    print(f"2 charts added for {max_col - 1} series x {max_row - 1} periods on sheet '{target.title}' -> {out}")


if __name__ == "__main__":
    main()
