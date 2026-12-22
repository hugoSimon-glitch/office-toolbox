#!/usr/bin/env python3
"""Excel 日期時間序列補齊 填補缺失月份 (covers py2_xl_09)

Input : --input Excel/CSV in long format, e.g. Account, Month, Amount.
        --date-col the date or month column (2026-03, 2026-03-31, Mar-2026 ...)
        --group-cols columns that identify each series (e.g. "Account,Branch");
                     leave out for one series
        --value-cols columns to fill with 0 in the added rows (default: all
                     numeric columns)
        --freq M (month, default), Q (quarter), D (day), W (week)
        --start / --end the range to cover (default: earliest to latest date in
                     the whole file, so every series covers the same months)
Output: <name>_filled.xlsx: every series has every period, added rows have the
        values 0 and "Filled = Yes"; sheet "Wide" has periods as columns (ready
        for a trend chart); sheet "Added" lists only the rows that were added.
        Rows with the same group and period are summed first.

Example
    python fill_missing_months.py --input expense_by_month.xlsx --date-col Month --group-cols Account
    python fill_missing_months.py --input sales.csv --date-col Date --group-cols "Shop" --value-cols Sales --start 2026-01 --end 2026-12

Dependencies: pandas, openpyxl
"""
import argparse
import os
from pathlib import Path

import pandas as pd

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


def main():
    ap = argparse.ArgumentParser(description="Fill missing months (or days) with zero")
    ap.add_argument("--input", required=True)
    ap.add_argument("--date-col", required=True)
    ap.add_argument("--group-cols", default="")
    ap.add_argument("--value-cols", default="")
    ap.add_argument("--freq", choices=["M", "Q", "W", "D"], default="M")
    ap.add_argument("--start")
    ap.add_argument("--end")
    ap.add_argument("--out")
    a = ap.parse_args()
    df = read_table(a.input)
    groups = [c.strip() for c in a.group_cols.split(",") if c.strip()]
    d = to_date(df[a.date_col])
    bad = d.isna() & df[a.date_col].notna()
    if bad.any():
        d2 = pd.to_datetime("01-" + df.loc[bad, a.date_col].astype(str), errors="coerce", dayfirst=True)
        d = d.fillna(d2)
    if d.isna().any():
        print(f"{int(d.isna().sum())} row(s) with an unreadable date were left out")
    df = df[d.notna()].copy()
    df["_p"] = d[d.notna()].dt.to_period(a.freq)
    vals = [c.strip() for c in a.value_cols.split(",") if c.strip()] or \
        [c for c in df.columns if c not in groups + [a.date_col, "_p"] and pd.to_numeric(df[c], errors="coerce").notna().mean() > 0.8]
    for c in vals:
        df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0)
    agg = df.groupby(groups + ["_p"], dropna=False)[vals].sum().reset_index()
    start = pd.Period(a.start, a.freq) if a.start else agg["_p"].min()
    end = pd.Period(a.end, a.freq) if a.end else agg["_p"].max()
    periods = pd.period_range(start, end, freq=a.freq)
    if groups:
        keys = agg[groups].drop_duplicates()
        grid = keys.merge(pd.DataFrame({"_p": periods}), how="cross")
    else:
        grid = pd.DataFrame({"_p": periods})
    full = grid.merge(agg, on=groups + ["_p"], how="left", indicator=True)
    full["Filled"] = (full["_merge"] == "left_only").map({True: "Yes", False: ""})
    full = full.drop(columns="_merge")
    for c in vals:
        full[c] = full[c].fillna(0)
    full[a.date_col] = full["_p"].astype(str)
    full = full[groups + [a.date_col] + vals + ["Filled"]].sort_values(groups + [a.date_col])
    wide = full.pivot_table(index=groups or None, columns=a.date_col, values=vals[0], aggfunc="sum").reset_index() if groups else \
        full.set_index(a.date_col)[vals].T.reset_index().rename(columns={"index": "Value"})
    out = a.out or str(default_out(Path(a.input), Path(a.input).stem + "_filled.xlsx"))
    save_excel({"Filled": full, "Wide": wide, "Added": full[full["Filled"] == "Yes"]}, out,
               money_cols=tuple(vals) + tuple(str(p) for p in periods))
    print(f"{len(periods)} periods x {len(grid) // max(len(periods), 1)} series, {int((full['Filled'] == 'Yes').sum())} row(s) added -> {out}")


if __name__ == "__main__":
    main()
