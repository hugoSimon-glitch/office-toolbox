#!/usr/bin/env python3
"""Excel 多層表頭 Multi-header 攤平工具 (covers py2_xl_07)

Turns a system report whose headings take two or more rows (often with merged
cells, e.g. "2026" over "Jan | Feb | Mar") into one heading row per column,
ready for pivot tables, Power Query or a database.

Input : --input Excel/CSV, --sheet (default first), --header-rows N (default 2),
        --skip-rows M (title lines above the headings, default 0),
        --sep " - " (joins the heading levels: "2026 - Jan"),
        --fill-down "Region,Branch" (label columns that are filled only on the
        first line of each group), --drop-total drops rows whose first cell
        contains "Total" / "合計" / "小計".
Output: <name>_flat.xlsx with one header row. Headings missing under a merged
        cell are filled from the left; repeated names get " (2)", " (3)".
        Fully empty rows and columns are removed.

Example
    python flatten_multiheader.py --input sales_by_month.xlsx --header-rows 2
    python flatten_multiheader.py --input erp_report.xlsx --skip-rows 3 --header-rows 3 --fill-down "Company,Department" --drop-total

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
    ap = argparse.ArgumentParser(description="Flatten multi-row headers")
    ap.add_argument("--input", required=True)
    ap.add_argument("--sheet")
    ap.add_argument("--header-rows", type=int, default=2)
    ap.add_argument("--skip-rows", type=int, default=0)
    ap.add_argument("--sep", default=" - ")
    ap.add_argument("--fill-down", default="")
    ap.add_argument("--drop-total", action="store_true")
    ap.add_argument("--out")
    a = ap.parse_args()
    p = Path(a.input)
    raw = pd.read_csv(p, header=None, dtype=object, encoding="utf-8-sig") if p.suffix.lower() == ".csv" else \
        pd.read_excel(p, sheet_name=a.sheet or 0, header=None, dtype=object)
    raw = raw.iloc[a.skip_rows:].dropna(how="all").dropna(axis=1, how="all").reset_index(drop=True)
    head = raw.iloc[:a.header_rows].copy()
    for i in range(len(head) - 1):  # merged cells: fill across, inside the parent heading only
        prev = None
        for j in range(head.shape[1]):
            v = head.iat[i, j]
            empty = pd.isna(v) or str(v).strip() == ""
            same_parent = i == 0 or (j > 0 and head.iat[i - 1, j] == head.iat[i - 1, j - 1])
            if empty and prev is not None and same_parent:
                head.iat[i, j] = prev
            elif not empty:
                prev = v
            else:
                prev = None
    names, seen = [], {}
    for j in range(head.shape[1]):
        parts = []
        for i in range(len(head)):
            v = head.iat[i, j]
            if pd.notna(v) and str(v).strip() and (not parts or str(v).strip() != parts[-1]):
                parts.append(str(v).strip().replace("\n", " "))
        n = a.sep.join(parts) or f"Column{j + 1}"
        seen[n] = seen.get(n, 0) + 1
        names.append(n if seen[n] == 1 else f"{n} ({seen[n]})")
    data = raw.iloc[a.header_rows:].reset_index(drop=True)
    data.columns = names
    for c in [c.strip() for c in a.fill_down.split(",") if c.strip()]:
        if c in data:
            data[c] = data[c].ffill()
        else:
            print(f"fill-down column not found: {c}")
    if a.drop_total:
        mask = pd.Series(False, index=data.index)
        for col in data.columns[:3]:
            mask |= data[col].astype(str).str.contains(r"(?i)\btotal\b|合計|小計|總計", na=False)
        data = data[~mask]
    for c in data.columns:
        conv = pd.to_numeric(data[c], errors="coerce")
        if conv.notna().sum() >= 0.8 * data[c].notna().sum() and data[c].notna().any():
            data[c] = conv
    data = data.dropna(how="all")
    out = a.out or str(default_out(p, p.stem + "_flat.xlsx"))
    save_excel({"Flat": data}, out)
    print(f"{len(names)} columns, {len(data)} rows -> {out}")
    print("headers: " + " | ".join(names[:8]) + (" ..." if len(names) > 8 else ""))


if __name__ == "__main__":
    main()
