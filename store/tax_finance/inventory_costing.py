#!/usr/bin/env python3
"""存貨成本計算器 FIFO / 加權平均 (covers py2_acc_02)

Input : stock movement file (Excel/CSV), one row per movement, columns
          Date, Item, Type (IN / OUT), Qty, Unit Cost (needed on IN rows only)
        Column names can be changed with --date-col, --item-col, --type-col,
        --qty-col, --cost-col. Rows are processed in date order (file order
        within the same date). An opening balance is an IN row dated first.
Output: Excel with
          "Movements" each OUT row costed (COGS) and running balance per item
          "Closing"   closing qty, closing value, unit cost per item
          "COGS"      total COGS per item
          "Layers"    FIFO layers left at the end (FIFO only)
          "Errors"    OUT rows that took more than the stock on hand
Methods: fifo (first in, first out) or wavg (perpetual moving weighted average).

Example
    python inventory_costing.py --input stock_moves.xlsx --method fifo
    python inventory_costing.py --input stock_moves.csv --method wavg --out cogs_wavg.xlsx

Dependencies: pandas, openpyxl
"""
import argparse
import os
from collections import defaultdict, deque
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
    ap = argparse.ArgumentParser(description="FIFO / weighted average inventory costing")
    ap.add_argument("--input", required=True)
    ap.add_argument("--method", choices=["fifo", "wavg"], default="fifo")
    ap.add_argument("--date-col", default="Date")
    ap.add_argument("--item-col", default="Item")
    ap.add_argument("--type-col", default="Type")
    ap.add_argument("--qty-col", default="Qty")
    ap.add_argument("--cost-col", default="Unit Cost")
    ap.add_argument("--out")
    a = ap.parse_args()
    df = read_table(a.input)
    df["_d"] = to_date(df[a.date_col])
    df["_o"] = range(len(df))
    df = df.sort_values(["_d", "_o"]).reset_index(drop=True)
    layers = defaultdict(deque)          # FIFO: item -> deque[[qty, cost]]
    wq, wv = defaultdict(float), defaultdict(float)   # WAVG: qty, value
    out_rows, errors = [], []
    for _, r in df.iterrows():
        item, typ = str(r[a.item_col]).strip(), str(r[a.type_col]).strip().upper()
        qty = float(pd.to_numeric(r[a.qty_col], errors="coerce") or 0)
        row = {"Date": r["_d"].date() if pd.notna(r["_d"]) else r[a.date_col], "Item": item, "Type": typ, "Qty": qty}
        if typ.startswith("IN"):
            cost = float(pd.to_numeric(r.get(a.cost_col), errors="coerce") or 0)
            layers[item].append([qty, cost])
            wq[item] += qty
            wv[item] = round(wv[item] + qty * cost, 2)
            row.update({"Unit Cost": cost, "Value In": round(qty * cost, 2), "COGS": 0.0})
        elif typ.startswith("OUT"):
            if a.method == "fifo":
                need, cogs = qty, 0.0
                while need > 1e-9 and layers[item]:
                    lay = layers[item][0]
                    take = min(need, lay[0])
                    cogs += take * lay[1]
                    lay[0] -= take
                    need -= take
                    if lay[0] <= 1e-9:
                        layers[item].popleft()
                if need > 1e-9:
                    errors.append({**row, "Short Qty": round(need, 4), "Note": "OUT exceeds stock on hand"})
                cogs = round(cogs, 2)
                wq[item] -= qty
                wv[item] = round(sum(q * c for q, c in layers[item]), 2)
            else:
                avg = wv[item] / wq[item] if wq[item] > 1e-9 else 0.0
                if qty > wq[item] + 1e-9:
                    errors.append({**row, "Short Qty": round(qty - wq[item], 4), "Note": "OUT exceeds stock on hand"})
                cogs = round(min(qty, max(wq[item], 0)) * avg, 2)
                wq[item] -= qty
                wv[item] = 0.0 if wq[item] < 1e-9 else round(wv[item] - cogs, 2)
            row.update({"Unit Cost": round(cogs / qty, 4) if qty else 0, "Value In": 0.0, "COGS": cogs})
        else:
            errors.append({**row, "Note": f"unknown Type '{typ}' (use IN / OUT)"})
            continue
        row.update({"Qty on Hand": round(wq[item], 4), "Value on Hand": wv[item]})
        out_rows.append(row)
    mv = pd.DataFrame(out_rows)
    closing = pd.DataFrame([{"Item": k, "Closing Qty": round(wq[k], 4), "Closing Value": wv[k],
                             "Unit Cost": round(wv[k] / wq[k], 4) if abs(wq[k]) > 1e-9 else 0}
                            for k in sorted(wq)])
    cogs = mv.groupby("Item", as_index=False)["COGS"].sum() if len(mv) else pd.DataFrame(columns=["Item", "COGS"])
    sheets = {"Movements": mv, "Closing": closing, "COGS": cogs}
    if a.method == "fifo":
        sheets["Layers"] = pd.DataFrame([{"Item": k, "Qty": q, "Unit Cost": c, "Value": round(q * c, 2)}
                                         for k in sorted(layers) for q, c in layers[k]])
    sheets["Errors"] = pd.DataFrame(errors) if errors else pd.DataFrame([{"Note": "none"}])
    out = a.out or str(default_out(Path(a.input), Path(a.input).stem + f"_{a.method}.xlsx"))
    save_excel(sheets, out, money_cols=("Value In", "COGS", "Value on Hand", "Closing Value", "Value"))
    print(f"{a.method.upper()}: COGS {mv['COGS'].sum():,.2f}, closing {closing['Closing Value'].sum():,.2f}, errors {len(errors)} -> {out}")


if __name__ == "__main__":
    main()
