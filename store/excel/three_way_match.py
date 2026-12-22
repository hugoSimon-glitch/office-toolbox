#!/usr/bin/env python3
"""三方對數 PO vs GRN vs Invoice (covers py2_acc_09)

Input : three files (Excel/CSV), each with PO No. and Item columns:
          --po       PO No., Item, Qty, Unit Price
          --grn      PO No., Item, Qty            (goods received, many GRNs summed)
          --invoice  PO No., Item, Qty, Unit Price (many invoices summed; price = weighted)
        Tolerances: --qty-tol (units, default 0) and --price-tol (%, default 0.5).
Output: Excel with
          "Match"      one row per PO line: ordered, received, invoiced qty and price,
                       amount, Status (MATCHED / QTY: INV>GRN / PRICE DIFF / NO GRN /
                       NO INVOICE / NOT ON PO ...)
          "Exceptions" only lines that are not MATCHED
          "Summary"    count and amount by Status

Example
    python three_way_match.py --po po.xlsx --grn grn.xlsx --invoice inv.xlsx
    python three_way_match.py --po po.csv --grn grn.csv --invoice inv.csv --qty-tol 1 --price-tol 1

Dependencies: pandas, openpyxl
"""
import argparse
from pathlib import Path

import pandas as pd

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


def load(path, a, with_price):
    df = read_table(path)
    df["PO No."] = df[a.po_col].astype(str).str.strip()
    df["Item"] = df[a.item_col].astype(str).str.strip()
    df["Qty"] = pd.to_numeric(df[a.qty_col], errors="coerce").fillna(0)
    agg = {"Qty": ("Qty", "sum")}
    if with_price:
        df["Price"] = pd.to_numeric(df[a.price_col], errors="coerce").fillna(0)
        df["Amt"] = df["Qty"] * df["Price"]
        agg["Amt"] = ("Amt", "sum")
    g = df.groupby(["PO No.", "Item"], as_index=False).agg(**agg)
    if with_price:
        g["Price"] = (g["Amt"] / g["Qty"]).where(g["Qty"] != 0, 0).round(4)
        g = g.drop(columns="Amt")
    return g


def main():
    ap = argparse.ArgumentParser(description="3-way match PO / GRN / invoice")
    ap.add_argument("--po", required=True)
    ap.add_argument("--grn", required=True)
    ap.add_argument("--invoice", required=True)
    ap.add_argument("--po-col", default="PO No.")
    ap.add_argument("--item-col", default="Item")
    ap.add_argument("--qty-col", default="Qty")
    ap.add_argument("--price-col", default="Unit Price")
    ap.add_argument("--qty-tol", type=float, default=0)
    ap.add_argument("--price-tol", type=float, default=0.5, help="%%")
    ap.add_argument("--out", default="three_way_match.xlsx")
    a = ap.parse_args()
    po = load(a.po, a, True).rename(columns={"Qty": "PO Qty", "Price": "PO Price"})
    grn = load(a.grn, a, False).rename(columns={"Qty": "GRN Qty"})
    inv = load(a.invoice, a, True).rename(columns={"Qty": "Inv Qty", "Price": "Inv Price"})
    m = po.merge(grn, on=["PO No.", "Item"], how="outer").merge(inv, on=["PO No.", "Item"], how="outer")
    status = []
    for _, r in m.iterrows():
        s = []
        if pd.isna(r["PO Qty"]):
            s.append("NOT ON PO")
        if pd.isna(r["GRN Qty"]):
            s.append("NO GRN")
        if pd.isna(r["Inv Qty"]):
            s.append("NO INVOICE")
        if not s or s == ["NO INVOICE"]:
            g, i, p = r["GRN Qty"], r["Inv Qty"], r["PO Qty"]
            if pd.notna(i) and i - g > a.qty_tol:
                s.append("QTY: INV>GRN")
            if g - p > a.qty_tol:
                s.append("QTY: GRN>PO")
            if pd.notna(i) and i - p > a.qty_tol:
                s.append("QTY: INV>PO")
            if pd.notna(r["Inv Price"]) and r["PO Price"] and \
                    abs(r["Inv Price"] - r["PO Price"]) / r["PO Price"] * 100 > a.price_tol:
                s.append("PRICE DIFF")
            if pd.notna(i) and p - g > a.qty_tol and not s:
                s.append("PART RECEIVED")
        status.append(" | ".join(s) if s else "MATCHED")
    m["Status"] = status
    m["Inv Amount"] = (m["Inv Qty"].fillna(0) * m["Inv Price"].fillna(0)).round(2)
    m["Price Var Amount"] = ((m["Inv Price"] - m["PO Price"]) * m["Inv Qty"]).round(2)
    exc = m[m["Status"] != "MATCHED"]
    summ = m.groupby("Status", as_index=False).agg(Lines=("Item", "count"), Amount=("Inv Amount", "sum"))
    save_excel({"Match": m, "Exceptions": exc, "Summary": summ}, a.out,
               money_cols=("PO Price", "Inv Price", "Inv Amount", "Price Var Amount", "Amount"))
    print(f"{len(m)} lines, {len(exc)} exceptions -> {a.out}")


if __name__ == "__main__":
    main()
