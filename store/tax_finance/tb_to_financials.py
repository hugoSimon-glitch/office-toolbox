#!/usr/bin/env python3
"""Trial Balance -> P&L and Balance Sheet using a mapping table (covers py_acc_10).

Input : 1. TB (Excel/CSV): Account, Name, Balance  (Dr +, Cr -)
           or Debit / Credit columns: --debit-col Debit --credit-col Credit
        2. Mapping (Excel/CSV): Account, Statement (PL / BS), Line, Order
           - Line  = caption, e.g. "Revenue", "Staff costs", "Trade receivables"
           - Order = sort order of the caption on the statement (number)
           A mapping row may use a range: Account "4000-4999" covers all
           numeric accounts in that range (exact codes win over ranges).
Output: Excel with
           "P&L"           captions with amounts (income shown positive) and
                           Profit / (loss) for the period
           "Balance Sheet" captions, Net assets, Equity incl. current profit
           "Mapped TB"     every TB line with its caption
           "Unmapped"      TB accounts with no mapping (fix these first!)
Checks printed: TB total = 0, BS balances after adding P&L.

Example
    python tb_to_financials.py --tb tb_dec.xlsx --map coa_mapping.xlsx --title "ABC Ltd FY2026"

Dependencies: pandas, openpyxl
"""
import argparse
import re
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter


def read_table(path, sheet=None):
    path = Path(path)
    if path.suffix.lower() in (".csv", ".txt"):
        return pd.read_csv(path, dtype=str)
    return pd.read_excel(path, sheet_name=sheet or 0, dtype=str)


def key(s):
    return re.sub(r"\.0$", "", str(s).strip().upper()) if s is not None else ""


def build_lookup(mp):
    exact, ranges = {}, []
    for _, r in mp.iterrows():
        k = key(r["Account"])
        val = (str(r["Statement"]).strip().upper(), str(r["Line"]).strip(),
               float(r["Order"]) if str(r.get("Order", "")).strip() not in ("", "nan", "None") else 999)
        m = re.fullmatch(r"(\d+)\s*-\s*(\d+)", k)
        if m:
            ranges.append((int(m.group(1)), int(m.group(2)), val))
        else:
            exact[k] = val
    return exact, ranges


def lookup(acct, exact, ranges):
    k = key(acct)
    if k in exact:
        return exact[k]
    if k.isdigit():
        for lo, hi, val in ranges:
            if lo <= int(k) <= hi:
                return val
    return None


def main():
    ap = argparse.ArgumentParser(description="TB to P&L / BS")
    ap.add_argument("--tb", required=True)
    ap.add_argument("--map", required=True)
    ap.add_argument("--acct-col", default="Account")
    ap.add_argument("--name-col", default="Name")
    ap.add_argument("--bal-col", default="Balance")
    ap.add_argument("--debit-col")
    ap.add_argument("--credit-col")
    ap.add_argument("--title", default="Financial statements")
    ap.add_argument("--out", default="Financials_from_TB.xlsx")
    a = ap.parse_args()

    tb = read_table(a.tb)
    mp = read_table(a.map)
    for c in ("Account", "Statement", "Line"):
        if c not in mp.columns:
            raise SystemExit(f"Mapping needs columns Account, Statement, Line[, Order]. Found: {list(mp.columns)}")
    if a.debit_col and a.credit_col:
        tb["_bal"] = pd.to_numeric(tb[a.debit_col], errors="coerce").fillna(0) - pd.to_numeric(tb[a.credit_col], errors="coerce").fillna(0)
    else:
        tb["_bal"] = pd.to_numeric(tb[a.bal_col], errors="coerce").fillna(0)
    tb["_bal"] = tb["_bal"].round(2)
    exact, ranges = build_lookup(mp)
    res = tb[a.acct_col].map(lambda x: lookup(x, exact, ranges))
    tb["Statement"] = res.map(lambda v: v[0] if v else None)
    tb["Line"] = res.map(lambda v: v[1] if v else None)
    tb["Order"] = res.map(lambda v: v[2] if v else None)

    unmapped = tb[tb["Statement"].isna()]
    pl = tb[tb["Statement"] == "PL"].groupby(["Order", "Line"], as_index=False)["_bal"].sum().sort_values("Order")
    pl["Amount"] = (-pl["_bal"]).round(2)          # income positive, expenses negative
    profit = round(pl["Amount"].sum(), 2)
    bs = tb[tb["Statement"] == "BS"].groupby(["Order", "Line"], as_index=False)["_bal"].sum().sort_values("Order")
    bs["Amount"] = bs["_bal"].round(2)              # assets +, liabilities / equity -
    net = round(bs["Amount"].sum(), 2)

    pl_out = pd.concat([pl[["Line", "Amount"]],
                        pd.DataFrame([{"Line": "Profit / (loss) for the period", "Amount": profit}])], ignore_index=True)
    bs_out = pd.concat([bs[["Line", "Amount"]],
                        pd.DataFrame([{"Line": "Profit / (loss) for the period (to equity)", "Amount": -profit},
                                      {"Line": "Check: should be 0", "Amount": round(net - profit, 2)}])], ignore_index=True)
    bs_out.loc[bs_out["Line"] != "Check: should be 0", "Note"] = ""
    with pd.ExcelWriter(a.out, engine="openpyxl") as xw:
        pl_out.rename(columns={"Line": f"{a.title} - Profit and loss"}).to_excel(xw, sheet_name="P&L", index=False)
        bs_out.drop(columns="Note").rename(columns={"Line": f"{a.title} - Balance sheet (Dr +, Cr -)"}).to_excel(xw, sheet_name="Balance Sheet", index=False)
        tb.drop(columns="_bal").assign(Balance_used=tb["_bal"]).to_excel(xw, sheet_name="Mapped TB", index=False)
        unmapped.drop(columns=["_bal", "Statement", "Line", "Order"]).to_excel(xw, sheet_name="Unmapped", index=False)
    wb = load_workbook(a.out)
    for ws in wb.worksheets:
        for c in ws[1]:
            c.font = Font(bold=True)
        for col in ws.columns:
            w = max(len(str(c.value)) if c.value is not None else 0 for c in col) + 2
            ws.column_dimensions[get_column_letter(col[0].column)].width = min(max(w, 12), 60)
            for c in col[1:]:
                if isinstance(c.value, (int, float)):
                    c.number_format = "#,##0.00;(#,##0.00)"
    for name in ("P&L", "Balance Sheet"):
        ws = wb[name]
        for r in range(ws.max_row - (0 if name == "P&L" else 1), ws.max_row + 1):
            ws.cell(r, 1).font = Font(bold=True)
            ws.cell(r, 2).font = Font(bold=True)
    wb.save(a.out)

    print(f"TB lines: {len(tb)}  TB total (should be 0): {tb['_bal'].sum():,.2f}")
    print(f"Unmapped accounts: {len(unmapped)}  (balance {unmapped['_bal'].sum():,.2f})")
    print(f"Profit / (loss): {profit:,.2f}   BS check (should be 0): {net - profit:,.2f}")
    print(f"Saved: {a.out}")


if __name__ == "__main__":
    main()
