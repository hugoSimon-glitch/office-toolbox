#!/usr/bin/env python3
"""Bank reconciliation statement (covers py_acc_09).

Matches the cash book (ledger) against the bank statement and builds the
standard reconciliation:

    Balance per bank statement
    + Deposits in transit        (in the cash book, not yet on the statement)
    - Outstanding (unpresented) cheques / payments
    = Adjusted bank balance
    Balance per cash book
    + / - items on the statement not yet in the cash book (bank charges,
          interest, direct credits) -> adjust the books
    = Adjusted book balance        -> must equal the adjusted bank balance

Matching (in this order, each line used once):
    1. same cheque / reference number and same amount
    2. same amount and dates within --days (default 5)
Input : two Excel/CSV files, each with Date, Description, Amount
        (+ receipts / - payments, as seen from the company), optional Ref.
        Or use Deposit / Withdrawal columns: --in-col Deposit --out-col Withdrawal
Output: Excel "Reconciliation", "Book only", "Bank only", "Matched".

Example
    python bank_reconciliation.py --book cashbook_dec.xlsx --bank stmt_dec.xlsx \
        --bank-balance 11300.73 --book-balance 13850.00 --as-at 2026-12-31

Dependencies: pandas, openpyxl
"""
import argparse
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter


def read_table(path, sheet=None):
    path = Path(path)
    if path.suffix.lower() in (".csv", ".txt"):
        return pd.read_csv(path)
    return pd.read_excel(path, sheet_name=sheet or 0)


def prepare(df, a, label):
    out = pd.DataFrame()
    out["Date"] = pd.to_datetime(df[a.date_col], errors="coerce", dayfirst=a.dayfirst)
    out["Description"] = df[a.desc_col].astype(str) if a.desc_col in df.columns else ""
    if a.in_col and a.out_col and a.in_col in df.columns:
        out["Amount"] = pd.to_numeric(df[a.in_col], errors="coerce").fillna(0) - pd.to_numeric(df[a.out_col], errors="coerce").fillna(0)
    else:
        out["Amount"] = pd.to_numeric(df[a.amt_col], errors="coerce")
    out["Amount"] = out["Amount"].round(2)
    out["Ref"] = (df[a.ref_col].astype(str).str.strip().str.replace(r"\.0$", "", regex=True).str.upper()
                  if a.ref_col in df.columns else "")
    out["Ref"] = out["Ref"].replace({"NAN": "", "NONE": ""})
    out["Source"] = label
    out["Row"] = df.index + 2
    return out[out["Amount"].notna() & (out["Amount"] != 0)].reset_index(drop=True)


def match(book, bank, days):
    book["Match"] = None
    bank["Match"] = None
    pairs = []
    # pass 1: reference + amount
    for i, b in book.iterrows():
        if not b["Ref"]:
            continue
        cand = bank[(bank["Match"].isna()) & (bank["Ref"] == b["Ref"]) & (bank["Amount"] == b["Amount"])]
        if len(cand):
            j = cand.index[0]
            book.at[i, "Match"], bank.at[j, "Match"] = j, i
            pairs.append((i, j, "Ref + amount"))
    # pass 2: amount + nearest date within N days
    for i, b in book[book["Match"].isna()].iterrows():
        cand = bank[(bank["Match"].isna()) & (bank["Amount"] == b["Amount"])]
        if pd.notna(b["Date"]):
            cand = cand[(cand["Date"] - b["Date"]).abs().dt.days <= days]
        if len(cand):
            j = (cand["Date"] - b["Date"]).abs().idxmin() if pd.notna(b["Date"]) else cand.index[0]
            book.at[i, "Match"], bank.at[j, "Match"] = j, i
            pairs.append((i, j, f"Amount, date within {days}d"))
    return pairs


def main():
    ap = argparse.ArgumentParser(description="Bank reconciliation")
    ap.add_argument("--book", required=True)
    ap.add_argument("--bank", required=True)
    ap.add_argument("--book-balance", type=float, required=True, help="cash book balance at the date")
    ap.add_argument("--bank-balance", type=float, required=True, help="bank statement closing balance")
    ap.add_argument("--as-at", default="")
    ap.add_argument("--date-col", default="Date")
    ap.add_argument("--desc-col", default="Description")
    ap.add_argument("--amt-col", default="Amount")
    ap.add_argument("--ref-col", default="Ref")
    ap.add_argument("--in-col")
    ap.add_argument("--out-col")
    ap.add_argument("--days", type=int, default=5)
    ap.add_argument("--dayfirst", action="store_true")
    ap.add_argument("--out", default="Bank_Reconciliation.xlsx")
    a = ap.parse_args()

    book = prepare(read_table(a.book), a, "Book")
    bank = prepare(read_table(a.bank), a, "Bank")
    pairs = match(book, bank, a.days)

    book_only = book[book["Match"].isna()]
    bank_only = bank[bank["Match"].isna()]
    dit = book_only[book_only["Amount"] > 0]
    unpresented = book_only[book_only["Amount"] < 0]
    bank_cr = bank_only[bank_only["Amount"] > 0]
    bank_dr = bank_only[bank_only["Amount"] < 0]

    adj_bank = round(a.bank_balance + dit["Amount"].sum() + unpresented["Amount"].sum(), 2)
    adj_book = round(a.book_balance + bank_only["Amount"].sum(), 2)
    diff = round(adj_bank - adj_book, 2)

    rec = [
        ("Balance per bank statement", a.bank_balance),
        ("Add: deposits in transit", round(dit["Amount"].sum(), 2)),
        ("Less: outstanding cheques / payments", round(unpresented["Amount"].sum(), 2)),
        ("Adjusted bank balance", adj_bank),
        ("", None),
        ("Balance per cash book", a.book_balance),
        ("Add: bank credits not in book (interest, direct credits)", round(bank_cr["Amount"].sum(), 2)),
        ("Less: bank debits not in book (charges, autopay)", round(bank_dr["Amount"].sum(), 2)),
        ("Adjusted book balance", adj_book),
        ("", None),
        ("Unreconciled difference (should be 0)", diff),
    ]
    rec_df = pd.DataFrame(rec, columns=[f"Bank reconciliation {a.as_at}".strip(), "HK$"])
    matched = pd.DataFrame([{"Book row": book.at[i, "Row"], "Bank row": bank.at[j, "Row"], "Date (book)": book.at[i, "Date"],
                             "Date (bank)": bank.at[j, "Date"], "Amount": book.at[i, "Amount"],
                             "Book description": book.at[i, "Description"], "Bank description": bank.at[j, "Description"],
                             "Rule": rule} for i, j, rule in pairs])
    cols = ["Row", "Date", "Ref", "Description", "Amount"]
    with pd.ExcelWriter(a.out, engine="openpyxl") as xw:
        rec_df.to_excel(xw, sheet_name="Reconciliation", index=False)
        book_only[cols].to_excel(xw, sheet_name="Book only", index=False)
        bank_only[cols].to_excel(xw, sheet_name="Bank only", index=False)
        matched.to_excel(xw, sheet_name="Matched", index=False)
    wb = load_workbook(a.out)
    for ws in wb.worksheets:
        for c in ws[1]:
            c.font = Font(bold=True)
        for col in ws.columns:
            w = max(len(str(c.value)) if c.value is not None else 0 for c in col) + 2
            ws.column_dimensions[get_column_letter(col[0].column)].width = min(max(w, 12), 60)
            for c in col[1:]:
                if isinstance(c.value, float):
                    c.number_format = "#,##0.00;(#,##0.00)"
                elif hasattr(c.value, "year"):
                    c.number_format = "yyyy-mm-dd"
    ws = wb["Reconciliation"]
    for r in (5, 10, 12):
        ws.cell(r, 1).font = Font(bold=True)
        ws.cell(r, 2).font = Font(bold=True)
    wb.save(a.out)

    print(rec_df.to_string(index=False))
    print(f"Matched pairs: {len(pairs)}  Book only: {len(book_only)}  Bank only: {len(bank_only)}")
    print(f"Saved: {a.out}")


if __name__ == "__main__":
    main()
