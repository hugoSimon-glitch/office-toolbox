#!/usr/bin/env python3
"""銀行月結單 PDF 自動提取交易轉 Excel (covers idea_bank_recon_pdf)

Input : a text-based bank e-Statement PDF (not a scanned image).

Reads the statement with pdfplumber and
pulls out Date, Description, Deposit, Withdrawal, Balance.

How lines are read (works for most HK bank layouts):
  * a transaction line starts with a date: 05/12/2026, 05-12-2026,
    05 Dec 2026, 05DEC2026, 05 Dec (year taken from --year) or 2026-12-05
  * the last 2-3 numbers on the line are amounts; the LAST one is the balance
  * lines without a date are added to the previous description
  * deposit vs withdrawal is decided from the change in balance
    (more reliable than column positions); if a line has no balance the
    single amount is put under "Amount (check)" for you to place
  * "B/F", "Balance brought forward" lines set the opening balance
Each row is checked: previous balance + deposit - withdrawal = balance.
Rows that do not agree are coloured red in the "Check" column.

Output: <pdf name>.xlsx with sheet "Transactions" (+ "Raw lines" for audit trail)

Example
    python bank_statement_pdf_to_excel.py --pdf HSBC_202612.pdf --year 2026
    python bank_statement_pdf_to_excel.py --pdf stmt.pdf --password 1234 --mmdd   (US date order)

Dependencies: pdfplumber, pandas, openpyxl
"""
import argparse
import os
import re
from datetime import datetime
from pathlib import Path

import pandas as pd
import pdfplumber
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

MONTHS = "JAN|FEB|MAR|APR|MAY|JUN|JUL|AUG|SEP|OCT|NOV|DEC"
DATE_RE = re.compile(
    rf"^\s*(?P<d>(\d{{4}}-\d{{1,2}}-\d{{1,2}})|(\d{{1,2}}[/\-.]\d{{1,2}}[/\-.]\d{{2,4}})|"
    rf"(\d{{1,2}}\s?(?:{MONTHS})[A-Z]*\s?(?:\d{{2,4}})?))\b",
    re.IGNORECASE,
)
AMT_RE = re.compile(r"\(?-?\d{1,3}(?:,\d{3})*(?:\.\d{2})\)?(?:\s?(?:CR|DR))?", re.IGNORECASE)
BF_RE = re.compile(r"(B/F|BROUGHT FORWARD|OPENING BALANCE|BALANCE FROM PREVIOUS)", re.IGNORECASE)
SKIP_RE = re.compile(r"(C/F|CARRIED FORWARD|CLOSING BALANCE|PAGE \d+|TOTAL)", re.IGNORECASE)


def default_out(src, name):
    """Default output: PYSTORE_DATA_OUT when run from the toolbox, else next to the input."""
    return Path(os.environ.get("PYSTORE_DATA_OUT") or Path(src).parent) / name


def parse_date(text, year, mmdd):
    t = text.strip().upper().replace(".", "/")
    fmts = ["%Y-%m-%d", "%m/%d/%Y", "%m/%d/%y", "%m-%d-%Y"] if mmdd else ["%Y-%m-%d", "%d/%m/%Y", "%d/%m/%y", "%d-%m-%Y", "%d-%m-%y"]
    fmts += ["%d %b %Y", "%d%b%Y", "%d %b %y", "%d%b%y", "%d %B %Y"]
    for f in fmts:
        try:
            return datetime.strptime(t, f).date()
        except ValueError:
            pass
    for f in ("%d %b", "%d%b"):
        try:
            return datetime.strptime(t[:6].strip(), f).date().replace(year=year)
        except ValueError:
            pass
    return None


def to_num(s):
    s = s.strip().upper()
    neg = s.startswith("(") or s.startswith("-") or s.endswith("DR")
    s = re.sub(r"[^\d.]", "", s)
    if not s:
        return None
    v = float(s)
    return -v if neg else v


def read_lines(pdf_path, password):
    with pdfplumber.open(pdf_path, password=password) as pdf:
        for pno, page in enumerate(pdf.pages, start=1):
            text = page.extract_text(x_tolerance=1.5, y_tolerance=3) or ""
            for line in text.splitlines():
                yield pno, line


def main():
    ap = argparse.ArgumentParser(description="Bank statement PDF to Excel")
    ap.add_argument("--pdf", required=True)
    ap.add_argument("--password", default=None)
    ap.add_argument("--year", type=int, default=datetime.today().year, help="year for dates like '05 Dec'")
    ap.add_argument("--mmdd", action="store_true", help="dates are MM/DD/YYYY (default DD/MM/YYYY)")
    ap.add_argument("--opening-balance", type=float, default=None)
    ap.add_argument("--out")
    args = ap.parse_args()

    rows, raw = [], []
    balance = args.opening_balance
    for pno, line in read_lines(args.pdf, args.password):
        raw.append({"Page": pno, "Line": line})
        if BF_RE.search(line):
            nums = AMT_RE.findall(line)
            if nums:
                balance = to_num(nums[-1])
            continue
        if SKIP_RE.search(line):
            continue
        m = DATE_RE.match(line)
        amounts = AMT_RE.findall(line)
        if m and amounts:
            d = parse_date(m.group("d"), args.year, args.mmdd)
            if d is None:
                continue
            desc = AMT_RE.sub(" ", line[m.end():])
            desc = re.sub(r"\s+", " ", desc).strip()
            vals = [to_num(a) for a in amounts]
            rows.append({"Date": d, "Description": desc, "Page": pno, "_vals": vals})
        elif rows and line.strip() and not amounts and not m:
            rows[-1]["Description"] = (rows[-1]["Description"] + " " + line.strip()).strip()

    out_rows = []
    for r in rows:
        vals = r.pop("_vals")
        dep = wdl = bal = chk = None
        if len(vals) >= 2:
            bal = vals[-1]
            amt = abs(vals[-2])
            if balance is not None:
                if abs(round(balance + amt - bal, 2)) < 0.005:
                    dep = amt
                elif abs(round(balance - amt - bal, 2)) < 0.005:
                    wdl = amt
                else:
                    chk = "Balance does not agree"
                    dep = amt if bal > balance else None
                    wdl = amt if bal <= balance else None
            else:
                chk = "No opening balance - side guessed"
                dep = amt
            balance = bal
        elif len(vals) == 1:
            chk = "Only one amount - place it"
            r["Amount (check)"] = vals[0]
        out_rows.append({**r, "Deposit": dep, "Withdrawal": wdl, "Balance": bal, "Check": chk or "OK"})

    df = pd.DataFrame(out_rows, columns=["Date", "Description", "Deposit", "Withdrawal", "Balance", "Amount (check)", "Check", "Page"])
    out = args.out or str(default_out(args.pdf, Path(args.pdf).stem + ".xlsx"))
    with pd.ExcelWriter(out, engine="openpyxl") as xw:
        df.to_excel(xw, sheet_name="Transactions", index=False)
        pd.DataFrame(raw).to_excel(xw, sheet_name="Raw lines", index=False)

    wb = load_workbook(out)
    ws = wb["Transactions"]
    red = PatternFill("solid", fgColor="FFC7CE")
    for c in ws[1]:
        c.font = Font(bold=True)
    for row in ws.iter_rows(min_row=2):
        row[0].number_format = "yyyy-mm-dd"
        for c in row[2:6]:
            c.number_format = "#,##0.00"
        if row[6].value != "OK":
            row[6].fill = red
    for i, w in enumerate([12, 60, 14, 14, 16, 16, 30, 6], start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"
    wb.save(out)

    n_bad = int((df["Check"] != "OK").sum())
    print(f"Transactions: {len(df)}  Deposits: {df['Deposit'].sum():,.2f}  Withdrawals: {df['Withdrawal'].sum():,.2f}")
    print(f"Rows to check: {n_bad}")
    print(f"Saved: {out}")


if __name__ == "__main__":
    main()
