#!/usr/bin/env python3
"""Employee expense claim compliance check (covers py_acc_08).

Rules checked on every claim line (edit LIMITS / options to your policy):
  * OVER LIMIT       amount above the per-category limit (LIMITS below or
                     a --limits file with Category, Limit)
  * NO RECEIPT NO.   receipt / invoice number blank
  * WEEKEND          expense date on Saturday or Sunday
  * HOLIDAY          expense date in a --holidays file (one date per line)
  * SAME DAY TWICE   same employee + same category + same date more than once
  * DUP RECEIPT      same receipt number used more than once (any employee)
  * LATE CLAIM       submitted more than --late-days after the expense date
                     (needs a Submitted column)
  * ROUND AMOUNT     whole hundreds without cents (optional, --round)
Input : claims Excel/CSV with Employee, Date, Category, Amount, Receipt No
        [, Submitted]
Output: Excel "Exceptions" (one row per issue) and "Claims" (all lines
        with an Issues column).

Example
    python expense_claim_check.py --input claims_dec.xlsx
    python expense_claim_check.py --input claims.csv --limits limits.xlsx --holidays hk_holidays.txt --late-days 60

Dependencies: pandas, openpyxl
"""
import argparse
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

# Default limits per claim line (HK$) - replace with your company policy.
LIMITS = {"MEAL": 500, "TAXI": 300, "TRAVEL": 10000, "ENTERTAINMENT": 2000, "OTHER": 1000}


def read_table(path, sheet=None):
    path = Path(path)
    if path.suffix.lower() in (".csv", ".txt"):
        return pd.read_csv(path)
    return pd.read_excel(path, sheet_name=sheet or 0)


def main():
    ap = argparse.ArgumentParser(description="Expense claim checks")
    ap.add_argument("--input", required=True)
    ap.add_argument("--emp-col", default="Employee")
    ap.add_argument("--date-col", default="Date")
    ap.add_argument("--cat-col", default="Category")
    ap.add_argument("--amt-col", default="Amount")
    ap.add_argument("--rcpt-col", default="Receipt No")
    ap.add_argument("--sub-col", default="Submitted")
    ap.add_argument("--limits", help="Excel/CSV with Category, Limit")
    ap.add_argument("--holidays", help="text file, one yyyy-mm-dd per line")
    ap.add_argument("--late-days", type=int, default=90)
    ap.add_argument("--round", action="store_true", help="flag round amounts (e.g. 300.00)")
    ap.add_argument("--dayfirst", action="store_true")
    ap.add_argument("--out", default="Expense_Claim_Check.xlsx")
    args = ap.parse_args()

    limits = dict(LIMITS)
    if args.limits:
        lt = read_table(args.limits)
        limits.update({str(k).strip().upper(): float(v) for k, v in zip(lt["Category"], lt["Limit"])})
    hols = set()
    if args.holidays:
        hols = {pd.Timestamp(x.strip()).date() for x in Path(args.holidays).read_text(encoding="utf-8").splitlines() if x.strip()}

    df = read_table(args.input).reset_index(drop=True)
    for c in (args.emp_col, args.date_col, args.cat_col, args.amt_col):
        if c not in df.columns:
            raise SystemExit(f"Column '{c}' not found. Columns are: {list(df.columns)}")
    d = pd.to_datetime(df[args.date_col], errors="coerce", dayfirst=args.dayfirst)
    amt = pd.to_numeric(df[args.amt_col], errors="coerce")
    cat = df[args.cat_col].astype(str).str.strip().str.upper()
    emp = df[args.emp_col].astype(str).str.strip().str.upper()
    rcpt = df[args.rcpt_col].astype(str).str.strip().str.replace(r"\.0$", "", regex=True) if args.rcpt_col in df.columns else pd.Series("", index=df.index)
    rcpt = rcpt.where(~rcpt.str.upper().isin(["NAN", "NONE", ""]), "")

    issues = {i: [] for i in df.index}
    for i in df.index:
        lim = limits.get(cat[i], limits.get("OTHER"))
        if pd.notna(amt[i]) and lim is not None and amt[i] > lim:
            issues[i].append(f"OVER LIMIT ({amt[i]:,.2f} > {lim:,.2f})")
        if args.rcpt_col in df.columns and rcpt[i] == "":
            issues[i].append("NO RECEIPT NO.")
        if pd.isna(d[i]):
            issues[i].append("BAD DATE")
        else:
            if d[i].weekday() >= 5:
                issues[i].append("WEEKEND")
            if d[i].date() in hols:
                issues[i].append("HOLIDAY")
        if args.round and pd.notna(amt[i]) and amt[i] >= 100 and amt[i] % 100 == 0:
            issues[i].append("ROUND AMOUNT")

    key = emp + "|" + cat + "|" + d.dt.strftime("%Y-%m-%d")
    for i in key[key.duplicated(keep=False) & d.notna()].index:
        issues[i].append("SAME DAY TWICE")
    r_nonblank = rcpt[rcpt != ""]
    for i in r_nonblank[r_nonblank.duplicated(keep=False)].index:
        issues[i].append("DUP RECEIPT")
    if args.sub_col in df.columns:
        sub = pd.to_datetime(df[args.sub_col], errors="coerce", dayfirst=args.dayfirst)
        late = (sub - d).dt.days
        for i in late[late > args.late_days].index:
            issues[i].append(f"LATE CLAIM ({int(late[i])} days)")

    df.insert(0, "Source Row", df.index + 2)
    df["Issues"] = [", ".join(issues[i]) for i in df.index]
    exc = [{"Source Row": i + 2, "Employee": df.at[i, args.emp_col], "Date": d[i].date() if pd.notna(d[i]) else None,
            "Category": df.at[i, args.cat_col], "Amount": amt[i], "Issue": iss}
           for i in df.index for iss in issues[i]]
    exc = pd.DataFrame(exc, columns=["Source Row", "Employee", "Date", "Category", "Amount", "Issue"])

    with pd.ExcelWriter(args.out, engine="openpyxl") as xw:
        exc.to_excel(xw, sheet_name="Exceptions", index=False)
        df.to_excel(xw, sheet_name="Claims", index=False)
    wb = load_workbook(args.out)
    amber = PatternFill("solid", fgColor="FFEB9C")
    for ws in wb.worksheets:
        for c in ws[1]:
            c.font = Font(bold=True)
        if ws.title == "Claims":
            ii = [c.value for c in ws[1]].index("Issues")
            for row in ws.iter_rows(min_row=2):
                if row[ii].value:
                    for c in row:
                        c.fill = amber
        for col in ws.columns:
            w = max(len(str(c.value)) if c.value is not None else 0 for c in col) + 2
            ws.column_dimensions[get_column_letter(col[0].column)].width = min(max(w, 10), 50)
        ws.freeze_panes = "A2"
    wb.save(args.out)

    print(f"Claim lines: {len(df)}  Lines with issues: {(df['Issues'] != '').sum()}  Issues: {len(exc)}")
    if len(exc):
        print(exc["Issue"].str.split(" \\(").str[0].value_counts().to_string())
    print(f"Saved: {args.out}")


if __name__ == "__main__":
    main()
