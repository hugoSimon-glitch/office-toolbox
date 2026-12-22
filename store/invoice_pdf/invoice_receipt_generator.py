#!/usr/bin/env python3
"""Generate invoices / receipts as Word files from an order table (covers py_doc_02).

Input : Excel/CSV, one row per line item:
          Doc No, Date, Customer, Address, Description, Qty, Unit Price
        (optional: Email, Due Date, Discount %).
        Rows with the same Doc No become one document.
Output: <out-dir>/<Doc No>_<Customer>.docx with
          company block (edit COMPANY below), title INVOICE or RECEIPT,
          customer / document details, a line-item table
          (No., Description, Qty, Unit price, Amount), Subtotal, Discount,
          Total, amount in words (English), payment / footer notes.
        --pdf also saves a PDF if LibreOffice ("soffice") is installed;
        otherwise use Word (or VBA mod_Batch_PDF) to convert.

Example
    python invoice_receipt_generator.py --input orders_dec.xlsx --type invoice
    python invoice_receipt_generator.py --input receipts.xlsx --type receipt --out-dir receipts

Dependencies: python-docx, pandas
"""
import argparse
import re
import shutil
import subprocess
from pathlib import Path

import pandas as pd
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt

COMPANY = {
    "name": "Your Company Limited",
    "address": "Room 1234, 12/F, Example Building, Hong Kong",
    "contact": "Tel: 2123 4567   Email: accounts@example.com",
    "bank": "Bank: Example Bank  A/C No.: (fill in)  Payee: Your Company Limited",
}
CURRENCY = "HK$"

ONES = "zero one two three four five six seven eight nine ten eleven twelve thirteen fourteen fifteen sixteen seventeen eighteen nineteen".split()
TENS = "  twenty thirty forty fifty sixty seventy eighty ninety".split(" ")


def words(n):
    n = int(n)
    if n < 20:
        return ONES[n]
    if n < 100:
        return TENS[n // 10] + ("-" + ONES[n % 10] if n % 10 else "")
    if n < 1000:
        return ONES[n // 100] + " hundred" + (" and " + words(n % 100) if n % 100 else "")
    for size, name in ((10**9, "billion"), (10**6, "million"), (1000, "thousand")):
        if n >= size:
            rest = n % size
            return words(n // size) + " " + name + ((" and " if rest < 100 else " ") + words(rest) if rest else "")
    return str(n)


def amount_in_words(x):
    dollars = int(round(x * 100)) // 100
    cents = int(round(x * 100)) % 100
    s = f"Hong Kong Dollars {words(dollars).title().replace(' And ', ' and ')}"
    s += f" and Cents {words(cents).title()} Only" if cents else " Only"
    return s


def num(v):
    v = pd.to_numeric(v, errors="coerce")
    return 0.0 if pd.isna(v) else float(v)


def money(x):
    return f"{x:,.2f}"


def build(doc_no, g, kind):
    first = g.iloc[0]
    d = Document()
    st = d.styles["Normal"]
    st.font.name = "Arial"
    st.font.size = Pt(10)
    p = d.add_paragraph()
    r = p.add_run(COMPANY["name"])
    r.bold = True
    r.font.size = Pt(14)
    d.add_paragraph(COMPANY["address"] + "\n" + COMPANY["contact"])
    t = d.add_paragraph()
    t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    tr = t.add_run(kind.upper())
    tr.bold = True
    tr.font.size = Pt(16)

    info = d.add_table(rows=0, cols=2)
    left = f"To: {first.get('Customer', '')}\n{first.get('Address', '') if pd.notna(first.get('Address', '')) else ''}"
    date_txt = pd.to_datetime(first.get("Date")).strftime("%d %b %Y") if pd.notna(first.get("Date")) else ""
    right = f"{kind.title()} No.: {doc_no}\nDate: {date_txt}"
    if kind == "invoice" and "Due Date" in g.columns and pd.notna(first.get("Due Date")):
        right += f"\nDue date: {pd.to_datetime(first['Due Date']):%d %b %Y}"
    row = info.add_row().cells
    row[0].text, row[1].text = left, right
    d.add_paragraph()

    tbl = d.add_table(rows=1, cols=5)
    tbl.style = "Table Grid"
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    for c, h in zip(tbl.rows[0].cells, ["No.", "Description", "Qty", f"Unit price ({CURRENCY})", f"Amount ({CURRENCY})"]):
        c.text = h
        c.paragraphs[0].runs[0].bold = True
    subtotal = 0.0
    for i, (_, it) in enumerate(g.iterrows(), start=1):
        qty = num(it.get("Qty"))
        price = num(it.get("Unit Price"))
        amt = round(qty * price, 2)
        subtotal += amt
        cells = tbl.add_row().cells
        vals = [str(i), str(it.get("Description", "")), f"{qty:g}", money(price), money(amt)]
        for k, (c, v) in enumerate(zip(cells, vals)):
            c.text = v
            if k >= 2:
                c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
    subtotal = round(subtotal, 2)
    disc_pct = num(first.get("Discount %")) if "Discount %" in g.columns else 0.0
    discount = round(subtotal * disc_pct / 100, 2)
    total = round(subtotal - discount, 2)
    lines = [("Subtotal", subtotal)] + ([(f"Discount {disc_pct:g}%", -discount)] if discount else []) + [("TOTAL", total)]
    for label, v in lines:
        cells = tbl.add_row().cells
        cells[0].merge(cells[3])
        cells[0].text = label
        cells[0].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
        cells[4].text = money(v)
        cells[4].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
        if label == "TOTAL":
            cells[0].paragraphs[0].runs[0].bold = True
            cells[4].paragraphs[0].runs[0].bold = True

    d.add_paragraph(amount_in_words(total))
    if kind == "invoice":
        d.add_paragraph("Payment: " + COMPANY["bank"])
        d.add_paragraph("Please quote the invoice number with your payment.")
    else:
        d.add_paragraph("Received with thanks.")
    d.add_paragraph("\nThis is a computer-generated document.").runs[0].italic = True
    return d, total


def main():
    ap = argparse.ArgumentParser(description="Invoices / receipts from an order table")
    ap.add_argument("--input", required=True)
    ap.add_argument("--type", choices=["invoice", "receipt"], default="invoice")
    ap.add_argument("--doc-col", default="Doc No")
    ap.add_argument("--out-dir", default="invoices")
    ap.add_argument("--pdf", action="store_true", help="also convert to PDF with LibreOffice if installed")
    a = ap.parse_args()

    p = Path(a.input)
    df = pd.read_csv(p) if p.suffix.lower() == ".csv" else pd.read_excel(p)
    df.columns = [str(c).strip() for c in df.columns]
    need = [a.doc_col, "Customer", "Description", "Qty", "Unit Price"]
    miss = [c for c in need if c not in df.columns]
    if miss:
        raise SystemExit(f"Missing column(s): {miss}. Columns are: {list(df.columns)}")
    out = Path(a.out_dir)
    out.mkdir(parents=True, exist_ok=True)
    df["_doc"] = df[a.doc_col].astype(str).str.replace(r"\.0$", "", regex=True)
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    grand = 0
    for doc_no, g in df.groupby("_doc", sort=False):
        d, total = build(doc_no, g, a.type)
        name = re.sub(r'[\\/:*?"<>|]+', "_", f"{doc_no}_{g.iloc[0]['Customer']}")[:80]
        path = out / f"{name}.docx"
        d.save(path)
        grand += total
        print(f"{path.name}: {CURRENCY}{total:,.2f}")
        if a.pdf:
            if soffice:
                subprocess.run([soffice, "--headless", "--convert-to", "pdf", "--outdir", str(out), str(path)],
                               check=False, capture_output=True)
            else:
                print("  (no LibreOffice found - PDF skipped)")
    print(f"{df['_doc'].nunique()} document(s), total {CURRENCY}{grand:,.2f}, saved in {out}")


if __name__ == "__main__":
    main()
