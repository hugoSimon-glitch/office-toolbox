#!/usr/bin/env python3
"""Batch-rename scanned receipts / invoices to YYYYMMDD_Vendor_Amount.ext (covers idea_invoice_rename).

Step 1 - make a mapping sheet listing every file in the folder:
    python rename_receipts.py --folder scans --make-template
    -> scans/rename_map.xlsx with columns File | Date | Vendor | Amount
       (fill in Date, Vendor, Amount; leave a row blank to skip that file)
Step 2 - preview (nothing is renamed):
    python rename_receipts.py --folder scans --map scans/rename_map.xlsx
Step 3 - rename for real:
    python rename_receipts.py --folder scans --map scans/rename_map.xlsx --apply

New name: 20261205_ABC_Trading_Ltd_1234.50.pdf
    * date accepts Excel dates, 2026-12-05, 05/12/2026 (day first)
    * vendor: characters not allowed in file names removed, spaces -> "_"
    * amount: 2 decimals, no thousands separator
    * if the name is taken, _2, _3 ... is added
    * every rename is written to rename_log.csv (old name, new name, time)
      so you can trace or undo it.

Dependencies: standard library, openpyxl
"""
import argparse
import csv
import re
from datetime import date, datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font

EXTS = {".pdf", ".jpg", ".jpeg", ".png", ".tif", ".tiff", ".heic", ".xlsx", ".docx"}


def to_date(v):
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    s = str(v or "").strip()
    for f in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%Y%m%d", "%d/%m/%y", "%Y/%m/%d"):
        try:
            return datetime.strptime(s, f).date()
        except ValueError:
            pass
    return None


def clean(s, max_len=40):
    s = re.sub(r'[\\/:*?"<>|\r\n\t]+', " ", str(s or "")).strip()
    s = re.sub(r"\s+", "_", s)
    return s[:max_len].strip("._")


def make_template(folder: Path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Map"
    ws.append(["File", "Date", "Vendor", "Amount"])
    for c in ws[1]:
        c.font = Font(bold=True)
    files = sorted(p.name for p in folder.iterdir() if p.is_file() and p.suffix.lower() in EXTS)
    for name in files:
        ws.append([name, None, None, None])
    ws.column_dimensions["A"].width = 40
    ws.column_dimensions["C"].width = 30
    out = folder / "rename_map.xlsx"
    wb.save(out)
    print(f"{len(files)} file(s) listed. Fill in {out} then run again with --map.")


def main():
    ap = argparse.ArgumentParser(description="Rename receipts to YYYYMMDD_Vendor_Amount")
    ap.add_argument("--folder", required=True)
    ap.add_argument("--make-template", action="store_true")
    ap.add_argument("--map", help="Excel with File, Date, Vendor, Amount")
    ap.add_argument("--apply", action="store_true", help="really rename (default = preview only)")
    args = ap.parse_args()

    folder = Path(args.folder)
    if args.make_template:
        make_template(folder)
        return
    if not args.map:
        raise SystemExit("Give --map (or --make-template first).")

    ws = load_workbook(args.map, data_only=True).active
    hdr = [str(c.value).strip() if c.value else "" for c in ws[1]]
    try:
        i_file, i_date, i_vend, i_amt = (hdr.index(h) for h in ("File", "Date", "Vendor", "Amount"))
    except ValueError:
        raise SystemExit(f"Mapping needs headers File, Date, Vendor, Amount. Found: {hdr}")

    taken = {p.name.lower() for p in folder.iterdir()}
    plan, problems = [], []
    for row in ws.iter_rows(min_row=2, values_only=True):
        old = row[i_file]
        if not old:
            continue
        src = folder / str(old)
        d, vend, amt = to_date(row[i_date]), clean(row[i_vend]), row[i_amt]
        if not src.exists():
            problems.append(f"{old}: file not found")
            continue
        if d is None and not vend and amt in (None, ""):
            continue  # left blank on purpose
        try:
            amt_txt = f"{float(str(amt).replace(',', '')):.2f}"
        except (TypeError, ValueError):
            problems.append(f"{old}: bad amount {amt!r}")
            continue
        if d is None or not vend:
            problems.append(f"{old}: missing date or vendor")
            continue
        base = f"{d:%Y%m%d}_{vend}_{amt_txt}"
        new = base + src.suffix.lower()
        n = 2
        while new.lower() in taken and new.lower() != src.name.lower():
            new = f"{base}_{n}{src.suffix.lower()}"
            n += 1
        taken.add(new.lower())
        plan.append((src, folder / new))

    for src, dst in plan:
        print(f"{'RENAME' if args.apply else 'would rename'}: {src.name}  ->  {dst.name}")
    for p in problems:
        print("SKIPPED:", p)

    if args.apply and plan:
        log = folder / "rename_log.csv"
        new_log = not log.exists()
        with open(log, "a", newline="", encoding="utf-8-sig") as f:
            w = csv.writer(f)
            if new_log:
                w.writerow(["time", "old_name", "new_name"])
            for src, dst in plan:
                if src == dst:
                    continue
                src.rename(dst)
                w.writerow([datetime.now().isoformat(timespec="seconds"), src.name, dst.name])
        print(f"{len(plan)} file(s) renamed. Log: {log}")
    elif plan:
        print(f"\nPreview only. Add --apply to rename {len(plan)} file(s).")


if __name__ == "__main__":
    main()
