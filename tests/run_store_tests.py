#!/usr/bin/env python3
"""Self-test: make small sample files and run every script once.

    python tests/run_store_tests.py              (from the project folder)
    python tests/run_store_tests.py --keep       (keep the sample / output folder to look at)

Creates a temporary folder with sample Excel / CSV / Word / PDF / SQLite
files, starts a tiny local web server (127.0.0.1 only) for the scraping
scripts, runs each of the 67 scripts with typical options and prints
PASS / FAIL with the reason. Nothing on the internet is contacted.
Use it after installing the packages to check your PC is set up:
    pip install pandas openpyxl pdfplumber python-docx requests beautifulsoup4 lxml reportlab
(reportlab is only needed here, to build the sample PDF; without it the PDF test is skipped.)
"""
import argparse
import datetime as dt
import functools
import http.server
import importlib.util
import os
import shutil
import subprocess
import sys
import tempfile
import threading
from pathlib import Path

STORE = Path(os.environ.get("PVE_TEST_STORE", Path(__file__).resolve().parents[1] / "store"))
SCRIPTS = {p.name: p for p in STORE.rglob("*.py")}
PORT = int(os.environ.get("PVE_TEST_PORT", "8765"))
HAS_REPORTLAB = importlib.util.find_spec("reportlab") is not None


def make_samples(w: Path):
    import numpy as np
    import pandas as pd
    from docx import Document

    X = lambda df, name, **k: df.to_excel(w / name, index=False, **k)
    X(pd.DataFrame({"Ref": ["IC001", "IC002", "IC003", 1004], "Amount": [100, 210.5, 300, 50]}), "CoA.xlsx")
    X(pd.DataFrame({"Ref": ["IC001", "IC002", "IC005", "1004"], "Amount": [100, 210.5, 70, 50]}), "CoB.xlsx")
    X(pd.DataFrame({"Party": ["A Ltd", "A Ltd", "B Co"], "Invoice": ["I1", "I2", "I3"],
                    "Date": ["2026-12-01", "2026-10-15", "2026-06-30"], "Amount": [1000, 500, 250.25]}), "open_ar.xlsx")
    X(pd.DataFrame({"Employee": ["A", "B", "C"], "RI": [6000, 20000, 45000], "ER": [300, 1000, 1500],
                    "EE": [0, 1000, 1400], "Start Date": [None, "2026-12-10", None]}), "payroll.xlsx")
    X(pd.DataFrame({"Vendor": ["ABC", "ABC", "XYZ"], "Invoice": ["INV-1", "INV1", "Z"], "Date": ["2026-12-01"] * 3,
                    "Amount": [100, 100, 50]}), "ap.xlsx")
    X(pd.DataFrame({"Ref": ["A1", "A2", "A1"], "Type": ["Accrual", "Accrual", "Reversal"],
                    "Date": ["2026-10-31", "2026-11-30", "2026-12-01"], "Amount": [1000, 500, -1000]}), "accruals.xlsx")
    X(pd.DataFrame({"Item": ["Insurance"], "Amount": [12000], "Start": ["2026-07-01"], "End": ["2027-06-30"]}), "prepay.xlsx")
    X(pd.DataFrame({"Journal No": ["J1", "J1", "J2"], "Debit": [100, 0, 50], "Credit": [0, 100, 0]}), "je.xlsx")
    X(pd.DataFrame({"Account": ["Bank USD", "Cash"], "Currency": ["USD", "HKD"], "FCY Balance": [10000, 300],
                    "Book HKD": [77800, 300]}), "fx_bal.xlsx")
    X(pd.DataFrame({"Currency": ["USD"], "Rate": [7.781]}), "rates.xlsx")
    X(pd.DataFrame({"Account": ["Sales", "Rent"], "Type": ["Revenue", "Cost"], "Budget": [100000, 20000],
                    "Actual": [85000, 26000]}), "bva.xlsx")
    X(pd.DataFrame({"Employee": ["Amy", "Amy"], "Date": ["2026-12-05", "2026-12-05"], "Category": ["Meal", "Meal"],
                    "Amount": [200, 650], "Receipt No": ["R1", "R1"]}), "claims.xlsx")
    X(pd.DataFrame({"Date": ["2026-12-02", "2026-12-05", "2026-12-30"], "Description": ["Rcpt", "CHQ 123", "Rcpt 2"],
                    "Ref": ["", "123", ""], "Amount": [5000, -2500.5, 3000]}), "book.xlsx")
    X(pd.DataFrame({"Date": ["2026-12-03", "2026-12-07", "2026-12-20"], "Description": ["FPS", "CHQ", "CHARGE"],
                    "Ref": ["", "123", ""], "Amount": [5000, -2500.5, -50]}), "bank.xlsx")
    X(pd.DataFrame({"Account": ["1000", "2000", "4000", "5000"], "Name": ["Bank", "AP", "Sales", "Rent"],
                    "Balance": [50000, -10000, -100000, 60000]}), "tb.xlsx")
    X(pd.DataFrame({"Account": ["1000", "2000", "4000-4999", "5000"], "Statement": ["BS", "BS", "PL", "PL"],
                    "Line": ["Cash", "Payables", "Revenue", "Rent"], "Order": [1, 2, 1, 2]}), "map.xlsx")
    rng = np.random.default_rng(1)
    n = 120
    gl = pd.DataFrame({"Date": pd.date_range("2026-01-01", periods=n, freq="3D"), "Department": rng.choice(["HR", "IT"], n),
                       "Account": rng.choice(["Rent", "Wages"], n), "Amount": rng.integers(100, 999, n).astype(float),
                       "Type": rng.choice(["Revenue", "Cost"], n)})
    X(gl, "gl.xlsx")
    with pd.ExcelWriter(w / "branches.xlsx") as xw:
        gl.head(5).to_excel(xw, sheet_name="HK", index=False)
        gl.tail(5).to_excel(xw, sheet_name="KLN", index=False)
    X(pd.DataFrame({"Invoice": ["I1", "I2"], "Amount": [100, 200]}), "v1.xlsx")
    X(pd.DataFrame({"Invoice": ["I1", "I3"], "Amount": [150, 50]}), "v2.xlsx")
    X(pd.DataFrame({"Amount": ["1,234.50", "(20.00)"], "Name": ["\uff21\uff22\uff23\u00a0 Ltd", "x"]}), "messy.xlsx")
    X(pd.DataFrame({"Payer": ["ABC Co., Ltd", "Nobody"]}), "payers.xlsx")
    X(pd.DataFrame({"Vendor Name": ["ABC Limited", "XYZ Ltd"]}), "vm.xlsx")
    (w / "errs").mkdir(exist_ok=True)
    from openpyxl import Workbook
    wb = Workbook()
    wb.active["A1"] = "=#REF!+1"
    wb.save(w / "errs" / "e1.xlsx")
    (w / "scans").mkdir(exist_ok=True)
    (w / "scans" / "IMG_001.pdf").write_bytes(b"%PDF")

    d = Document()
    p = d.add_paragraph("Dear ")
    p.add_run("{{Con").bold = True
    p.add_run("tact}}, HK${{Balance}} for {{Company}}.")
    d.save(w / "tpl.docx")
    X(pd.DataFrame({"Company": ["ABC Ltd"], "Contact": ["Mr Chan"], "Balance": [1234.5]}), "cust.xlsx")
    X(pd.DataFrame({"Doc No": ["INV1", "INV1"], "Date": ["2026-12-01"] * 2, "Customer": ["ABC"] * 2, "Address": ["HK"] * 2,
                    "Description": ["Audit", "Tax"], "Qty": [1, 1], "Unit Price": [25000, 3500]}), "orders.xlsx")
    (w / "docs").mkdir(exist_ok=True)
    for i in (1, 2):
        d = Document()
        d.add_heading(f"Part {i}", 1)
        d.add_paragraph("This Agreement is dated 1 March 2026 between ABC Limited (the \"Customer\") and XYZ Limited "
                        "(the \"Supplier\"). Fee HK$1,200,000 for FY2025. It shall renew unless 90 days' notice is given.")
        d.add_paragraph("Action: Prepare bank rec (Owner: Peter) due 15/12/2026")
        t = d.add_table(rows=2, cols=2)
        t.cell(0, 0).text, t.cell(0, 1).text, t.cell(1, 0).text, t.cell(1, 1).text = "Item", "Amount", "Sales", "(1,234.50)"
        d.save(w / "docs" / f"0{i}_doc.docx")
    d = Document()
    d.add_paragraph("Revenue {{Revenue}} for {{Period}}")
    d.add_paragraph("{{TABLE:PL}}")
    d.save(w / "rpt_tpl.docx")
    with pd.ExcelWriter(w / "kpi.xlsx") as xw:
        pd.DataFrame({"Name": ["Revenue"], "Value": [1234567.8]}).to_excel(xw, sheet_name="KPI", index=False)
        pd.DataFrame({"Line": ["Revenue"], "Dec": [100000]}).to_excel(xw, sheet_name="PL", index=False)
    X(pd.DataFrame({"Type": ["AR", "Bank"], "Party": ["ABC Ltd", "Bank A"], "Balance": [12345.67, 100000]}), "conf.xlsx")

    (w / "data_in").mkdir(exist_ok=True)
    shutil.copy(w / "gl.xlsx", w / "data_in" / "gl.xlsx")
    pd.DataFrame({"Code": ["001", "002"], "Amt": ["1,000", "x"]}).to_csv(w / "data_in" / "vend.csv", index=False)
    (w / "q.sql").write_text("-- sheet: By dept\nSELECT department, SUM(amount) AS total FROM gl GROUP BY department;\n", encoding="utf-8")
    X(pd.DataFrame({"Date": ["2026-09-30", "2026-10-31", "2026-11-30"], "Party": ["A", "A", "B"], "Ref": ["I1", "I1", "I2"],
                    "Amount": [100, 100, 500]}), "suspense.xlsx")
    pd.DataFrame({"Vendor Code": ["V1", "V2"], "Name": ["A", "B"]}).to_csv(w / "vend_v1.csv", index=False)
    pd.DataFrame({"Vendor Code": ["V1", "V3"], "Name": ["A2", "C"]}).to_csv(w / "vend_v2.csv", index=False)
    pd.DataFrame({"Account": [f"{i % 9:04d}" for i in range(3000)], "Amount": ["1,000.50"] * 3000}).to_csv(w / "big.csv", index=False)
    X(pd.DataFrame({"account": ["1000", "2000"], "name": ["Bank", "AP"]}), "accounts.xlsx")
    X(pd.DataFrame({"acct": ["1000", "9999"], "amount": [1, 2]}), "gl_lines.xlsx")

    from PIL import Image
    Image.effect_noise((2400, 1600), 60).convert("RGB").save(w / "photo.jpg", quality=95)
    Image.open(w / "photo.jpg").save(w / "pic.pdf", "PDF", quality=95)
    (w / "pdfs").mkdir(exist_ok=True)
    for i in (1, 2):
        shutil.copy(w / "pic.pdf", w / "pdfs" / f"{i}.pdf")

    if HAS_REPORTLAB:
        from reportlab.pdfgen import canvas
        c = canvas.Canvas(str(w / "stmt.pdf"))
        y = 800
        for line in [("01 Dec 2026", "B/F BALANCE", "", "10,000.00"), ("03 Dec 2026", "FPS FROM ABC", "5,000.00", "15,000.00"),
                     ("05 Dec 2026", "CHQ 000123", "2,500.50", "12,499.50")]:
            c.drawString(40, y, line[0]); c.drawString(120, y, line[1]); c.drawRightString(400, y, line[2]); c.drawRightString(520, y, line[3])
            y -= 18
        c.save()

    site = w / "site"
    (site / "files").mkdir(parents=True, exist_ok=True)
    (site / "index.html").write_text(
        "<html><body><table><tr><th>Currency</th><th>Buying</th><th>Selling</th></tr>"
        "<tr><td>US Dollar (USD)</td><td>7.765</td><td>7.812</td></tr></table>"
        "<li>15/12/2026 <a href='files/a1.pdf'>Profits tax notice</a></li><li><a href='nope.html'>x</a></li>"
        "<span id='price'>HK$1,299.00</span></body></html>", encoding="utf-8")
    (site / "files" / "a1.pdf").write_bytes(b"%PDF-1.4")
    (site / "rss.xml").write_text(
        "<?xml version='1.0'?><rss version='2.0'><channel><item><title>Profits tax news</title>"
        f"<link>http://127.0.0.1:{PORT}/n1</link><pubDate>{dt.datetime.now(dt.timezone.utc):%a, %d %b %Y %H:%M:%S +0000}</pubDate>"
        "</item></channel></rss>", encoding="utf-8")
    (site / "api.json").write_text('{"result":{"records":[{"ccy":"USD","rate":{"buy":7.76}}]}}', encoding="utf-8")
    (site / "px_0005.HK.csv").write_text("Date,Close\n2026-01-02,100\n2026-12-18,121.5\n", encoding="utf-8")
    (w / "watchlist.csv").write_text(f"Item,URL,Selector\nThing,http://127.0.0.1:{PORT}/index.html,#price\n", encoding="utf-8")


def tests():
    A, E, W, S, R = "accounting", "excel", "word", "sqlite", "scraping"
    B = f"http://127.0.0.1:{PORT}"
    return [
        (A, "ic_recon.py", "--a CoA.xlsx --b CoB.xlsx", "IC_Diff.xlsx"),
        (A, "aging_report.py", "--input open_ar.xlsx --as-at 2026-12-31", "AR_Aging_20261231.xlsx"),
        (A, "mpf_check.py", "--input payroll.xlsx --month 2026-12", "MPF_Check_202612.xlsx"),
        (A, "hk_profits_tax.py", "3500000", None),
        (A, "rename_receipts.py", "--folder scans --make-template", "scans/rename_map.xlsx"),
        (A, "duplicate_invoices.py", "--input ap.xlsx", "Duplicate_Invoices.xlsx"),
        (A, "deadline_reminder.py", "--make-sample --file dl.csv", "dl.csv"),
        (A, "bank_statement_pdf_to_excel.py", "--pdf stmt.pdf --year 2026", "stmt.xlsx"),
        (A, "accrual_reversal_tracker.py", "--input accruals.xlsx --as-at 2026-12-31", "Accrual_Reversal_Check.xlsx"),
        (A, "prepayment_schedule.py", "--input prepay.xlsx", "Prepayment_Schedule.xlsx"),
        (A, "je_balance_check.py", "--input je.xlsx", "JE_Balance_Check.xlsx"),
        (A, "fx_revaluation.py", "--balances fx_bal.xlsx --rates rates.xlsx", "FX_Revaluation.xlsx"),
        (A, "budget_vs_actual.py", "--input bva.xlsx", "Budget_vs_Actual.xlsx"),
        (A, "expense_claim_check.py", "--input claims.xlsx", "Expense_Claim_Check.xlsx"),
        (A, "bank_reconciliation.py", "--book book.xlsx --bank bank.xlsx --book-balance 15499.5 --bank-balance 12449.5", "Bank_Reconciliation.xlsx"),
        (A, "tb_to_financials.py", "--tb tb.xlsx --map map.xlsx", "Financials_from_TB.xlsx"),
        (A, "pdf_merge.py", "--folder pdfs --out merged.pdf", "merged.pdf"),
        (A, "pdf_extract_pages.py", "--pdf merged.pdf --pages 2", "merged_pages.pdf"),
        (A, "pdf_rotate.py", "--pdf merged.pdf --pages 1", "merged_rotated.pdf"),
        (A, "pdf_stamp.py", "--pdf merged.pdf --text DRAFT --page-numbers", "merged_stamped.pdf"),
        (A, "images_to_pdf.py", "--files photo.jpg", "Images.pdf"),
        (A, "pdf_to_images.py", "--pdf merged.pdf --dpi 72", "merged_images/merged_p001.png"),
        (A, "pdf_to_excel.py", "--pdf merged_stamped.pdf", "merged_stamped.xlsx"),
        (A, "pdf_password.py", "--pdf merged.pdf --password Test-1234", "merged_locked.pdf"),
        (A, "pdf_compress.py", "--pdf pic.pdf", "pic_small.pdf"),
        (A, "pdf_compare.py", "--old merged_stamped.pdf --new merged_stamped.pdf", None),
        (A, "pdf_info.py", "--folder pdfs", "pdfs/PDF_List.xlsx"),
        (E, "split_by_column.py", "--input gl.xlsx --by Department --out-dir split", "split/_split_summary.csv"),
        (E, "merge_sheets.py", "--input branches.xlsx --out merged.xlsx", "merged.xlsx"),
        (E, "format_accounting.py", "--input gl.xlsx", "gl_formatted.xlsx"),
        (E, "compare_workbooks.py", "--old v1.xlsx --new v2.xlsx --key Invoice", "Compare_Result.xlsx"),
        (E, "clean_text_numbers.py", "--input messy.xlsx --num-cols Amount", "messy_clean.xlsx"),
        (E, "fuzzy_match_names.py", "--left payers.xlsx --left-col Payer --right vm.xlsx --right-col \"Vendor Name\"", "Fuzzy_Match.xlsx"),
        (E, "excel_to_csv_parquet.py", "--input gl.xlsx --format csv --out-dir light", "light/gl__Sheet1.csv"),
        (E, "pivot_summary.py", "--input gl.xlsx --rows Department,Account", "Pivot_Summary.xlsx"),
        (E, "scan_formula_errors.py", "--folder errs", "Formula_Errors.xlsx"),
        (E, "monthly_trend_chart.py", "--input gl.xlsx --from-transactions --cat-col Type", "gl_charts.xlsx"),
        (W, "mail_merge_letters.py", "--template tpl.docx --data cust.xlsx --name-col Company", "letters/merge_log.csv"),
        (W, "invoice_receipt_generator.py", "--input orders.xlsx", "invoices/INV1_ABC.docx"),
        (W, "word_tables_to_excel.py", "--folder docs --one-workbook --out word_tables.xlsx", "word_tables.xlsx"),
        (W, "merge_word_docs.py", "--folder docs --out merged.docx", "merged.docx"),
        (W, "word_batch_replace.py", "--folder docs --pair \"2025=>2026\"", "docs/replaced/replace_log.csv"),
        (W, "contract_terms_extractor.py", "--folder docs", "Contract_Register.xlsx"),
        (W, "meeting_action_items.py", "--folder docs --md", "Action_Items.xlsx"),
        (W, "monthly_report_filler.py", "--template rpt_tpl.docx --data kpi.xlsx --period \"December 2026\"", "Report_December_2026.docx"),
        (W, "word_doc_stats.py", "--folder docs", "Doc_Stats.xlsx"),
        (W, "audit_confirmations.py", "--input conf.xlsx --company \"ABC Ltd\" --auditor \"XYZ CPA\" --as-at 2026-12-31", "confirmations/Confirmation_Control.xlsx"),
        (S, "excel_to_sqlite.py", "--folder data_in --db test.db", "test.db"),
        (S, "sqlite_query_to_excel.py", "--db test.db --sql-file q.sql --out q.xlsx", "q.xlsx"),
        (S, "sqlite_backup.py", "--db test.db --backup-dir bk", None),
        (S, "cross_month_recon.py", "--input suspense.xlsx", "Cross_Month_Recon.xlsx"),
        (S, "data_quality_audit.py", "--input data_in/vend.csv", "Data_Quality.xlsx"),
        (S, "erp_upsert_sync.py", "--db m.db --table vendors --key \"Vendor Code\" --input vend_v1.csv", "m.db"),
        (S, "erp_upsert_sync.py", "--db m.db --table vendors --key \"Vendor Code\" --input vend_v2.csv --mark-deleted", "m.db"),
        (S, "schema_to_markdown.py", "--db test.db", "test_schema.md"),
        (S, "big_csv_to_sqlite.py", "--csv big.csv --db big.db --table gl --numeric Amount --index Account --replace", "big.db"),
        (S, "orphan_check.py", "--master accounts.xlsx --master-key account --detail gl_lines.xlsx --detail-key acct", "Orphan_Check.xlsx"),
        (S, "ledger_cli.py", "--db led.db add --type income --category Fees --amount 100", "led.db"),
        (R, "fx_rates_scraper.py", f"--url {B}/index.html --match USD --ccy-col Currency --rate-cols Buying,Selling", "fx_history.xlsx"),
        (R, "gov_notice_monitor.py", f"--source {B}/rss.xml --source {B}/index.html", "seen_items.json"),
        (R, "announcement_pdf_links.py", f"--url {B}/index.html", "announcements.xlsx"),
        (R, "stock_price_history.py", f"--symbols 0005.HK --price-url {B}/px_{{symbol}}.csv --since 2026-01-01 --pause 0", "stock_prices.xlsx"),
        (R, "price_change_tracker.py", "--watchlist watchlist.csv --pause 0", "price_history.csv"),
        (R, "html_table_to_excel.py", f"--url {B}/index.html", "web_tables.xlsx"),
        (R, "web_attachment_downloader.py", f"--url {B}/index.html --types pdf --pause 0", "downloads/a1.pdf"),
        (R, "rss_digest.py", f"--feed {B}/rss.xml --hours 48", None),
        (R, "broken_link_checker.py", f"--url {B}/index.html", "link_report.xlsx"),
        (R, "api_json_to_table.py", f"--url {B}/api.json --records result.records --out api.csv", "api.csv"),
    ]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--keep", action="store_true")
    a = ap.parse_args()
    w = Path(tempfile.mkdtemp(prefix="acc_auto_test_"))
    print(f"Working folder: {w}")
    make_samples(w)
    class Quiet(http.server.SimpleHTTPRequestHandler):
        def log_message(self, *args):
            pass

    handler = functools.partial(Quiet, directory=str(w / "site"))
    srv = http.server.ThreadingHTTPServer(("127.0.0.1", PORT), handler)
    threading.Thread(target=srv.serve_forever, daemon=True).start()

    import shlex
    ok = 0
    results = tests()
    if not HAS_REPORTLAB:
        results = [r for r in results if r[1] != "bank_statement_pdf_to_excel.py"]
        print("SKIP  bank_statement_pdf_to_excel.py  (pip install reportlab to test it)")
    for folder, script, args, expect in results:
        cmd = [sys.executable, str(SCRIPTS[script])] + shlex.split(args)
        p = subprocess.run(cmd, cwd=w, capture_output=True, text=True, encoding="utf-8",
                           errors="replace", env={**os.environ, "PYTHONIOENCODING": "utf-8"}, timeout=300)
        good = p.returncode == 0 and (expect is None or (w / expect).exists())
        ok += good
        reason = "" if good else (p.stderr.strip().splitlines() or ["expected output missing: " + str(expect)])[-1]
        print(f"{'PASS' if good else 'FAIL'}  {folder}/{script}  {reason}")
    srv.shutdown()
    print(f"\n{ok} / {len(results)} runs passed.")
    if a.keep:
        print(f"Outputs kept in {w}")
    else:
        shutil.rmtree(w, ignore_errors=True)
    sys.exit(0 if ok == len(results) else 1)


if __name__ == "__main__":
    main()