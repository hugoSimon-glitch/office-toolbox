#!/usr/bin/env python3
"""Word 薪資單 Payslip 批量個人化生成 (covers py2_doc_10)

Input : --payroll Excel/CSV, one row per employee. Required columns:
          Employee ID, Name, Basic Salary
        Optional columns (shown when present and not zero):
          Position, Department, Pay Period, Pay Date, Bank Account (only the
          last 4 digits are printed), Allowance, Overtime, Commission, Bonus,
          Other Earnings, Employee MPF, Leave Deduction, Other Deductions,
          Employer MPF (shown for information), Annual Leave Balance
        Any other column whose name starts with "+ " is added as an earning
        and "- " as a deduction, e.g. "+ Travel Allowance", "- Advance Repaid".
        Net Pay = earnings - deductions, rounded to 2 decimals. If the file has
        its own "Net Pay" column, the two are compared and differences listed.
Output: one .docx per employee in --out-dir (default "payslips"), named
        <Pay Period>_<Employee ID>_<Name>.docx, plus payslip_check.csv.
        Each payslip has the company name, "PRIVATE AND CONFIDENTIAL", the
        employee details, an earnings / deductions table and net pay.
        About passwords: python-docx cannot encrypt a Word file. To protect the
        files, use Word's File > Info > Protect Document > Encrypt with Password,
        or send them through your company's secure channel.

Example
    python payslip_generator.py --payroll payroll_2026_12.xlsx --company "ABC Limited" --period "December 2026"
    python payslip_generator.py --payroll payroll.csv --company "ABC Limited" --only E003,E007

Dependencies: python-docx, pandas (openpyxl to read Excel)
"""
import argparse
import csv
import re
from pathlib import Path

import pandas as pd
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Pt

EARN = ["Basic Salary", "Allowance", "Overtime", "Commission", "Bonus", "Other Earnings"]
DEDUCT = ["Employee MPF", "Leave Deduction", "Other Deductions"]


def num(v):
    x = pd.to_numeric(str(v).replace(",", ""), errors="coerce") if pd.notna(v) else 0
    return 0.0 if pd.isna(x) else float(x)


def text(v):
    return "" if pd.isna(v) else str(v)


def money_row(t, label, amount, bold=False):
    c = t.add_row().cells
    c[0].text, c[1].text = label, f"{amount:,.2f}"
    c[1].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
    if bold:
        for cell in c:
            for r in cell.paragraphs[0].runs:
                r.bold = True


def main():
    ap = argparse.ArgumentParser(description="Generate one Word payslip per employee")
    ap.add_argument("--payroll", required=True)
    ap.add_argument("--company", required=True)
    ap.add_argument("--period", help="shown when the file has no Pay Period column")
    ap.add_argument("--only", help="comma list of Employee IDs")
    ap.add_argument("--out-dir", default="payslips")
    a = ap.parse_args()
    p = Path(a.payroll)
    df = pd.read_csv(p, encoding="utf-8-sig") if p.suffix.lower() == ".csv" else pd.read_excel(p)
    df.columns = [str(c).strip() for c in df.columns]
    for need in ("Employee ID", "Name", "Basic Salary"):
        if need not in df:
            raise SystemExit(f"column '{need}' missing")
    if a.only:
        keep = {x.strip() for x in a.only.split(",")}
        df = df[df["Employee ID"].astype(str).isin(keep)]
    extra_e = [c for c in df.columns if c.startswith("+ ")]
    extra_d = [c for c in df.columns if c.startswith("- ")]
    out = Path(a.out_dir)
    out.mkdir(parents=True, exist_ok=True)
    checks = []
    for _, r in df.iterrows():
        period = text(r.get("Pay Period")) or a.period or ""
        earnings = [(c, num(r[c])) for c in EARN + extra_e if c in df and num(r[c])]
        deductions = [(c, num(r[c])) for c in DEDUCT + extra_d if c in df and num(r[c])]
        te = round(sum(v for _, v in earnings), 2)
        td = round(sum(v for _, v in deductions), 2)
        net = round(te - td, 2)
        doc = Document()
        st = doc.styles["Normal"]
        st.font.size = Pt(10)
        st.element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "Microsoft JhengHei")
        h = doc.add_paragraph()
        h.alignment = WD_ALIGN_PARAGRAPH.CENTER
        hr = h.add_run(a.company)
        hr.bold, hr.font.size = True, Pt(14)
        s = doc.add_paragraph()
        s.alignment = WD_ALIGN_PARAGRAPH.CENTER
        s.add_run(f"PAYSLIP  {period}\n").bold = True
        s.add_run("PRIVATE AND CONFIDENTIAL").font.size = Pt(8)
        info = doc.add_table(rows=0, cols=4)
        info.style = "Table Grid"
        acct = re.sub(r"\D", "", text(r.get("Bank Account")))
        fields = [("Employee ID", text(r["Employee ID"])), ("Name", text(r["Name"])),
                  ("Position", text(r.get("Position"))), ("Department", text(r.get("Department"))),
                  ("Pay Date", text(r.get("Pay Date"))[:10]), ("Bank Account", f"****{acct[-4:]}" if acct else "")]
        for i in range(0, len(fields), 2):
            c = info.add_row().cells
            for j, (k, v) in enumerate(fields[i:i + 2]):
                c[j * 2].text, c[j * 2 + 1].text = k, v
                c[j * 2].paragraphs[0].runs[0].bold = True
        doc.add_paragraph()
        t = doc.add_table(rows=1, cols=2)
        t.style = "Table Grid"
        t.rows[0].cells[0].text, t.rows[0].cells[1].text = "Earnings", "HKD"
        for lab, v in earnings:
            money_row(t, lab.lstrip("+ "), v)
        money_row(t, "Total earnings", te, True)
        doc.add_paragraph()
        t2 = doc.add_table(rows=1, cols=2)
        t2.style = "Table Grid"
        t2.rows[0].cells[0].text, t2.rows[0].cells[1].text = "Deductions", "HKD"
        for lab, v in deductions:
            money_row(t2, lab.lstrip("- "), v)
        money_row(t2, "Total deductions", td, True)
        doc.add_paragraph()
        n = doc.add_paragraph()
        nr = n.add_run(f"NET PAY: HKD {net:,.2f}")
        nr.bold, nr.font.size = True, Pt(12)
        notes = []
        if "Employer MPF" in df and num(r["Employer MPF"]):
            notes.append(f"Employer MPF contribution (for information): HKD {num(r['Employer MPF']):,.2f}")
        if "Annual Leave Balance" in df and pd.notna(r.get("Annual Leave Balance")):
            notes.append(f"Annual leave balance: {r['Annual Leave Balance']} day(s)")
        for x in notes:
            doc.add_paragraph(x).runs[0].font.size = Pt(9)
        doc.add_paragraph("This is a computer-generated payslip. Please report any discrepancy to HR within 7 days.").runs[0].font.size = Pt(8)
        safe = re.sub(r'[\\/:*?"<>|\s]+', "_", f"{period}_{r['Employee ID']}_{r['Name']}").strip("_")
        doc.save(out / f"{safe}.docx")
        row = {"Employee ID": r["Employee ID"], "Name": r["Name"], "Earnings": te, "Deductions": td, "Net Pay": net, "File": f"{safe}.docx"}
        if "Net Pay" in df:
            given = num(r["Net Pay"])
            row.update({"Net Pay in File": given, "Difference": round(net - given, 2)})
        checks.append(row)
    with open(out / "payslip_check.csv", "w", newline="", encoding="utf-8-sig") as fh:
        w = csv.DictWriter(fh, fieldnames=list(checks[0].keys()) if checks else ["Employee ID"])
        w.writeheader()
        w.writerows(checks)
    diff = [c for c in checks if c.get("Difference")]
    print(f"{len(checks)} payslip(s), total net {sum(c['Net Pay'] for c in checks):,.2f}, {len(diff)} net pay difference(s) -> {out}")


if __name__ == "__main__":
    main()
