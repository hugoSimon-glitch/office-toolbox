#!/usr/bin/env python3
"""Batch audit confirmation letters (AR / AP / bank) as Word files (covers py_doc_10).

Input : Excel/CSV list, one row per confirmation:
          Type      AR | AP | Bank
          Party     customer / supplier / bank name
          Address   (optional, multi-line ok)
          Attn      (optional) contact person
          Balance   amount per our books (AR: due from party, AP: due to party)
          Currency  (optional, default HKD)
          Ref       (optional) our reference / account number shown on the letter
        Plus --company, --auditor, --auditor-address and --as-at.
Templates: built-in standard wording per type (edit TEXT below), or your own
           .docx with {{Party}}, {{Balance}}, {{AsAt}}, {{Auditor}} ...
           placeholders via --template (one template for all types or
           --template-ar / --template-ap / --template-bank).
Output: <out-dir>/<Type>_<NN>_<Party>.docx and a control list
        Confirmation_Control.xlsx (sent date / received / agreed columns
        left blank for you). Letters are NOT e-mailed; signatures stay
        blank for the authorised signatory.

Example
    python audit_confirmations.py --input confirm_list.xlsx --company "ABC Limited" \
        --auditor "XYZ CPA Limited" --auditor-address "Room 1, Central, Hong Kong" --as-at 2026-12-31

Dependencies: python-docx, pandas
"""
import argparse
import re
from datetime import date
from pathlib import Path

import pandas as pd
from docx import Document
from docx.shared import Pt

TEXT = {
    "AR": ("Confirmation of balance - amount due from you",
           "Our auditors, {Auditor}, are auditing our financial statements. Please confirm directly to them "
           "whether the balance due from you to us as at {AsAt}, as shown in our records, of {Currency} {Balance} "
           "agrees with your records. If it does not agree, please give details of the difference."),
    "AP": ("Confirmation of balance - amount due to you",
           "Our auditors, {Auditor}, are auditing our financial statements. Please confirm directly to them "
           "the balance due from us to you as at {AsAt}. Our records show {Currency} {Balance}. Please attach a "
           "statement of account if the balance does not agree."),
    "Bank": ("Request for bank confirmation",
             "Our auditors, {Auditor}, are auditing our financial statements for the period ended {AsAt}. "
             "Please provide directly to them the information requested in the standard bank confirmation form "
             "for all accounts and facilities held in our name{RefText}. Our records show a balance of {Currency} {Balance}."),
}
REPLY = ("To: {Auditor}\n{AuditorAddress}\n\nWe confirm that the balance as at {AsAt} of {Currency} {Balance} "
         "[ ] agrees with our records   [ ] does not agree (details attached).\n\n"
         "Signature and company chop: ______________________   Name / title: ______________   Date: ________")


def replace_in_paragraph(p, mapping):
    for old, new in mapping.items():
        start = 0
        while True:
            full = "".join(r.text for r in p.runs)
            idx = full.find(old, start)
            if idx < 0:
                break
            pos, s_run, e_run = 0, None, None
            for i, r in enumerate(p.runs):
                ln = len(r.text)
                if s_run is None and idx < pos + ln:
                    s_run, s_off = i, idx - pos
                if s_run is not None and idx + len(old) <= pos + ln:
                    e_run, e_off = i, idx + len(old) - pos
                    break
                pos += ln
            if s_run is None or e_run is None:
                break
            runs = p.runs
            if s_run == e_run:
                runs[s_run].text = runs[s_run].text[:s_off] + new + runs[s_run].text[e_off:]
            else:
                runs[s_run].text = runs[s_run].text[:s_off] + new
                for k in range(s_run + 1, e_run):
                    runs[k].text = ""
                runs[e_run].text = runs[e_run].text[e_off:]
            start = idx + len(new)


def iter_paragraphs(container):
    for p in container.paragraphs:
        yield p
    for t in container.tables:
        for row in t.rows:
            for cell in row.cells:
                yield from iter_paragraphs(cell)


def builtin_letter(v, company):
    d = Document()
    d.styles["Normal"].font.name = "Arial"
    d.styles["Normal"].font.size = Pt(10)
    head = d.add_paragraph()
    head.add_run(company).bold = True
    d.add_paragraph(date.today().strftime("%d %B %Y"))
    d.add_paragraph(f"{v['Party']}\n{v['Address']}".strip())
    if v["Attn"]:
        d.add_paragraph(f"Attn: {v['Attn']}")
    title, body = TEXT[v["Type"]]
    t = d.add_paragraph()
    t.add_run(title).bold = True
    if v["Ref"]:
        d.add_paragraph(f"Our ref / account: {v['Ref']}")
    d.add_paragraph("Dear Sirs,")
    d.add_paragraph(body.format(**v))
    d.add_paragraph("This request is for audit purposes only and is not a request for payment. "
                    f"Please send your reply directly to {v['Auditor']}, {v['AuditorAddress']}.")
    d.add_paragraph("Yours faithfully,\n\n\n______________________\nAuthorised signatory\n" + company)
    d.add_paragraph("-" * 90)
    d.add_paragraph(REPLY.format(**v))
    return d


def main():
    ap = argparse.ArgumentParser(description="Audit confirmation letters")
    ap.add_argument("--input", required=True)
    ap.add_argument("--company", required=True)
    ap.add_argument("--auditor", required=True)
    ap.add_argument("--auditor-address", default="")
    ap.add_argument("--as-at", required=True, help="yyyy-mm-dd")
    ap.add_argument("--template")
    ap.add_argument("--template-ar")
    ap.add_argument("--template-ap")
    ap.add_argument("--template-bank")
    ap.add_argument("--out-dir", default="confirmations")
    a = ap.parse_args()

    p = Path(a.input)
    df = pd.read_csv(p) if p.suffix.lower() == ".csv" else pd.read_excel(p)
    df.columns = [str(c).strip() for c in df.columns]
    for c in ("Type", "Party", "Balance"):
        if c not in df.columns:
            raise SystemExit(f"Column '{c}' is required. Columns are: {list(df.columns)}")
    out = Path(a.out_dir)
    out.mkdir(parents=True, exist_ok=True)
    as_at = pd.Timestamp(a.as_at).strftime("%d %B %Y")
    control = []
    for n, (_, r) in enumerate(df.iterrows(), start=1):
        typ = {"AR": "AR", "AP": "AP", "BANK": "Bank"}.get(str(r["Type"]).strip().upper())
        if not typ:
            print(f"Row {n + 1}: unknown Type '{r['Type']}' - skipped")
            continue
        bal = pd.to_numeric(r["Balance"], errors="coerce")
        get = lambda c: "" if c not in df.columns or pd.isna(r[c]) else str(r[c]).strip()
        v = {"Type": typ, "Party": get("Party"), "Address": get("Address"), "Attn": get("Attn"),
             "Balance": f"{bal:,.2f}" if pd.notna(bal) else "", "Currency": get("Currency") or "HKD",
             "Ref": get("Ref").removesuffix(".0"), "AsAt": as_at, "Auditor": a.auditor,
             "AuditorAddress": a.auditor_address, "Company": a.company}
        v["RefText"] = f" (including account {v['Ref']})" if v["Ref"] and typ == "Bank" else ""
        tpl = {"AR": a.template_ar, "AP": a.template_ap, "Bank": a.template_bank}[typ] or a.template
        if tpl:
            d = Document(tpl)
            mapping = {"{{" + k + "}}": str(val) for k, val in v.items()}
            for para in iter_paragraphs(d):
                if "{{" in para.text:
                    replace_in_paragraph(para, mapping)
        else:
            d = builtin_letter(v, a.company)
        name = re.sub(r'[\\/:*?"<>|\r\n]+', "_", f"{typ}_{n:02d}_{v['Party']}")[:80]
        d.save(out / f"{name}.docx")
        control.append({"No.": n, "Type": typ, "Party": v["Party"], "Balance per books": bal, "Currency": v["Currency"],
                        "File": f"{name}.docx", "Sent date": None, "Reply received": None,
                        "Balance confirmed": None, "Difference": None, "Follow-up": None})
    pd.DataFrame(control).to_excel(out / "Confirmation_Control.xlsx", index=False)
    print(f"{len(control)} letter(s) + Confirmation_Control.xlsx saved in {out}")


if __name__ == "__main__":
    main()
