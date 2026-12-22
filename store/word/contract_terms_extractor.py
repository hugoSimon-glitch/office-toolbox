#!/usr/bin/env python3
"""Pull key terms out of Word contracts into one Excel register (covers py_doc_06).

For each .docx in a folder the script looks for (regular expressions - a
starting point, always review the "Context" column):
  * Parties          "between X ... and Y", "This Agreement is made ... by X"
                     and Chinese "甲方：X", "乙方：Y"
  * Contract date    "dated 1 January 2026", "made on ..."
  * Start / end      "commencing on / from ...", "expire(s) on ...",
                     "until ...", "for a term of N years/months"
  * Renewal          sentences with renew / renewal / auto-renew / extension
                     and notice periods ("N days' notice")
  * Amounts          HK$ / HKD / US$ / USD / RMB / $ amounts (largest listed first)
  * Governing law    "governed by the laws of ..."
Dates are read in day-first order (HK style): 01/02/2026 = 1 Feb 2026.
Output: Contract_Register.xlsx: one row per file (summary) + "Details"
        sheet with every hit and the sentence it came from.

Example
    python contract_terms_extractor.py --folder contracts

Dependencies: python-docx, re, pandas
"""
import argparse
import re
from pathlib import Path

import pandas as pd
from docx import Document

MONTHS = r"(?:Jan(?:uary)?|Feb(?:ruary)?|Mar(?:ch)?|Apr(?:il)?|May|Jun(?:e)?|Jul(?:y)?|Aug(?:ust)?|Sep(?:t(?:ember)?)?|Oct(?:ober)?|Nov(?:ember)?|Dec(?:ember)?)"
DATE = rf"(?:\d{{1,2}}(?:st|nd|rd|th)?\s+{MONTHS},?\s+\d{{4}}|{MONTHS}\s+\d{{1,2}}(?:st|nd|rd|th)?,?\s+\d{{4}}|\d{{1,2}}/\d{{1,2}}/\d{{4}}|\d{{4}}-\d{{2}}-\d{{2}}|\d{{4}}年\d{{1,2}}月\d{{1,2}}日)"
PATTERNS = {
    "Party": [r"between\s+(.{3,120}?)\s*(?:\(|,)?\s*(?:of|whose|a company|incorporated|\(the|and\s)",
              r"\band\s+(.{3,120}?)\s*\((?:the\s+)?[\"“]?(?:Supplier|Customer|Tenant|Landlord|Company|Client|Service Provider|Contractor|Buyer|Seller)",
              r"甲方[:：]\s*(\S.{1,60}?)(?:\s|$|，|。)", r"乙方[:：]\s*(\S.{1,60}?)(?:\s|$|，|。)"],
    "Contract date": [rf"(?:dated|made on|made this|entered into on|signed on)\s+(?:the\s+)?({DATE})"],
    "Start date": [rf"(?:commenc\w*|effective|start\w*)\s+(?:on|from|date[:\s]+)?\s*(?:the\s+)?({DATE})", rf"(?:由|自)\s*({DATE})\s*起"],
    "End date": [rf"(?:expir\w*|terminat\w*|end\w*|until|up to and including)\s+(?:on\s+)?(?:the\s+)?({DATE})", rf"至\s*({DATE})"],
    "Term": [r"(?:term|period)\s+of\s+((?:\w+\s+)?\(?\d+\)?\s+(?:years?|months?))", r"(\d+\s*(?:年|個月))"],
    "Notice period": [r"(\d+\s*(?:days|months)['’]?\s+(?:prior\s+)?(?:written\s+)?notice)", r"(?:提前)\s*(\d+\s*(?:日|天|個月))"],
    "Amount": [r"((?:HK\$|HKD|US\$|USD|RMB|¥|\$)\s?\d[\d,]*(?:\.\d{1,2})?(?:\s?(?:million|m))?)", r"(?:港幣|人民幣)\s?(\d[\d,]*(?:\.\d{1,2})?)\s*元"],
    "Governing law": [r"governed by (?:and construed in accordance with )?the laws? of\s+(?:the\s+)?([A-Z][\w\s]{2,60}?)(?:\.|,|;|$)"],
}
RENEW_RE = re.compile(r"[^.。]*\b(?:renew\w*|extension|extend\w*|續約|續期)\b[^.。]*[.。]?", re.I)


def doc_text(path):
    d = Document(path)
    parts = [p.text for p in d.paragraphs]
    for t in d.tables:
        for row in t.rows:
            parts.append(" | ".join(c.text for c in row.cells))
    return "\n".join(x for x in parts if x.strip())


def amount_value(s):
    v = re.sub(r"[^\d.]", "", s)
    try:
        x = float(v)
    except ValueError:
        return 0
    return x * 1_000_000 if re.search(r"million|\dm\b", s, re.I) else x


def context(text, start, end, width=90):
    a, b = max(0, start - width), min(len(text), end + width)
    return re.sub(r"\s+", " ", text[a:b]).strip()


def main():
    ap = argparse.ArgumentParser(description="Contract key-term extraction")
    ap.add_argument("--folder", required=True)
    ap.add_argument("--out", default="Contract_Register.xlsx")
    a = ap.parse_args()

    files = sorted(p for p in Path(a.folder).glob("*.docx") if not p.name.startswith("~$"))
    summary, details = [], []
    for f in files:
        text = doc_text(f)
        row = {"File": f.name}
        for field, pats in PATTERNS.items():
            hits = []
            for pat in pats:
                for m in re.finditer(pat, text, re.I):
                    val = re.sub(r"\s+", " ", m.group(1)).strip(" ,.;:")
                    if val and val not in [h[0] for h in hits]:
                        hits.append((val, context(text, m.start(), m.end())))
            if field == "Amount":
                hits.sort(key=lambda h: amount_value(h[0]), reverse=True)
            row[field] = "; ".join(h[0] for h in hits[:4])
            for val, ctx in hits:
                details.append({"File": f.name, "Field": field, "Value": val, "Context": ctx})
        ren = [re.sub(r"\s+", " ", m.group(0)).strip() for m in RENEW_RE.finditer(text)]
        row["Renewal clause"] = (ren[0][:250] + ("..." if len(ren[0]) > 250 else "")) if ren else ""
        for r in ren:
            details.append({"File": f.name, "Field": "Renewal clause", "Value": "", "Context": r[:400]})
        summary.append(row)
        print(f"{f.name}: {sum(1 for d in details if d['File'] == f.name)} hit(s)")

    with pd.ExcelWriter(a.out, engine="openpyxl") as xw:
        pd.DataFrame(summary).to_excel(xw, sheet_name="Register", index=False)
        pd.DataFrame(details, columns=["File", "Field", "Value", "Context"]).to_excel(xw, sheet_name="Details", index=False)
    print(f"{len(files)} contract(s) -> {a.out}  (review the Details sheet; patterns can miss unusual wording)")


if __name__ == "__main__":
    main()
