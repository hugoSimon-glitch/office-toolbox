#!/usr/bin/env python3
"""Fuzzy-match company / vendor names between two lists (covers py_xl_06).

Typical use: match bank-statement payer names, or an old vendor list, to
the vendor master when spelling differs ("ABC Co., Ltd" vs "A.B.C. Company
Limited").
Steps
  1. names are normalised: upper case, punctuation removed, common legal
     words removed (LIMITED/LTD/CO/COMPANY/HK/HONG KONG/INC/CORP/PLC/LLC),
     "&" -> AND, full-width -> normal
  2. exact match on the normalised name first
  3. otherwise difflib similarity (0-100) against every master name; the
     best match is taken if score >= --min-score (default 85), and listed
     as "REVIEW" if between --review-score (default 70) and min-score
Input : --left file/column (names to match) and --right file/column (master)
Output: Excel with left name, best master name, score, status
        (EXACT (normalised) / FUZZY / REVIEW / NO MATCH) and the 2nd best candidate.

Example
    python fuzzy_match_names.py --left bank_payers.xlsx --left-col Payer --right vendor_master.xlsx --right-col "Vendor Name"

Dependencies: pandas, difflib (standard library)
"""
import argparse
import re
import unicodedata
from difflib import SequenceMatcher
from pathlib import Path

import pandas as pd

# Only legal-form words are dropped - words like TRADING or SERVICES are kept
# because "ABC Trading" and "ABC Services" can be different companies.
STOP = {"LIMITED", "LTD", "CO", "COMPANY", "CORP", "CORPORATION", "INC", "INCORPORATED",
        "HK", "HONG", "KONG", "HONGKONG", "THE", "PLC", "LLC"}


def read_table(path, sheet=None):
    path = Path(path)
    if path.suffix.lower() in (".csv", ".txt"):
        return pd.read_csv(path, dtype=str)
    return pd.read_excel(path, sheet_name=sheet or 0, dtype=str)


def norm(name, drop_words=True):
    s = unicodedata.normalize("NFKC", str(name or "")).upper().replace("&", " AND ")
    s = re.sub(r"[^\w\u4e00-\u9fff]+", " ", s)
    merged, prev_single = [], False              # "A B C" (from A.B.C.) -> "ABC"
    for w in s.split():
        if len(w) == 1 and prev_single:
            merged[-1] += w
        else:
            merged.append(w)
        prev_single = len(w) == 1
    words = [w for w in merged if not (drop_words and w in STOP)]
    return " ".join(words) if words else s.strip()


def score(a, b):
    return round(SequenceMatcher(None, a, b).ratio() * 100, 1)


def main():
    ap = argparse.ArgumentParser(description="Fuzzy name matching")
    ap.add_argument("--left", required=True)
    ap.add_argument("--left-col", required=True)
    ap.add_argument("--right", required=True)
    ap.add_argument("--right-col", required=True)
    ap.add_argument("--min-score", type=float, default=85)
    ap.add_argument("--review-score", type=float, default=70)
    ap.add_argument("--keep-legal-words", action="store_true", help="do not drop LTD, LIMITED, CO ...")
    ap.add_argument("--out", default="Fuzzy_Match.xlsx")
    a = ap.parse_args()

    left = read_table(a.left)[a.left_col].dropna().astype(str).drop_duplicates().tolist()
    master = read_table(a.right)[a.right_col].dropna().astype(str).drop_duplicates().tolist()
    drop = not a.keep_legal_words
    m_norm = [(m, norm(m, drop)) for m in master]
    exact = {}
    for m, n in m_norm:
        exact.setdefault(n, m)

    rows = []
    for name in left:
        n = norm(name, drop)
        if n in exact:
            rows.append({"Name": name, "Best match": exact[n], "Score": 100.0, "Status": "EXACT (normalised)", "2nd best": "", "2nd score": None})
            continue
        cands = sorted(((score(n, mn), m) for m, mn in m_norm), reverse=True)[:2]
        best = cands[0] if cands else (0, "")
        second = cands[1] if len(cands) > 1 else (None, "")
        status = "FUZZY" if best[0] >= a.min_score else ("REVIEW" if best[0] >= a.review_score else "NO MATCH")
        rows.append({"Name": name, "Best match": best[1] if status != "NO MATCH" else "", "Score": best[0],
                     "Status": status, "2nd best": second[1], "2nd score": second[0]})

    out = pd.DataFrame(rows).sort_values(["Status", "Score"], ascending=[True, False])
    out.to_excel(a.out, index=False)
    print(out["Status"].value_counts().to_string())
    print(f"Saved: {a.out}")


if __name__ == "__main__":
    main()
