#!/usr/bin/env python3
"""客戶主檔 Vendor/Customer Master 模糊去重 (covers py2_db_06)

Input : --db SQLite file (read-only) and --table, or --file Excel/CSV.
        --id-col, --name-col, --phone-col (optional), --threshold similarity
        0-100 (default 88).
        Names are compared after removing case, punctuation and legal-form words
        (Limited, Ltd, Co, Company, Holdings, HK, 有限公司, 公司 ...), and letters
        like "A.B.C." are joined to "ABC". Phones are compared on the last 8 digits.
Output: Excel (--out) with
          "Pairs"   record A, record B, name similarity, same phone, reason
                    (SAME NAME / SIMILAR NAME / SAME PHONE)
          "Groups"  records linked together into duplicate groups, with the
                    lowest ID suggested as the one to keep
        Nothing in the database is changed; merging is your decision.

Example
    python master_fuzzy_dedupe.py --db fake_accounts.db --table customers --id-col customer_id --name-col name --phone-col phone
    python master_fuzzy_dedupe.py --file vendor_master.xlsx --id-col "Vendor No" --name-col "Vendor Name" --threshold 92

Dependencies: sqlite3, difflib, pandas (openpyxl to write Excel)
"""
import argparse
import re
import sqlite3
from difflib import SequenceMatcher
from pathlib import Path

import pandas as pd

def save_excel(sheets, out, money_cols=(), pct_cols=()):
    """Write {sheet name: DataFrame} to a formatted .xlsx (bold header, frozen row 1,
    auto column width, #,##0.00 on money columns, 0.0% on percent columns)."""
    from openpyxl.styles import Font
    from openpyxl.utils import get_column_letter
    with pd.ExcelWriter(out, engine="openpyxl") as xw:
        for name, df in sheets.items():
            df.to_excel(xw, sheet_name=name[:31], index=False)
            ws = xw.sheets[name[:31]]
            for i, col in enumerate(df.columns, 1):  # text starting with "=" stays text, never a formula
                if not pd.api.types.is_numeric_dtype(df[col]) and df[col].astype(str).str.startswith("=").any():
                    for cell in ws[get_column_letter(i)][1:]:
                        if isinstance(cell.value, str) and cell.value.startswith("="):
                            cell.data_type = "s"
            for c in ws[1]:
                c.font = Font(bold=True)
            ws.freeze_panes = "A2"
            for i, col in enumerate(df.columns, 1):
                letter = get_column_letter(i)
                width = max([len(str(col))] + [len(str(v)) for v in df[col].head(500)]) + 2
                ws.column_dimensions[letter].width = min(max(width, 8), 60)
                fmt = "#,##0.00" if col in money_cols else ("0.0%" if col in pct_cols else None)
                if fmt:
                    for cell in ws[letter][1:]:
                        cell.number_format = fmt
    return out


def read_table(path, sheet=None):
    """Read .xlsx/.xls/.csv into a DataFrame with stripped column names."""
    p = Path(path)
    if p.suffix.lower() in (".csv", ".txt"):
        df = pd.read_csv(p, encoding="utf-8-sig")
    else:
        df = pd.read_excel(p, sheet_name=sheet or 0)
    df.columns = [str(c).strip() for c in df.columns]
    return df


def to_date(series):
    """Parse dates: ISO (2026-12-31) first, then day-first (31/12/2026)."""
    s = series.astype(str).str.strip()
    iso = pd.to_datetime(s.where(s.str.match(r"^\d{4}-\d{1,2}-\d{1,2}")), errors="coerce", format="%Y-%m-%d")
    iso = iso.fillna(pd.to_datetime(s.where(s.str.match(r"^\d{4}-\d{1,2}-\d{1,2}")).str[:10], errors="coerce", format="%Y-%m-%d"))
    rest = pd.to_datetime(s.where(iso.isna()), errors="coerce", dayfirst=True, format="mixed")
    return iso.fillna(rest)

LEGAL = r"\b(limited|ltd|co|company|corp|corporation|inc|holdings?|group|hk|hong kong|international|intl|the)\b"


def norm(name):
    s = str(name).lower()
    s = re.sub(r"有限公司|公司|集團|香港", " ", s)
    s = re.sub(r"\b((?:[a-z]\.){2,})", lambda m: m.group(1).replace(".", ""), s)
    s = re.sub(r"[^\w\s]", " ", s)
    s = re.sub(LEGAL, " ", s)
    return re.sub(r"\s+", " ", s).strip()


def digits(p):
    d = re.sub(r"\D", "", str(p))
    return d[-8:] if len(d) >= 8 else ""


def main():
    ap = argparse.ArgumentParser(description="Find duplicate customers / vendors")
    ap.add_argument("--db")
    ap.add_argument("--table")
    ap.add_argument("--file")
    ap.add_argument("--id-col", required=True)
    ap.add_argument("--name-col", required=True)
    ap.add_argument("--phone-col")
    ap.add_argument("--threshold", type=float, default=88)
    ap.add_argument("--out", default="master_duplicates.xlsx")
    a = ap.parse_args()
    if a.file:
        df = read_table(a.file)
    elif a.db and a.table:
        con = sqlite3.connect(f"file:{Path(a.db).resolve().as_posix()}?mode=ro", uri=True)
        df = pd.read_sql_query(f'SELECT * FROM "{a.table}"', con)
    else:
        ap.error("give --file, or --db with --table")
    recs = [{"id": str(r[a.id_col]), "name": r[a.name_col], "n": norm(r[a.name_col]),
             "ph": digits(r[a.phone_col]) if a.phone_col else ""} for _, r in df.iterrows()]
    pairs = []
    by_phone = {}
    for r in recs:
        if r["ph"]:
            by_phone.setdefault(r["ph"], []).append(r)
    for i in range(len(recs)):
        for j in range(i + 1, len(recs)):
            x, y = recs[i], recs[j]
            if not x["n"] or not y["n"]:
                continue
            if x["n"][0] != y["n"][0] and not (x["ph"] and x["ph"] == y["ph"]):
                continue  # quick skip: different first letter and different phone
            sim = 100.0 if x["n"] == y["n"] else round(SequenceMatcher(None, x["n"], y["n"]).ratio() * 100, 1)
            same_ph = bool(x["ph"]) and x["ph"] == y["ph"]
            if sim >= a.threshold or same_ph:
                reason = "SAME NAME" if sim == 100 else ("SIMILAR NAME" if sim >= a.threshold else "")
                if same_ph:
                    reason = (reason + " + SAME PHONE").strip(" +")
                pairs.append({"ID A": x["id"], "Name A": x["name"], "ID B": y["id"], "Name B": y["name"],
                              "Similarity": sim, "Same Phone": same_ph, "Reason": reason})
    parent = {}

    def find(k):
        parent.setdefault(k, k)
        while parent[k] != k:
            parent[k] = parent[parent[k]]
            k = parent[k]
        return k

    for p in pairs:
        parent[find(p["ID A"])] = find(p["ID B"])
    groups = {}
    for k in list(parent):
        groups.setdefault(find(k), []).append(k)
    names = {r["id"]: r["name"] for r in recs}
    grows = []
    for n, (root, ids) in enumerate(sorted(groups.items(), key=lambda g: sorted(g[1])[0]), 1):
        keep = sorted(ids)[0]
        for i in sorted(ids):
            grows.append({"Group": n, "ID": i, "Name": names[i], "Suggestion": "KEEP" if i == keep else f"merge into {keep}"})
    save_excel({"Pairs": pd.DataFrame(pairs) if pairs else pd.DataFrame([{"Reason": "no duplicates found"}]),
                "Groups": pd.DataFrame(grows) if grows else pd.DataFrame([{"Group": "none"}])}, a.out)
    print(f"{len(recs)} records, {len(pairs)} pairs, {len(groups)} groups -> {a.out}")


if __name__ == "__main__":
    main()
