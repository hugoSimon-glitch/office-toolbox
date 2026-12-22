#!/usr/bin/env python3
"""敏感資料匿名化工具 Data Masking (covers py2_xl_03)

Replaces real names, phone numbers, account numbers and e-mails with codes,
so a file can be shared or given to an AI tool. The same real value always
gets the same code, across every sheet and every run that uses the same key file.

Input : --input Excel/CSV and one or more rules  --mask "Column=type"
          name     -> Client_001, Client_002 ... (prefix with --prefix "Column=Vendor")
          company  -> same as name, prefix "Company"
          phone    -> 9XXX-XX12 style: only the last 2 digits kept
          account  -> ****-***-123: only the last 3 digits kept
          email    -> user_001@example.com
          id       -> ID_001 (HKID, staff ID ...)
          drop     -> column emptied
        --text-cols "Description,Remarks": real values found inside these
        free-text columns (from the masked name/company columns) are replaced too.
        --key masking_key.xlsx: mapping file to reuse (and update) between runs.
Output: <name>_masked.xlsx (all sheets for Excel input) and the key file.
        KEEP THE KEY FILE PRIVATE: it turns the codes back into real values.
        Do not send it together with the masked file.

Example
    python data_masking.py --input ar_ledger.xlsx --mask "Customer=name" --mask "Phone=phone" --mask "Bank A/C=account"
    python data_masking.py --input ap.xlsx --mask "Vendor=company" --prefix "Vendor=Vendor" --text-cols Description --key ap_key.xlsx

Dependencies: pandas, openpyxl
"""
import argparse
import os
import re
from pathlib import Path

import pandas as pd

def default_out(src, name):
    """Default output: PYSTORE_DATA_OUT when run from the toolbox, else next to the input."""
    return Path(os.environ.get("PYSTORE_DATA_OUT") or Path(src).parent) / name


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


class Masker:
    def __init__(self, key_df):
        self.map = {}
        self.count = {}
        if key_df is not None:
            for _, r in key_df.iterrows():
                self.map[(r["Type"], str(r["Real"]))] = r["Code"]
                m = re.search(r"_(\d+)", str(r["Code"]))
                if m:
                    pfx = str(r["Code"]).split("_")[0]
                    self.count[pfx] = max(self.count.get(pfx, 0), int(m.group(1)))

    def code(self, typ, real, prefix):
        k = (typ, real)
        if k not in self.map:
            self.count[prefix] = self.count.get(prefix, 0) + 1
            n = self.count[prefix]
            self.map[k] = f"user_{n:03d}@example.com" if typ == "email" else f"{prefix}_{n:03d}"
        return self.map[k]

    def apply(self, v, typ, prefix):
        if pd.isna(v) or str(v).strip() == "":
            return v
        s = str(v).strip()
        if typ == "drop":
            return ""
        if typ == "phone":
            d = re.sub(r"\D", "", s)
            return ("X" * max(len(d) - 2, 0) + d[-2:]) if d else s
        if typ == "account":
            d = re.sub(r"\D", "", s)
            return "****-***-" + d[-3:] if d else s
        if typ == "email":
            return self.code("email", s.lower(), "user")
        return self.code(typ, s, prefix)


def main():
    ap = argparse.ArgumentParser(description="Mask sensitive columns with consistent codes")
    ap.add_argument("--input", required=True)
    ap.add_argument("--mask", action="append", required=True, help='"Column=name|company|phone|account|email|id|drop"')
    ap.add_argument("--prefix", action="append", default=[], help='"Column=Prefix"')
    ap.add_argument("--text-cols", default="")
    ap.add_argument("--key", default="masking_key.xlsx")
    ap.add_argument("--out")
    a = ap.parse_args()
    rules = dict(m.split("=", 1) for m in a.mask)
    pfx = {"name": "Client", "company": "Company", "id": "ID"}
    custom = dict(p.split("=", 1) for p in a.prefix)
    key_df = pd.read_excel(a.key) if Path(a.key).exists() else None
    mk = Masker(key_df)
    p = Path(a.input)
    sheets = {"Sheet1": pd.read_csv(p, encoding="utf-8-sig", dtype=str)} if p.suffix.lower() == ".csv" else pd.read_excel(p, sheet_name=None)
    text_cols = [c.strip() for c in a.text_cols.split(",") if c.strip()]
    done = {}
    for name, df in sheets.items():
        df.columns = [str(c).strip() for c in df.columns]
        real_names = []
        for col, typ in rules.items():
            if col not in df:
                continue
            if typ in ("name", "company"):
                real_names += [str(v).strip() for v in df[col].dropna().unique() if str(v).strip()]
            df[col] = df[col].map(lambda v: mk.apply(v, typ, custom.get(col, pfx.get(typ, typ.title()))))
            done[col] = typ
        if text_cols and real_names:
            pat = re.compile("|".join(re.escape(n) for n in sorted(set(real_names), key=len, reverse=True)))
            lookup = {r: c for (t, r), c in mk.map.items() if t in ("name", "company")}
            for col in text_cols:
                if col in df:
                    df[col] = df[col].map(lambda v: pat.sub(lambda m: lookup.get(m.group(0), m.group(0)), v) if isinstance(v, str) else v)
        sheets[name] = df
    missing = [c for c in rules if c not in done]
    out = a.out or str(default_out(p, p.stem + "_masked.xlsx"))
    save_excel(sheets, out)
    key = pd.DataFrame([{"Type": t, "Real": r, "Code": c} for (t, r), c in mk.map.items()])
    save_excel({"Key": key}, a.key)
    print(f"masked {', '.join(done)} -> {out}; key ({len(key)} values) -> {a.key}  KEEP THE KEY PRIVATE")
    if missing:
        print(f"not found: {', '.join(missing)}")


if __name__ == "__main__":
    main()
