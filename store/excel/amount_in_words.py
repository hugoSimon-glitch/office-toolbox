#!/usr/bin/env python3
"""金額大寫英文 / 繁體中文自動轉換欄 (covers py2_xl_06)

Input : --input Excel/CSV and --amount-col (e.g. "Total"). Or one amount on the
        command line with --amount 12345.67 to just print it.
        --currency for the English wording (default "HONG KONG DOLLARS"),
        --cn-prefix for the Chinese (default "港幣").
Output: the file with two new columns next to the amount:
          "Amount in Words (EN)"  HONG KONG DOLLARS TWELVE THOUSAND THREE HUNDRED
                                  AND FORTY-FIVE AND CENTS SIXTY-SEVEN ONLY
          "金額大寫"               港幣壹萬貳仟叁佰肆拾伍元陸角柒分
                                  (whole dollars end with 整)
        saved as <name>_words.xlsx. Amounts are rounded to 2 decimals first;
        negative amounts get "MINUS" / "負"; blank or text cells are left blank.

Example
    python amount_in_words.py --amount 12345.67
    python amount_in_words.py --input cheques.xlsx --amount-col Amount
    python amount_in_words.py --input receipts.csv --amount-col Total --currency "US DOLLARS" --cn-prefix 美元

Dependencies: pandas, openpyxl
"""
import argparse
import os
from decimal import ROUND_HALF_UP, Decimal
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

ONES = ["", "ONE", "TWO", "THREE", "FOUR", "FIVE", "SIX", "SEVEN", "EIGHT", "NINE", "TEN", "ELEVEN", "TWELVE",
        "THIRTEEN", "FOURTEEN", "FIFTEEN", "SIXTEEN", "SEVENTEEN", "EIGHTEEN", "NINETEEN"]
TENS = ["", "", "TWENTY", "THIRTY", "FORTY", "FIFTY", "SIXTY", "SEVENTY", "EIGHTY", "NINETY"]
SCALES = [(10**12, "TRILLION"), (10**9, "BILLION"), (10**6, "MILLION"), (1000, "THOUSAND")]
CN_D = "零壹貳叁肆伍陸柒捌玖"
CN_U = ["", "拾", "佰", "仟"]
CN_BIG = ["", "萬", "億", "兆"]


def below_1000(n):
    w = []
    if n >= 100:
        w += [ONES[n // 100], "HUNDRED"]
        n %= 100
        if n:
            w.append("AND")
    if n >= 20:
        w.append(TENS[n // 10] + ("-" + ONES[n % 10] if n % 10 else ""))
    elif n:
        w.append(ONES[n])
    return " ".join(w)


def en_int(n):
    if n == 0:
        return "ZERO"
    parts = []
    for size, name in SCALES:
        if n >= size:
            parts.append(below_1000(n // size) + " " + name)
            n %= size
    if n:
        if parts and n < 100:
            parts.append("AND")
        parts.append(below_1000(n))
    return " ".join(parts)


def to_en(amount, currency):
    d = Decimal(str(amount)).quantize(Decimal("0.01"), ROUND_HALF_UP)
    neg = d < 0
    d = abs(d)
    dollars, cents = int(d), int((d - int(d)) * 100)
    s = f"{currency} {en_int(dollars)}"
    if cents:
        s += f" AND CENTS {en_int(cents)}"
    return ("MINUS " if neg else "") + s + " ONLY"


def cn_section(n):
    out, zero = "", False
    for i in range(3, -1, -1):
        dgt = n // (10 ** i) % 10
        if dgt:
            if zero:
                out += "零"
            out += CN_D[dgt] + CN_U[i]
            zero = False
        elif out:
            zero = True
    return out


def to_cn(amount, prefix):
    d = Decimal(str(amount)).quantize(Decimal("0.01"), ROUND_HALF_UP)
    neg = d < 0
    d = abs(d)
    n, jiao, fen = int(d), int(d * 10) % 10, int(d * 100) % 10
    if n == 0:
        s = ""
    else:
        groups, k = [], 0
        while n:
            groups.append((n % 10000, k))
            n //= 10000
            k += 1
        s, prev_zero = "", False
        for g, k in reversed(groups):
            if g == 0:
                prev_zero = True
                continue
            if s and (prev_zero or g < 1000):
                s += "零"
            s += cn_section(g) + CN_BIG[k]
            prev_zero = False
        s += "元"
    if jiao == 0 and fen == 0:
        s = (s or "零元") + "整"
    else:
        if jiao:
            s += CN_D[jiao] + "角"
        elif s:
            s += "零"
        if fen:
            s += CN_D[fen] + "分"
    return prefix + ("負" if neg else "") + s


def main():
    ap = argparse.ArgumentParser(description="Amounts in words (English and Chinese)")
    ap.add_argument("--input")
    ap.add_argument("--amount-col")
    ap.add_argument("--amount", type=float)
    ap.add_argument("--currency", default="HONG KONG DOLLARS")
    ap.add_argument("--cn-prefix", default="港幣")
    ap.add_argument("--out")
    a = ap.parse_args()
    if a.amount is not None:
        print(to_en(a.amount, a.currency))
        print(to_cn(a.amount, a.cn_prefix))
        return
    if not (a.input and a.amount_col):
        ap.error("give --amount, or --input with --amount-col")
    df = read_table(a.input)
    vals = pd.to_numeric(df[a.amount_col], errors="coerce")
    pos = df.columns.get_loc(a.amount_col) + 1
    df.insert(pos, "Amount in Words (EN)", [to_en(v, a.currency) if pd.notna(v) else "" for v in vals])
    df.insert(pos + 1, "金額大寫", [to_cn(v, a.cn_prefix) if pd.notna(v) else "" for v in vals])
    out = a.out or str(default_out(Path(a.input), Path(a.input).stem + "_words.xlsx"))
    save_excel({"Sheet1": df}, out, money_cols=(a.amount_col,))
    print(f"{vals.notna().sum()} amount(s) converted -> {out}")


if __name__ == "__main__":
    main()
