#!/usr/bin/env python3
"""損益表同比 / 環比變動分析 YoY / MoM (covers py2_acc_07)

Input : P&L by month (Excel/CSV), either
          long format: Account, Period (YYYY-MM or a date), Amount
          wide format: Account + one column per month (headers like 2026-11, Nov-2026)
        --period chooses the month to analyse (default: latest in the file).
Output: Excel "Variance": for each account
          current month, prior month, MoM change and %,
          same month last year, YoY change and %,
          year-to-date this year vs YTD last year;
        rows where |%| > --pct and |change| > --amt are flagged "REVIEW".
        "Flagged" lists only those rows.

Example
    python pl_yoy_mom.py --input pl_monthly.xlsx
    python pl_yoy_mom.py --input pl_long.csv --period 2026-11 --pct 15 --amt 10000

Dependencies: pandas, openpyxl
"""
import argparse
import os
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


def to_period(x):
    p = pd.to_datetime(str(x), errors="coerce")
    if pd.isna(p):
        p = pd.to_datetime("01-" + str(x), errors="coerce", dayfirst=True)
    return p.to_period("M") if pd.notna(p) else None


def main():
    ap = argparse.ArgumentParser(description="P&L YoY / MoM variance")
    ap.add_argument("--input", required=True)
    ap.add_argument("--account-col", default="Account")
    ap.add_argument("--period-col", default="Period")
    ap.add_argument("--amt-col", default="Amount")
    ap.add_argument("--period", help="YYYY-MM to analyse (default latest)")
    ap.add_argument("--pct", type=float, default=20)
    ap.add_argument("--amt", type=float, default=5000)
    ap.add_argument("--out")
    a = ap.parse_args()
    df = read_table(a.input)
    if a.period_col not in df:
        df = df.melt(id_vars=[a.account_col], var_name=a.period_col, value_name=a.amt_col)
    df["P"] = df[a.period_col].map(to_period)
    df = df[df["P"].notna()]
    df[a.amt_col] = pd.to_numeric(df[a.amt_col], errors="coerce").fillna(0)
    piv = df.pivot_table(index=a.account_col, columns="P", values=a.amt_col, aggfunc="sum", fill_value=0)
    cur = pd.Period(a.period, "M") if a.period else max(piv.columns)
    prev, ly = cur - 1, cur - 12

    def col(p):
        return piv[p] if p in piv.columns else pd.Series(0.0, index=piv.index)

    ytd = [p for p in piv.columns if p.year == cur.year and p <= cur]
    lytd = [p for p in piv.columns if p.year == cur.year - 1 and p.month <= cur.month]
    out = pd.DataFrame({"Account": piv.index, str(cur): col(cur).values, str(prev): col(prev).values})
    out["MoM Change"] = out[str(cur)] - out[str(prev)]
    out["MoM %"] = (out["MoM Change"] / out[str(prev)].abs()).where(out[str(prev)] != 0)
    out[str(ly)] = col(ly).values
    out["YoY Change"] = out[str(cur)] - out[str(ly)]
    out["YoY %"] = (out["YoY Change"] / out[str(ly)].abs()).where(out[str(ly)] != 0)
    out[f"YTD {cur.year}"] = piv[ytd].sum(axis=1).values if ytd else 0
    out[f"YTD {cur.year - 1}"] = piv[lytd].sum(axis=1).values if lytd else 0
    out["YTD Change"] = out[f"YTD {cur.year}"] - out[f"YTD {cur.year - 1}"]
    out = out.round(2)

    def flag(chg, pct):
        return (chg.abs() > a.amt) & ((pct.abs() * 100 > a.pct) | pct.isna())

    out["Flag"] = ""
    out.loc[flag(out["MoM Change"], out["MoM %"]), "Flag"] += "MoM "
    out.loc[flag(out["YoY Change"], out["YoY %"]), "Flag"] += "YoY "
    out["Flag"] = out["Flag"].str.strip().replace({"": ""}).map(lambda f: f"REVIEW {f}" if f else "")
    money = [c for c in out.columns if c not in ("Account", "MoM %", "YoY %", "Flag")]
    res = a.out or str(default_out(Path(a.input), Path(a.input).stem + f"_variance_{cur}.xlsx"))
    save_excel({"Variance": out, "Flagged": out[out["Flag"] != ""]}, res, money_cols=money,
               pct_cols=("MoM %", "YoY %"))
    print(f"{cur}: {len(out)} accounts, {(out['Flag'] != '').sum()} flagged -> {res}")


if __name__ == "__main__":
    main()
