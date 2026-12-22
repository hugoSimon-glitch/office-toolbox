#!/usr/bin/env python3
"""隨機抽樣工具 Audit Sampling Generator (covers py2_xl_08)

Input : --input population (Excel/CSV), e.g. all journal lines or invoices.
        Methods (--method):
          random      simple random sample of --n rows
          stratified  --strata-col splits the population (e.g. Account, Branch);
                      --n is shared out in proportion to each stratum's size
                      (at least --min-per-stratum each), or --per-stratum K
          mus         monetary unit sampling on --amount-col: systematic
                      selection by cumulative amount with a random start, so
                      bigger items are more likely to be picked
        --key-items X: every row with |amount| >= X is selected in full first
        (key items), and the sample is drawn from the rest.
        --seed fixes the random numbers so the same sample can be re-performed
        (write the seed in your working paper).
Output: Excel (--out) with
          "Sample"      selected rows with Selection Reason and Sample No.
          "Parameters"  method, seed, n, population count and amount, interval
                        (MUS), key-item threshold, date and time
          "Strata"      population and sample count / amount per stratum

Example
    python audit_sampling.py --input je_2026.xlsx --method random --n 25 --seed 2026
    python audit_sampling.py --input sales_inv.xlsx --method stratified --strata-col Branch --n 40 --seed 7
    python audit_sampling.py --input ap_payments.xlsx --method mus --amount-col Amount --n 30 --key-items 500000 --seed 11

Dependencies: pandas, openpyxl (numpy comes with pandas)
"""
import argparse
import os
from datetime import datetime
from pathlib import Path

import numpy as np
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


def main():
    ap = argparse.ArgumentParser(description="Audit sample selection")
    ap.add_argument("--input", required=True)
    ap.add_argument("--method", choices=["random", "stratified", "mus"], default="random")
    ap.add_argument("--n", type=int, default=25)
    ap.add_argument("--seed", type=int, required=True)
    ap.add_argument("--amount-col")
    ap.add_argument("--strata-col")
    ap.add_argument("--per-stratum", type=int)
    ap.add_argument("--min-per-stratum", type=int, default=1)
    ap.add_argument("--key-items", type=float)
    ap.add_argument("--out")
    a = ap.parse_args()
    pop = read_table(a.input).reset_index(drop=True)
    pop.insert(0, "Population Row", pop.index + 2)
    rng = np.random.default_rng(a.seed)
    params = [("Method", a.method), ("Seed", a.seed), ("Requested n", a.n), ("Population rows", len(pop))]
    amt = None
    if a.amount_col:
        amt = pd.to_numeric(pop[a.amount_col], errors="coerce").fillna(0)
        params.append(("Population amount", round(float(amt.sum()), 2)))
    picked = []
    rest = pop
    if a.key_items is not None:
        if amt is None:
            ap.error("--key-items needs --amount-col")
        key = pop[amt.abs() >= a.key_items].copy()
        key["Selection Reason"] = f"Key item (>= {a.key_items:,.2f})"
        picked.append(key)
        rest = pop[amt.abs() < a.key_items]
        params += [("Key-item threshold", a.key_items), ("Key items", len(key))]
    if a.method == "random":
        k = min(a.n, len(rest))
        s = rest.iloc[sorted(rng.choice(len(rest), size=k, replace=False))].copy()
        s["Selection Reason"] = "Random"
        picked.append(s)
    elif a.method == "stratified":
        if not a.strata_col:
            ap.error("stratified needs --strata-col")
        groups = rest.groupby(a.strata_col, dropna=False)
        sizes = groups.size()
        if a.per_stratum:
            alloc = {g: min(a.per_stratum, n) for g, n in sizes.items()}
        else:
            raw = sizes / sizes.sum() * a.n
            alloc = {g: int(min(max(round(v), a.min_per_stratum), sizes[g])) for g, v in raw.items()}
        for g, sub in groups:
            k = alloc.get(g, 0)
            if k:
                s = sub.iloc[sorted(rng.choice(len(sub), size=k, replace=False))].copy()
                s["Selection Reason"] = f"Stratum {g}"
                picked.append(s)
    else:
        if amt is None:
            ap.error("mus needs --amount-col")
        r_amt = amt.loc[rest.index].abs()
        total = float(r_amt.sum())
        interval = total / a.n if a.n else total
        start = float(rng.uniform(0, interval))
        cum = r_amt.cumsum().values
        points = [start + i * interval for i in range(a.n) if start + i * interval < total]
        idx = sorted(set(np.searchsorted(cum, points, side="right")))
        s = rest.iloc[[i for i in idx if i < len(rest)]].copy()
        s["Selection Reason"] = "MUS"
        picked.append(s)
        params += [("Sampling interval", round(interval, 2)), ("Random start", round(start, 2))]
    sample = pd.concat(picked) if picked else pop.head(0)
    sample.insert(0, "Sample No.", range(1, len(sample) + 1))
    params += [("Selected", len(sample)), ("Run at", datetime.now().strftime("%Y-%m-%d %H:%M")),
               ("Source file", Path(a.input).name)]
    if a.strata_col:
        st = pop.groupby(a.strata_col, dropna=False).size().rename("Population").to_frame()
        st["Sample"] = sample.groupby(a.strata_col, dropna=False).size()
        if amt is not None:
            st["Population Amount"] = amt.groupby(pop[a.strata_col]).sum()
            st["Sample Amount"] = pd.to_numeric(sample[a.amount_col], errors="coerce").groupby(sample[a.strata_col]).sum()
        st = st.fillna(0).reset_index()
    else:
        st = pd.DataFrame([{"Stratum": "All", "Population": len(pop), "Sample": len(sample)}])
    out = a.out or str(default_out(Path(a.input), Path(a.input).stem + f"_sample_{a.method}.xlsx"))
    save_excel({"Sample": sample, "Parameters": pd.DataFrame(params, columns=["Parameter", "Value"]), "Strata": st}, out,
               money_cols=tuple(c for c in (a.amount_col, "Population Amount", "Sample Amount") if c))
    print(f"{len(sample)} selected from {len(pop)} ({a.method}, seed {a.seed}) -> {out}")


if __name__ == "__main__":
    main()
