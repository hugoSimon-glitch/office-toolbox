#!/usr/bin/env python3
"""Convert big Excel reports to light CSV / Parquet for fast re-use (covers py_xl_07).

Reading a 100k-row .xlsx takes long every time; reading the same data from
Parquet or CSV takes a fraction. Convert once, then point your scripts
(pd.read_parquet / pd.read_csv) at the converted file.

Input : one .xlsx/.xlsm/.xls file, or --folder (every Excel file in it)
        all sheets, or --sheet NAME
Output: next to each file (or in --out-dir):
          <file>__<sheet>.parquet  (needs pyarrow or fastparquet)
          <file>__<sheet>.csv      (UTF-8 with BOM, opens cleanly in Excel)
        --format csv | parquet | both (default: parquet if available, else csv)
        Prints rows, columns, size before / after and load time.
Codes like 00123 are read as text (--text-cols "Account,Code") so leading
zeros are not lost.

Example
    python excel_to_csv_parquet.py --input gl_2026.xlsx
    python excel_to_csv_parquet.py --folder exports --format csv --out-dir light

Dependencies: pandas (+ optional pyarrow for Parquet; CSV needs nothing else)
"""
import argparse
import os
import re
import time
from pathlib import Path

import pandas as pd


def default_out(src, name):
    """Default output: PYSTORE_DATA_OUT when run from the toolbox, else next to the input."""
    return Path(os.environ.get("PYSTORE_DATA_OUT") or Path(src).parent) / name


def has_parquet():
    for mod in ("pyarrow", "fastparquet"):
        try:
            __import__(mod)
            return True
        except ImportError:
            pass
    return False


def convert(path: Path, a, fmt):
    t0 = time.time()
    dtype = {c.strip(): str for c in a.text_cols.split(",") if c.strip()} or None
    sheets = pd.read_excel(path, sheet_name=a.sheet if a.sheet else None, dtype=dtype)
    if isinstance(sheets, pd.DataFrame):
        sheets = {a.sheet: sheets}
    t_read = time.time() - t0
    out_dir = Path(a.out_dir) if a.out_dir else default_out(path, "")
    out_dir.mkdir(parents=True, exist_ok=True)
    before = path.stat().st_size
    for name, df in sheets.items():
        safe_name = re.sub(r"[^\w\-]+", "_", str(name))
        base = out_dir / f"{path.stem}__{safe_name}"
        df.columns = [str(c) for c in df.columns]
        sizes = []
        if fmt in ("csv", "both"):
            df.to_csv(base.with_suffix(".csv"), index=False, encoding="utf-8-sig")
            sizes.append(("csv", base.with_suffix(".csv")))
        if fmt in ("parquet", "both"):
            obj = df.select_dtypes(include="object").columns
            df[obj] = df[obj].astype("string")       # mixed text/number columns -> text
            df.to_parquet(base.with_suffix(".parquet"), index=False)
            sizes.append(("parquet", base.with_suffix(".parquet")))
        for kind, p in sizes:
            t1 = time.time()
            (pd.read_parquet if kind == "parquet" else pd.read_csv)(p)
            print(f"{path.name} [{name}] rows={len(df):,} cols={df.shape[1]}  "
                  f"xlsx {before/1e6:.2f} MB / read {t_read:.1f}s  ->  {kind} {p.stat().st_size/1e6:.2f} MB / read {time.time()-t1:.2f}s")


def main():
    ap = argparse.ArgumentParser(description="Excel -> CSV / Parquet")
    ap.add_argument("--input")
    ap.add_argument("--folder")
    ap.add_argument("--sheet")
    ap.add_argument("--format", choices=["csv", "parquet", "both"])
    ap.add_argument("--text-cols", default="", help="columns to keep as text, comma separated")
    ap.add_argument("--out-dir")
    a = ap.parse_args()

    fmt = a.format or ("parquet" if has_parquet() else "csv")
    if fmt in ("parquet", "both") and not has_parquet():
        raise SystemExit("Parquet needs: pip install pyarrow   (or use --format csv)")
    files = [Path(a.input)] if a.input else sorted(p for p in Path(a.folder).iterdir()
                                                   if p.suffix.lower() in (".xlsx", ".xlsm", ".xls") and not p.name.startswith("~$"))
    if not files:
        raise SystemExit("No Excel files found.")
    for f in files:
        convert(f, a, fmt)


if __name__ == "__main__":
    main()
