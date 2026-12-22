"""
發票 / 開支明細彙總報表
依賴：pandas, openpyxl
"""
import argparse
import os
import sys
from pathlib import Path

import pandas as pd

DATA_IN = Path(os.environ.get("PYSTORE_DATA_IN", "workspace/data_in"))
DATA_OUT = Path(os.environ.get("PYSTORE_DATA_OUT", "workspace/data_out"))


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--file", default="")
    parser.add_argument("--vendor", default="Vendor")
    parser.add_argument("--cat", default="Category")
    parser.add_argument("--amount", default="Amount")
    args = parser.parse_args()

    DATA_OUT.mkdir(parents=True, exist_ok=True)
    if not args.file:
        files = [p.name for p in DATA_IN.iterdir() if p.is_file() and p.suffix.lower() in {".xlsx", ".csv"}]
        print("請輸入發票明細檔名（放於 workspace/data_in/）。")
        print(f"目前可用檔案：{files or '（空）'}")
        return

    path = DATA_IN / args.file
    if not path.exists():
        print(f"搵唔到檔案：{path}")
        sys.exit(1)

    df = pd.read_csv(path) if path.suffix.lower() == ".csv" else pd.read_excel(path)
    for col in (args.vendor, args.cat, args.amount):
        if col not in df.columns:
            print(f"搵唔到欄位「{col}」。現有欄位：{list(df.columns)}")
            sys.exit(1)

    df[args.amount] = pd.to_numeric(df[args.amount], errors="coerce").fillna(0)
    total = df[args.amount].sum()

    by_cat = (
        df.groupby(args.cat, dropna=False)[args.amount]
        .agg(["count", "sum"])
        .reset_index()
        .rename(columns={"count": "筆數", "sum": "總金額"})
        .sort_values("總金額", ascending=False)
    )
    by_cat["佔比(%)"] = (by_cat["總金額"] / total * 100).round(2) if total else 0

    by_vendor = (
        df.groupby(args.vendor, dropna=False)[args.amount]
        .agg(["count", "sum"])
        .reset_index()
        .rename(columns={"count": "筆數", "sum": "總金額"})
        .sort_values("總金額", ascending=False)
    )
    by_vendor["佔比(%)"] = (by_vendor["總金額"] / total * 100).round(2) if total else 0

    out_path = DATA_OUT / "invoice_summary.xlsx"
    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        by_cat.to_excel(writer, sheet_name="按類別彙總", index=False)
        by_vendor.to_excel(writer, sheet_name="按供應商彙總", index=False)
        df.to_excel(writer, sheet_name="原始明細", index=False)

    print(f"發票彙總完成！共 {len(df)} 筆，總金額：${total:,.2f}")
    print(f"輸出檔案：{out_path}")


if __name__ == "__main__":
    main()
