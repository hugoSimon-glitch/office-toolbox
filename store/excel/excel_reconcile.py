"""
Excel / CSV 雙表對數工具 (Reconciliation)
依賴：pandas, openpyxl
"""
import argparse
import os
import sys
from pathlib import Path

import pandas as pd

DATA_IN = Path(os.environ.get("PYSTORE_DATA_IN", "workspace/data_in"))
DATA_OUT = Path(os.environ.get("PYSTORE_DATA_OUT", "workspace/data_out"))


def load_table(path: Path) -> pd.DataFrame:
    if path.suffix.lower() == ".csv":
        return pd.read_csv(path)
    return pd.read_excel(path)


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--file-a", default="")
    parser.add_argument("--file-b", default="")
    parser.add_argument("--key", default="Ref")
    parser.add_argument("--amount", default="Amount")
    args = parser.parse_args()

    DATA_OUT.mkdir(parents=True, exist_ok=True)
    if not args.file_a or not args.file_b:
        print("請先將兩份檔案放入 workspace/data_in/，並填寫「表 A 檔名」同「表 B 檔名」。")
        files = [p.name for p in DATA_IN.iterdir() if p.is_file()]
        print(f"目前 data_in 檔案：{files or '（空）'}")
        return

    path_a = DATA_IN / args.file_a
    path_b = DATA_IN / args.file_b
    if not path_a.exists() or not path_b.exists():
        print(f"搵唔到檔案：{path_a if not path_a.exists() else path_b}")
        sys.exit(1)

    df_a = load_table(path_a)
    df_b = load_table(path_b)
    for col in (args.key, args.amount):
        if col not in df_a.columns or col not in df_b.columns:
            print(f"找不到欄位「{col}」。\n表 A 欄位：{list(df_a.columns)}\n表 B 欄位：{list(df_b.columns)}")
            sys.exit(1)

    a = df_a[[args.key, args.amount]].copy()
    b = df_b[[args.key, args.amount]].copy()
    a[args.key] = a[args.key].astype(str).str.strip()
    b[args.key] = b[args.key].astype(str).str.strip()
    a[args.amount] = pd.to_numeric(a[args.amount], errors="coerce").fillna(0)
    b[args.amount] = pd.to_numeric(b[args.amount], errors="coerce").fillna(0)

    ga = a.groupby(args.key, as_index=False)[args.amount].sum().rename(columns={args.amount: "Amount_A"})
    gb = b.groupby(args.key, as_index=False)[args.amount].sum().rename(columns={args.amount: "Amount_B"})

    merged = pd.merge(ga, gb, on=args.key, how="outer", indicator=True)
    merged["Amount_A"] = merged["Amount_A"].fillna(0)
    merged["Amount_B"] = merged["Amount_B"].fillna(0)
    merged["Diff"] = (merged["Amount_A"] - merged["Amount_B"]).round(2)

    matched = merged[(merged["_merge"] == "both") & (merged["Diff"].abs() < 0.01)]
    diff_amt = merged[(merged["_merge"] == "both") & (merged["Diff"].abs() >= 0.01)]
    only_a = merged[merged["_merge"] == "left_only"]
    only_b = merged[merged["_merge"] == "right_only"]

    out_path = DATA_OUT / "reconcile_report.xlsx"
    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        matched.drop(columns=["_merge"]).to_excel(writer, sheet_name="已配對", index=False)
        diff_amt.drop(columns=["_merge"]).to_excel(writer, sheet_name="金額差異", index=False)
        only_a.drop(columns=["_merge"]).to_excel(writer, sheet_name="只喺表A", index=False)
        only_b.drop(columns=["_merge"]).to_excel(writer, sheet_name="只喺表B", index=False)

    print("對數完成！")
    print(f"- 已配對：{len(matched)} 項")
    print(f"- 金額差異：{len(diff_amt)} 項")
    print(f"- 只喺表 A：{len(only_a)} 項")
    print(f"- 只喺表 B：{len(only_b)} 項")
    print(f"- 輸出報表：{out_path}")


if __name__ == "__main__":
    main()
