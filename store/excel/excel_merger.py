"""
批量合併 Excel / CSV 檔案
依賴：pandas, openpyxl
"""
import argparse
import os
from pathlib import Path

import pandas as pd

DATA_IN = Path(os.environ.get("PYSTORE_DATA_IN", "workspace/data_in"))
DATA_OUT = Path(os.environ.get("PYSTORE_DATA_OUT", "workspace/data_out"))


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--output", default="merged_result.xlsx")
    args = parser.parse_args()

    DATA_OUT.mkdir(parents=True, exist_ok=True)
    files = sorted([p for p in DATA_IN.iterdir() if p.is_file() and p.suffix.lower() in {".xlsx", ".xls", ".csv"}])
    if not files:
        print("workspace/data_in/ 入面暫無 .xlsx / .csv 檔案可供合併。")
        return

    frames = []
    for p in files:
        try:
            df = pd.read_csv(p) if p.suffix.lower() == ".csv" else pd.read_excel(p)
            df.insert(0, "_SourceFile", p.name)
            frames.append(df)
            print(f"已讀取：{p.name}（{len(df)} 行）")
        except Exception as e:
            print(f"跳過 {p.name}（讀取失敗：{e}）")

    if not frames:
        print("冇任何成功讀取嘅檔案。")
        return

    merged = pd.concat(frames, ignore_index=True)
    out_name = args.output if args.output.endswith(".xlsx") else f"{args.output}.xlsx"
    out_path = DATA_OUT / out_name
    merged.to_excel(out_path, index=False, engine="openpyxl")
    print(f"\n合併完成！共 {len(frames)} 個檔案、{len(merged)} 行數據。")
    print(f"輸出檔案：{out_path}")


if __name__ == "__main__":
    main()
