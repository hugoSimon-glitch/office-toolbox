"""
固定資產折舊計算表（直線法 SL / 雙倍餘額遞減 DB）
依賴：pandas, openpyxl
"""
import argparse
import os
from pathlib import Path

import pandas as pd

DATA_OUT = Path(os.environ.get("PYSTORE_DATA_OUT", "workspace/data_out"))


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--name", default="Office Asset")
    parser.add_argument("--cost", type=float, default=12000)
    parser.add_argument("--salvage", type=float, default=2000)
    parser.add_argument("--years", type=int, default=5)
    parser.add_argument("--method", default="sl", choices=["sl", "db"])
    args = parser.parse_args()

    DATA_OUT.mkdir(parents=True, exist_ok=True)
    rows = []
    accum = 0.0
    nbv = args.cost

    if args.method == "sl":
        annual = (args.cost - args.salvage) / max(args.years, 1)
        for yr in range(1, args.years + 1):
            dep = round(annual, 2)
            accum = round(accum + dep, 2)
            nbv = round(args.cost - accum, 2)
            rows.append({"年份": f"第 {yr} 年", "折舊額": dep, "累計折舊": accum, "帳面淨值 (NBV)": nbv})
    else:
        rate = 2.0 / max(args.years, 1)
        for yr in range(1, args.years + 1):
            dep = round(nbv * rate, 2)
            if nbv - dep < args.salvage or yr == args.years:
                dep = round(max(0.0, nbv - args.salvage), 2)
            accum = round(accum + dep, 2)
            nbv = round(args.cost - accum, 2)
            rows.append({"年份": f"第 {yr} 年", "折舊額": dep, "累計折舊": accum, "帳面淨值 (NBV)": nbv})

    df = pd.DataFrame(rows)
    method_label = "直線法 (Straight-Line)" if args.method == "sl" else "雙倍餘額遞減 (DDB)"
    print(f"資產：{args.name} | 方法：{method_label}")
    print(f"成本：${args.cost:,.2f} | 殘值：${args.salvage:,.2f} | 年期：{args.years} 年\n")
    print(df.to_string(index=False))

    out_path = DATA_OUT / "depreciation_schedule.xlsx"
    df.to_excel(out_path, index=False, engine="openpyxl")
    print(f"\n已匯出 Excel：{out_path}")


if __name__ == "__main__":
    main()
