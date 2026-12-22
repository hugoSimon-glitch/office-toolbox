"""
常用財務比率快速計算器
依賴：標準庫
"""
import argparse


def safe_div(a, b):
    return None if b == 0 else a / b


def fmt(val, pct=False, suffix=""):
    if val is None:
        return "N/A (分母為 0)"
    return f"{val * 100:.2f}%" if pct else f"{val:.2f}{suffix}"


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--ca", type=float, default=500000)
    parser.add_argument("--cl", type=float, default=250000)
    parser.add_argument("--inv", type=float, default=80000)
    parser.add_argument("--rev", type=float, default=1200000)
    parser.add_argument("--gp", type=float, default=480000)
    parser.add_argument("--np", type=float, default=180000)
    parser.add_argument("--ta", type=float, default=900000)
    parser.add_argument("--eq", type=float, default=550000)
    args = parser.parse_args()

    total_liab = args.ta - args.eq
    print("=== 常用財務比率分析結果 ===")
    print(f"流動比率 (Current Ratio)     : {fmt(safe_div(args.ca, args.cl), suffix='x')}")
    print(f"速動比率 (Quick Ratio)       : {fmt(safe_div(args.ca - args.inv, args.cl), suffix='x')}")
    print(f"毛利率 (Gross Margin)        : {fmt(safe_div(args.gp, args.rev), pct=True)}")
    print(f"淨利率 (Net Profit Margin)   : {fmt(safe_div(args.np, args.rev), pct=True)}")
    print(f"資產回報率 (ROA)             : {fmt(safe_div(args.np, args.ta), pct=True)}")
    print(f"權益回報率 (ROE)             : {fmt(safe_div(args.np, args.eq), pct=True)}")
    print(f"負債權益比 (Debt-to-Equity)  : {fmt(safe_div(total_liab, args.eq), suffix='x')}")
    print(f"營運資金 (Working Capital)   : ${args.ca - args.cl:,.2f}")


if __name__ == "__main__":
    main()
