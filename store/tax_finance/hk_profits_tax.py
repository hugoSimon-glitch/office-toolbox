#!/usr/bin/env python3
"""Hong Kong profits tax estimate - two-tiered rates (covers idea_hk_tax_estimate).

Rates (IRD two-tiered profits tax FAQ, checked Dec 2026):
    Corporation        : 8.25% on the first HK$2,000,000, 16.5% on the rest
    Unincorporated     : 7.5%  on the first HK$2,000,000, 15%   on the rest
    Connected entities : only ONE nominated entity of the group may use the
                         lower tier - use --no-two-tier for the others.
    Partnerships       : the HK$2M threshold is shared by profit-sharing ratio
                         (--threshold lets you enter the partner's share).
One-off tax reduction: set by each year's Budget (e.g. YA 2024/25 was 100%
capped at HK$1,500). Pass --reduction-pct / --reduction-cap for the year you
are estimating; the default is no reduction. Check the IRD site for the year.

Only an estimate: no loss set-off, no provisional tax, no other reliefs.

Examples
    python hk_profits_tax.py 3500000
    python hk_profits_tax.py 3500000 --type unincorporated
    python hk_profits_tax.py 1800000 --reduction-pct 100 --reduction-cap 1500
    python hk_profits_tax.py 900000 --no-two-tier
    python hk_profits_tax.py --csv entities.csv     (columns: name,profit,type)

Dependencies: standard library only
"""
import argparse
import csv
import sys

RATES = {
    "corporation": (0.0825, 0.165),
    "unincorporated": (0.075, 0.15),
}
THRESHOLD = 2_000_000


def estimate(profit, kind="corporation", two_tier=True, threshold=THRESHOLD,
             reduction_pct=0.0, reduction_cap=0.0):
    low, high = RATES[kind]
    profit = max(float(profit), 0.0)
    if two_tier:
        tier1 = min(profit, threshold)
        tier2 = profit - tier1
    else:
        tier1, tier2 = 0.0, profit
    tax1 = round(tier1 * low, 2)
    tax2 = round(tier2 * high, 2)
    tax = round(tax1 + tax2, 2)
    reduction = round(min(tax * reduction_pct / 100, reduction_cap if reduction_cap > 0 else tax), 2) if reduction_pct else 0.0
    return {
        "profit": round(profit, 2),
        "tier1_base": round(tier1, 2), "tier1_rate": low if two_tier else None, "tier1_tax": tax1,
        "tier2_base": round(tier2, 2), "tier2_rate": high, "tier2_tax": tax2,
        "tax_before_reduction": tax, "reduction": reduction,
        "tax_payable": round(tax - reduction, 2),
        "saving_vs_flat_rate": round(profit * high - tax, 2),
    }


def show(name, r):
    print(f"\n{name}")
    print(f"  Assessable profits      {r['profit']:>16,.2f}")
    if r["tier1_rate"] is not None:
        print(f"  First tier @ {r['tier1_rate']*100:.2f}%   {r['tier1_base']:>16,.2f}  tax {r['tier1_tax']:>13,.2f}")
    print(f"  Remainder @ {r['tier2_rate']*100:.2f}%    {r['tier2_base']:>16,.2f}  tax {r['tier2_tax']:>13,.2f}")
    print(f"  Tax before reduction    {r['tax_before_reduction']:>16,.2f}")
    if r["reduction"]:
        print(f"  One-off reduction       {-r['reduction']:>16,.2f}")
    print(f"  Estimated tax payable   {r['tax_payable']:>16,.2f}")
    print(f"  (saving from two-tier vs flat rate: {r['saving_vs_flat_rate']:,.2f})")


def main():
    ap = argparse.ArgumentParser(description="HK profits tax estimate (two-tiered)")
    ap.add_argument("profit", nargs="?", type=float, help="assessable profits (HK$)")
    ap.add_argument("--type", choices=list(RATES), default="corporation")
    ap.add_argument("--no-two-tier", action="store_true", help="connected entity not nominated")
    ap.add_argument("--threshold", type=float, default=THRESHOLD, help="e.g. partner's share of 2,000,000")
    ap.add_argument("--reduction-pct", type=float, default=0.0, help="one-off reduction %% for the year")
    ap.add_argument("--reduction-cap", type=float, default=0.0, help="cap of the reduction (HK$)")
    ap.add_argument("--csv", help="batch: CSV with columns name,profit,type[,two_tier]")
    ap.add_argument("--out", help="write batch results to this CSV")
    args = ap.parse_args()

    if args.csv:
        results = []
        with open(args.csv, newline="", encoding="utf-8-sig") as f:
            for row in csv.DictReader(f):
                kind = (row.get("type") or "corporation").strip().lower() or "corporation"
                two = str(row.get("two_tier", "Y")).strip().upper() not in ("N", "NO", "0", "FALSE")
                r = estimate(row["profit"].replace(",", ""), kind, two, args.threshold,
                             args.reduction_pct, args.reduction_cap)
                r["name"] = row.get("name", "")
                results.append(r)
                show(r["name"], r)
        if args.out:
            with open(args.out, "w", newline="", encoding="utf-8-sig") as f:
                w = csv.DictWriter(f, fieldnames=["name"] + [k for k in results[0] if k != "name"])
                w.writeheader()
                w.writerows(results)
            print(f"\nSaved: {args.out}")
        return

    if args.profit is None:
        ap.print_help()
        sys.exit(1)
    r = estimate(args.profit, args.type, not args.no_two_tier, args.threshold,
                 args.reduction_pct, args.reduction_cap)
    show(f"{args.type.title()}{' (two-tier not used)' if args.no_two_tier else ''}", r)


if __name__ == "__main__":
    main()
