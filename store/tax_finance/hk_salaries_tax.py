#!/usr/bin/env python3
"""香港薪俸稅 標準稅率 vs 累進稅率試算 (covers py2_acc_04)

Rates and allowances for year of assessment 2024/25 and 2025/26 (same figures),
checked against IRD "A Brief Guide to Taxes" 2025/26 and IRD PAM 38 on 2026-12-19:
  Progressive: 2% / 6% / 10% / 14% on each HK$50,000 band, 17% on the remainder
  Standard rate: 15% on first HK$5,000,000 of net income, 16% on the rest
  Basic 132,000; married 264,000; single parent 132,000; child 130,000 each
  (+130,000 in year of birth); dependent parent/grandparent 60+ 50,000
  (55-59: 25,000), same again if living with you; personal disability 75,000;
  disabled dependant 75,000 each. MPF mandatory contribution deduction cap 18,000.
  One-off tax reduction: the IRD guide gives 2024/25 as 100% capped at 1,500;
  2025/26 is not stated there, so the default here is no reduction.
  Change --reduction-pct / --reduction-cap when the budget announces one.
Tax payable = lower of progressive tax and standard-rate tax, less reduction.

Input : command-line figures (standard library only, no input file)
          income                  assessable income for the year
          --mpf                   your mandatory MPF contributions (capped 18,000)
          --deductions            other allowable deductions total (e.g. SEE,
                                  donations, home loan interest), already capped
          --married --children N --newborn N --parents60 N --parents60-live N
          --parents55 N --parents55-live N --single-parent --disabled
          --disabled-dependants N
Output: printed calculation; --csv also saves it as a CSV file.

Example
    python hk_salaries_tax.py 680000 --mpf 18000
    python hk_salaries_tax.py 1200000 --mpf 18000 --married --children 2 --parents60-live 1 --csv tax.csv

Dependencies: none (standard library)
"""
import argparse
import csv

BANDS = [(50000, 0.02), (50000, 0.06), (50000, 0.10), (50000, 0.14)]
TOP_RATE = 0.17
STD_LOW, STD_HIGH, STD_THRESHOLD = 0.15, 0.16, 5_000_000
MPF_CAP = 18000
A = {"basic": 132000, "married": 264000, "single_parent": 132000, "child": 130000,
     "newborn": 130000, "parent60": 50000, "parent55": 25000, "disabled": 75000,
     "disabled_dep": 75000}


def progressive(nci):
    tax, left = 0.0, max(nci, 0)
    for width, rate in BANDS:
        part = min(left, width)
        tax += part * rate
        left -= part
    return round(tax + left * TOP_RATE, 2)


def standard(net_income):
    ni = max(net_income, 0)
    return round(min(ni, STD_THRESHOLD) * STD_LOW + max(ni - STD_THRESHOLD, 0) * STD_HIGH, 2)


def main():
    ap = argparse.ArgumentParser(description="HK salaries tax estimate (2025/26 rates)")
    ap.add_argument("income", type=float)
    ap.add_argument("--mpf", type=float, default=0)
    ap.add_argument("--deductions", type=float, default=0)
    ap.add_argument("--married", action="store_true", help="married person's allowance (spouse has no income / joint)")
    ap.add_argument("--single-parent", action="store_true")
    ap.add_argument("--children", type=int, default=0)
    ap.add_argument("--newborn", type=int, default=0)
    ap.add_argument("--parents60", type=int, default=0)
    ap.add_argument("--parents60-live", type=int, default=0, help="60+ and living with you")
    ap.add_argument("--parents55", type=int, default=0)
    ap.add_argument("--parents55-live", type=int, default=0)
    ap.add_argument("--disabled", action="store_true")
    ap.add_argument("--disabled-dependants", type=int, default=0)
    ap.add_argument("--reduction-pct", type=float, default=0, help="one-off reduction %% (2025/26: not announced)")
    ap.add_argument("--reduction-cap", type=float, default=0)
    ap.add_argument("--csv")
    a = ap.parse_args()
    mpf = min(a.mpf, MPF_CAP)
    net_income = a.income - mpf - a.deductions
    allow = [("Basic / married", A["married"] if a.married else A["basic"]),
             ("Single parent", A["single_parent"] if a.single_parent else 0),
             ("Child", A["child"] * a.children), ("Child (year of birth)", A["newborn"] * a.newborn),
             ("Dependent parent 60+", A["parent60"] * (a.parents60 + a.parents60_live)),
             ("Dependent parent 60+ living with you", A["parent60"] * a.parents60_live),
             ("Dependent parent 55-59", A["parent55"] * (a.parents55 + a.parents55_live)),
             ("Dependent parent 55-59 living with you", A["parent55"] * a.parents55_live),
             ("Personal disability", A["disabled"] if a.disabled else 0),
             ("Disabled dependant", A["disabled_dep"] * a.disabled_dependants)]
    total_allow = sum(v for _, v in allow)
    nci = max(net_income - total_allow, 0)
    prog, std = progressive(nci), standard(net_income)
    tax = min(prog, std)
    basis = "progressive" if prog <= std else "standard rate"
    red = round(min(tax * a.reduction_pct / 100, a.reduction_cap), 2) if a.reduction_pct else 0.0
    payable = round(tax - red, 2)
    lines = [("Assessable income", a.income), ("Less MPF (capped 18,000)", -mpf),
             ("Less other deductions", -a.deductions), ("Net income", net_income)]
    lines += [(f"Allowance: {k}", -v) for k, v in allow if v]
    lines += [("Net chargeable income", nci), ("Tax at progressive rates", prog),
              ("Tax at standard rate", std), (f"Tax charged ({basis}, the lower)", tax),
              ("Less one-off reduction", -red), ("Tax payable", payable)]
    w = max(len(k) for k, _ in lines)
    for k, v in lines:
        print(f"{k:<{w}}  {v:>15,.2f}")
    if a.csv:
        with open(a.csv, "w", newline="", encoding="utf-8-sig") as fh:
            cw = csv.writer(fh)
            cw.writerow(["Item", "HKD"])
            cw.writerows(lines)
        print(f"saved {a.csv}")


if __name__ == "__main__":
    main()
