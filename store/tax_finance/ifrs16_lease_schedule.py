#!/usr/bin/env python3
"""IFRS 16 租賃負債與使用權資產攤銷表 (covers py2_acc_01)

Builds the lease liability and right-of-use (ROU) asset schedule for one lease.

Input : command-line lease terms (no input file needed)
          --payment   fixed payment per period (HKD)
          --months    lease term in months
          --rate      annual discount rate (incremental borrowing rate), e.g. 5 for 5%
          --start     commencement date YYYY-MM-DD
          --timing    arrears (paid at month end, default) or advance (paid at month start)
          --idc       initial direct costs added to ROU (optional)
          --prepaid   lease payments made before commencement, added to ROU (optional)
          --incentive lease incentives received, deducted from ROU (optional)
        Monthly rate = annual rate / 12 (use --effective for (1+r)^(1/12)-1).
Output: Excel with
          "Summary"   initial liability, initial ROU, total interest, total depreciation
          "Liability" month, opening, interest, payment, closing
          "ROU"       month, opening NBV, depreciation (straight-line over term), closing NBV
          "Journal"   initial recognition entry + monthly entries summarised by year
        The last period's interest is adjusted so the liability ends at exactly 0.00.

Example
    python ifrs16_lease_schedule.py --payment 50000 --months 36 --rate 5 --start 2026-01-01
    python ifrs16_lease_schedule.py --payment 50000 --months 36 --rate 5 --start 2026-01-01 --timing advance --idc 20000 --out lease_shop.xlsx

Dependencies: pandas, openpyxl
"""
import argparse
from datetime import date
from pathlib import Path

import pandas as pd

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


def add_months(d, n):
    y, m = divmod(d.month - 1 + n, 12)
    return date(d.year + y, m + 1, 1)


def build(payment, months, annual_rate, start, timing, idc, prepaid, incentive, effective):
    r = (1 + annual_rate) ** (1 / 12) - 1 if effective else annual_rate / 12
    if r == 0:
        pv = payment * months
    else:
        pv = payment * (1 - (1 + r) ** -months) / r
        if timing == "advance":
            pv *= (1 + r)
    pv = round(pv, 2)
    rows = []
    bal = pv
    for i in range(1, months + 1):
        opening = bal
        if timing == "advance":
            after_pay = opening - payment
            interest = round(after_pay * r, 2)
            closing = round(after_pay + interest, 2)
        else:
            interest = round(opening * r, 2)
            closing = round(opening + interest - payment, 2)
        if i == months:  # clear rounding residue into last interest
            interest = round(interest - closing, 2)
            closing = 0.0
        rows.append({"Period": i, "Month": add_months(start, i - 1).strftime("%Y-%m"),
                     "Opening": round(opening, 2), "Interest": interest,
                     "Payment": payment, "Closing": closing})
        bal = closing
    liab = pd.DataFrame(rows)
    rou0 = round(pv + idc + prepaid - incentive, 2)
    dep = round(rou0 / months, 2)
    rrows = []
    nbv = rou0
    for i in range(1, months + 1):
        d = dep if i < months else round(nbv, 2)
        rrows.append({"Period": i, "Month": liab.loc[i - 1, "Month"], "Opening NBV": round(nbv, 2),
                      "Depreciation": d, "Closing NBV": round(nbv - d, 2)})
        nbv = round(nbv - d, 2)
    rou = pd.DataFrame(rrows)
    return pv, rou0, liab, rou


def main():
    ap = argparse.ArgumentParser(description="IFRS 16 lease schedule")
    ap.add_argument("--payment", type=float, required=True)
    ap.add_argument("--months", type=int, required=True)
    ap.add_argument("--rate", type=float, required=True, help="annual %%, e.g. 5")
    ap.add_argument("--start", required=True, help="YYYY-MM-DD")
    ap.add_argument("--timing", choices=["arrears", "advance"], default="arrears")
    ap.add_argument("--idc", type=float, default=0.0)
    ap.add_argument("--prepaid", type=float, default=0.0)
    ap.add_argument("--incentive", type=float, default=0.0)
    ap.add_argument("--effective", action="store_true", help="monthly rate = (1+r)^(1/12)-1")
    ap.add_argument("--out", default="ifrs16_schedule.xlsx")
    a = ap.parse_args()
    start = date.fromisoformat(a.start)
    pv, rou0, liab, rou = build(a.payment, a.months, a.rate / 100, start,
                                a.timing, a.idc, a.prepaid, a.incentive, a.effective)
    liab["Year"] = liab["Month"].str[:4]
    rou["Year"] = rou["Month"].str[:4]
    by_year = liab.groupby("Year").agg(Interest=("Interest", "sum"), Payment=("Payment", "sum")).join(
        rou.groupby("Year").agg(Depreciation=("Depreciation", "sum"))).reset_index()
    journal = [{"Entry": "Initial recognition", "Dr/Cr": "Dr", "Account": "Right-of-use asset", "Amount": rou0},
               {"Entry": "Initial recognition", "Dr/Cr": "Cr", "Account": "Lease liability", "Amount": pv}]
    other = round(rou0 - pv, 2)
    if other:
        journal.append({"Entry": "Initial recognition", "Dr/Cr": "Cr" if other > 0 else "Dr",
                        "Account": "Cash / accruals (IDC, prepaid, incentives)", "Amount": abs(other)})
    for _, y in by_year.iterrows():
        e = f"Year {y['Year']}"
        journal += [
            {"Entry": e, "Dr/Cr": "Dr", "Account": "Interest expense on lease", "Amount": round(y["Interest"], 2)},
            {"Entry": e, "Dr/Cr": "Dr", "Account": "Lease liability", "Amount": round(y["Payment"] - y["Interest"], 2)},
            {"Entry": e, "Dr/Cr": "Cr", "Account": "Cash", "Amount": round(y["Payment"], 2)},
            {"Entry": e, "Dr/Cr": "Dr", "Account": "Depreciation - ROU asset", "Amount": round(y["Depreciation"], 2)},
            {"Entry": e, "Dr/Cr": "Cr", "Account": "Accumulated depreciation - ROU", "Amount": round(y["Depreciation"], 2)},
        ]
    summary = pd.DataFrame([
        {"Item": "Initial lease liability (PV of payments)", "Amount": pv},
        {"Item": "Initial ROU asset", "Amount": rou0},
        {"Item": "Total payments", "Amount": round(a.payment * a.months, 2)},
        {"Item": "Total interest", "Amount": round(liab["Interest"].sum(), 2)},
        {"Item": "Total depreciation", "Amount": round(rou["Depreciation"].sum(), 2)},
        {"Item": "Monthly discount rate", "Amount": round(((1 + a.rate / 100) ** (1 / 12) - 1) if a.effective else a.rate / 1200, 8)},
    ])
    money = ("Amount", "Opening", "Interest", "Payment", "Closing", "Opening NBV", "Depreciation", "Closing NBV")
    save_excel({"Summary": summary, "Liability": liab.drop(columns="Year"), "ROU": rou.drop(columns="Year"),
                "By year": by_year, "Journal": pd.DataFrame(journal)}, a.out, money_cols=money)
    print(f"Liability {pv:,.2f}  ROU {rou0:,.2f}  interest {liab['Interest'].sum():,.2f} -> {a.out}")


if __name__ == "__main__":
    main()
