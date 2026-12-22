#!/usr/bin/env python3
"""損益兩平點 Break-even 敏感度分析 (covers py2_acc_10)

Input : command-line figures (no file needed)
          --price  selling price per unit
          --vc     variable cost per unit
          --fc     fixed costs for the period
          --steps  % changes to test, default "-20,-10,-5,0,5,10,20"
          --target-profit optional profit target
Output: Excel with
          "Base"          contribution margin, CM ratio, break-even units and sales,
                          units for target profit, margin of safety (if --volume given)
          "Price x VC"    grid of break-even units when price and variable cost change
          "FC sensitivity" break-even units when fixed costs change
          "One-way"       effect of each driver alone (tornado-style table)
        Cells where price <= variable cost show "NO BE" (never breaks even).

Example
    python breakeven_sensitivity.py --price 120 --vc 70 --fc 500000
    python breakeven_sensitivity.py --price 120 --vc 70 --fc 500000 --volume 12000 --target-profit 100000

Dependencies: pandas, openpyxl
"""
import argparse
import math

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


def be_units(price, vc, fc, profit=0.0):
    cm = price - vc
    return math.ceil((fc + profit) / cm) if cm > 0 else "NO BE"


def main():
    ap = argparse.ArgumentParser(description="Break-even sensitivity")
    ap.add_argument("--price", type=float, required=True)
    ap.add_argument("--vc", type=float, required=True)
    ap.add_argument("--fc", type=float, required=True)
    ap.add_argument("--steps", default="-20,-10,-5,0,5,10,20")
    ap.add_argument("--volume", type=float, help="expected sales units, for margin of safety")
    ap.add_argument("--target-profit", type=float, default=0)
    ap.add_argument("--out", default="breakeven.xlsx")
    a = ap.parse_args()
    steps = [float(s) for s in a.steps.split(",")]
    cm = a.price - a.vc
    be = be_units(a.price, a.vc, a.fc)
    base = [{"Item": "Contribution margin per unit", "Value": round(cm, 2)},
            {"Item": "CM ratio", "Value": round(cm / a.price, 4) if a.price else 0},
            {"Item": "Break-even units", "Value": be},
            {"Item": "Break-even sales", "Value": round(be * a.price, 2) if isinstance(be, int) else "NO BE"}]
    if a.target_profit:
        u = be_units(a.price, a.vc, a.fc, a.target_profit)
        base.append({"Item": f"Units for profit {a.target_profit:,.0f}", "Value": u})
    if a.volume and isinstance(be, int):
        base += [{"Item": "Expected profit at volume", "Value": round(a.volume * cm - a.fc, 2)},
                 {"Item": "Margin of safety (units)", "Value": round(a.volume - be, 0)},
                 {"Item": "Margin of safety %", "Value": round((a.volume - be) / a.volume, 4)}]
    grid = {}
    for sv in steps:
        vc = a.vc * (1 + sv / 100)
        grid[f"VC {sv:+g}% ({vc:,.2f})"] = [be_units(a.price * (1 + sp / 100), vc, a.fc) for sp in steps]
    g = pd.DataFrame(grid)
    g.insert(0, "Price change", [f"{sp:+g}% ({a.price * (1 + sp / 100):,.2f})" for sp in steps])
    fc = pd.DataFrame([{"FC change": f"{s:+g}%", "Fixed costs": round(a.fc * (1 + s / 100), 2),
                        "Break-even units": be_units(a.price, a.vc, a.fc * (1 + s / 100))} for s in steps])
    one = []
    for name, f in [("Price", lambda s: be_units(a.price * (1 + s / 100), a.vc, a.fc)),
                    ("Variable cost", lambda s: be_units(a.price, a.vc * (1 + s / 100), a.fc)),
                    ("Fixed costs", lambda s: be_units(a.price, a.vc, a.fc * (1 + s / 100)))]:
        one.append({"Driver": name, **{f"{s:+g}%": f(s) for s in steps}})
    save_excel({"Base": pd.DataFrame(base), "Price x VC": g, "FC sensitivity": fc, "One-way": pd.DataFrame(one)},
               a.out, money_cols=("Fixed costs",))
    print(f"CM {cm:,.2f}/unit, break-even {be} units -> {a.out}")


if __name__ == "__main__":
    main()
