"""應收帳款帳齡分析表 (AR Aging 0-30 / 31-60 / 61-90 / 90+)。

讀取 PYSTORE_DATA_IN 內嘅未收發票 Excel/CSV，按截止日期自動分組到
Current / 0-30 / 31-60 / 61-90 / 90+ 日區間，並輸出客戶匯總同明細至
PYSTORE_DATA_OUT/ar_aging_report.xlsx。
"""

import argparse
import os
import sys
from datetime import datetime
from pathlib import Path

import pandas as pd


def classify_bucket(days_overdue: int) -> str:
    if days_overdue <= 0:
        return "Current"
    if days_overdue <= 30:
        return "1-30 Days"
    if days_overdue <= 60:
        return "31-60 Days"
    if days_overdue <= 90:
        return "61-90 Days"
    return "90+ Days"


def main() -> None:
    parser = argparse.ArgumentParser(description="AR Aging 0-30 / 31-60 / 61-90 / 90+ 分析工具")
    parser.add_argument("--file", default="", help="未收發票檔名（放於 data_in）")
    parser.add_argument("--customer", default="Customer", help="客戶名稱欄位")
    parser.add_argument("--date", default="DueDate", help="到期日 / 發票日期欄位")
    parser.add_argument("--amount", default="Amount", help="未收金額欄位")
    parser.add_argument("--cutoff", default=datetime.today().strftime("%Y-%m-%d"), help="截止日期 YYYY-MM-DD")
    parser.add_argument("--output", default="ar_aging_report.xlsx", help="輸出檔名")
    args = parser.parse_args()

    in_dir = Path(os.environ.get("PYSTORE_DATA_IN", "workspace/data_in"))
    out_dir = Path(os.environ.get("PYSTORE_DATA_OUT", "workspace/data_out"))
    out_dir.mkdir(parents=True, exist_ok=True)

    if not args.file:
        candidates = sorted(list(in_dir.glob("*.xlsx")) + list(in_dir.glob("*.csv")))
        if not candidates:
            print(f"[錯誤] {in_dir} 找不到任何 .xlsx 或 .csv 檔案。")
            sys.exit(1)
        src_path = candidates[0]
    else:
        src_path = in_dir / args.file

    if not src_path.exists():
        print(f"[錯誤] 找不到輸入檔案：{src_path}")
        sys.exit(1)

    try:
        df = pd.read_csv(src_path) if src_path.suffix.lower() == ".csv" else pd.read_excel(src_path)
    except Exception as exc:
        print(f"[錯誤] 讀取檔案失敗：{exc}")
        sys.exit(1)

    missing = [c for c in (args.customer, args.date, args.amount) if c not in df.columns]
    if missing:
        print(f"[錯誤] 缺少必要欄位：{', '.join(missing)}（現有欄位：{', '.join(map(str, df.columns))}）")
        sys.exit(1)

    try:
        cutoff_dt = pd.to_datetime(args.cutoff)
    except Exception:
        print(f"[錯誤] 截止日期格式不正確：{args.cutoff}，請用 YYYY-MM-DD。")
        sys.exit(1)

    df = df.copy()
    df[args.date] = pd.to_datetime(df[args.date], errors="coerce")
    df[args.amount] = pd.to_numeric(df[args.amount], errors="coerce").fillna(0.0).round(2)
    df["Days_Overdue"] = (cutoff_dt - df[args.date]).dt.days.fillna(0).astype(int)
    df["Aging_Bucket"] = df["Days_Overdue"].apply(classify_bucket)

    bucket_order = ["Current", "1-30 Days", "31-60 Days", "61-90 Days", "90+ Days"]
    pivot = (
        df.pivot_table(index=args.customer, columns="Aging_Bucket", values=args.amount, aggfunc="sum", fill_value=0.0)
        .reindex(columns=bucket_order, fill_value=0.0)
    )
    pivot["Total"] = pivot.sum(axis=1).round(2)
    pivot = pivot.reset_index()

    out_path = out_dir / args.output
    try:
        with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
            pivot.to_excel(writer, sheet_name="Customer_Summary", index=False)
            df.to_excel(writer, sheet_name="Invoice_Detail", index=False)
    except Exception as exc:
        print(f"[錯誤] 寫出 Excel 失敗：{exc}")
        sys.exit(1)

    total_ar = float(df[args.amount].sum())
    overdue_90 = float(df.loc[df["Aging_Bucket"] == "90+ Days", args.amount].sum())
    print(f"完成 AR Aging 分析！輸入：{src_path.name}（Cutoff: {args.cutoff}）")
    print(f"總筆數：{len(df)} | 總客戶數：{pivot[args.customer].nunique()}")
    print(f"應收總額：{total_ar:,.2f} | 90+ 日逾期：{overdue_90:,.2f}")
    print(f"輸出檔案：{out_path}")


if __name__ == "__main__":
    main()
