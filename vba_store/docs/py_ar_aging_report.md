# 應收帳款帳齡分析表 (AR Aging 0-30 / 31-60 / 61-90 / 90+)

> Python 自動分析報告（2026-12-20）

- 檔案：`python/store/excel/ar_aging_report.py`
- 簡介：讀取未收發票 Excel/CSV，按截止日期自動分組到 Current / 1-30 / 31-60 / 61-90 / 90+ 日區間，並按客戶匯總輸出雙工作表 Excel。
- 依賴套件：pandas, openpyxl

## 自動偵測行為
- 使用 pandas 進行表格/財務資料處理與匯總
- 讀寫 Excel (.xlsx) 檔案
- 讀寫 CSV 檔案
- 支援命令列參數 (--flag) 靈活調用