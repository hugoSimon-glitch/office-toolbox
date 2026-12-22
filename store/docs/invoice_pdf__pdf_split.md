# PDF 按 Excel 頁碼表拆分

- **檔案路徑**：`store/invoice_pdf/pdf_split.py`
- **分類**：🧾 發票 / PDF
- **規模**：103 行 · 4077 bytes · 更新時間 `2026-12-20 05:40`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
由 Workspace 工作區發佈嘅自訂會計腳本。

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 產生 / 匯出 Excel (.xlsx) 報表
- 處理 PDF 單據或月結單

## 要準備嘅工作表同欄位對照

**1. Main**（必須）
- 按欄位次序讀，標題文字唔拘，由第 2 列開始；Excel 檔名喺程式最底 EXCEL_FILE 改

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| A 欄 輸出檔名 | 可選 | - |
| B 欄 開始頁 | 必填 | - |
| C 欄 結束頁 | 必填 | - |

**2. 唔係工作表**（必須）
- 要拆分嘅 PDF；檔名喺程式最底 SOURCE_PDF 改

**唔同名點算**：按欄位次序讀，標題文字唔拘；工作表名要一樣

## 輸入與輸出
**讀取 / 輸入來源**：
- `openpyxl.load_workbook()` 讀取資料檔
**寫入 / 輸出結果**：
- `open(..., mode='w/a')` 寫入文字/檔案

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pypdf` — 讀取、合併或分拆 PDF 檔案
- **Python 標準庫**：`os`

## 程式結構
- 函式 `def split_pdf_from_excel(excel_path, pdf_path, output_dir)`（第 5 行） — 指定 Main 工作表 + 純 openpyxl 暴力讀取版

## 執行方式
```powershell
python store/invoice_pdf/pdf_split.py
```
