# 批量合併 Excel / CSV

- **檔案路徑**：`store/excel/excel_merger.py`
- **分類**：📊 Excel / 對數
- **規模**：49 行 · 1572 bytes · 更新時間 `2026-12-20 02:42`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
一鍵將 workspace/data_in 入面所有 .xlsx / .csv 檔案合併成一份總表（自動加上來源檔名欄位），輸出到 data_out/merged_result.xlsx。

> **程式碼內註解（Docstring）**：
> 批量合併 Excel / CSV 檔案
> 依賴：pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 每個檔案嘅第一張工作表（名稱任意）**（必須）
- 合併成個 workspace/data_in 嘅 Excel / CSV；每份只讀第一張工作表，欄名一樣先會排埋同一欄

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
- 環境變數 `PYSTORE_DATA_IN`（`workspace/data_in/`）
**寫入 / 輸出結果**：
- `merged.to_excel()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `os`, `pathlib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--output` | `merged_result.xlsx` | - |

## 程式結構
- 函式 `def main()`（第 15 行）

## 執行方式
```powershell
python store/excel/excel_merger.py --output <值>
```
