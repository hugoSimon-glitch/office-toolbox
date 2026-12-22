# 固定資產折舊計算表 (直線法 / 餘額遞減)

- **檔案路徑**：`store/tax_finance/depreciation_calc.py`
- **分類**：💰 稅務 / 財務
- **規模**：57 行 · 2121 bytes · 更新時間 `2026-12-20 02:42`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
輸入資產成本、殘值、使用年期同折舊方法，即時計出逐年折舊額、累計折舊同帳面淨值 (NBV)，並匯出 Excel 折舊表到 data_out。

> **程式碼內註解（Docstring）**：
> 固定資產折舊計算表（直線法 SL / 雙倍餘額遞減 DB）
> 依賴：pandas, openpyxl

**自動推斷主要動作**：
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

唔使準備檔案，填參數就得

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `os`, `pathlib`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--name` | `Office Asset` | - |
| `--cost` | `12000` | - |
| `--salvage` | `2000` | - |
| `--years` | `5` | - |
| `--method` | `sl` | - |

## 程式結構
- 函式 `def main()`（第 14 行）

## 執行方式
```powershell
python store/tax_finance/depreciation_calc.py --name <值> --cost <值>
```
