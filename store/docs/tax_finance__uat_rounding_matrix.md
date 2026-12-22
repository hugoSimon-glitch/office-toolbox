# 折扣與稅額捨入測試資料矩陣

- **檔案路徑**：`store/tax_finance/uat_rounding_matrix.py`
- **分類**：💰 稅務 / 財務
- **規模**：138 行 · 6500 bytes · 更新時間 `2026-12-22 11:06`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
產生容易出現一仙差額嘅數量、單價、折扣同稅率組合，並列出逐行同整單捨入結果。

> **程式碼內註解（Docstring）**：
> 折扣與稅額捨入測試資料矩陣 (covers n300_py_029)
> 
> 產生容易出現一仙差額嘅數量、單價、折扣同稅率組合，並列出逐行同整單捨入結果。
> 
> Input :
>     --tax        稅率（百分比），用 ; 分隔（預設 5;8.25;10）
>     --discount   折扣（百分比），用 ; 分隔（預設 0;3;7.5）
>     --lines      每張單幾多行（預設 3）
>     --count      試算幾多張單去搵差額（預設 200）
>     --seed       隨機種子（預設 1）
> Output:
>     UAT_Rounding.xlsx，工作表：Invoices（逐行同整單捨入結果）、Lines
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_rounding_matrix.py
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

唔使準備檔案，填參數就得

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `decimal`, `os`, `pathlib`, `random`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--tax` | `5;8.25;10` | 稅率（百分比），用 ; 分隔 |
| `--discount` | `0;3;7.5` | 折扣（百分比），用 ; 分隔 |
| `--lines` | `3` | 每張單幾多行 |
| `--count` | `200` | 試算幾多張單去搵差額 |
| `--seed` | `1` | 隨機種子 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 31 行）
- 函式 `def txt(v)`（第 36 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def many(v)`（第 45 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 50 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 62 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 102 行）
- 函式 `def main()`（第 123 行）

## 執行方式
```powershell
python store/tax_finance/uat_rounding_matrix.py --tax <值> --discount <值>
```
