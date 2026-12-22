# UAT 供應商主檔假資料產生器

- **檔案路徑**：`store/excel/uat_fake_vendors.py`
- **分類**：📊 Excel / 對數
- **規模**：114 行 · 5438 bytes · 更新時間 `2026-12-22 11:06`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
產生指定數量嘅虛構供應商，包括編號、名稱、付款條款、幣別同明顯屬測試用嘅戶口號碼，可設固定種子重現。

> **程式碼內註解（Docstring）**：
> UAT 供應商主檔假資料產生器 (covers n300_py_016)
> 
> 產生指定數量嘅虛構供應商，包括編號、名稱、付款條款、幣別同明顯屬測試用嘅戶口號碼，可設固定種子重現。
> 
> Input :
>     --count      要產生幾多個供應商（預設 50）
>     --seed       隨機種子，同一個數字會產生同一批資料（預設 1）
>     --prefix     供應商編號字首（預設 TESTV）
> Output:
>     UAT_Vendors.xlsx，全部名稱有 TEST 字眼，電郵用 example.com，戶口以 000 開頭
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_fake_vendors.py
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
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `random`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--count` | `50` | 要產生幾多個供應商 |
| `--seed` | `1` | 隨機種子，同一個數字會產生同一批資料 |
| `--prefix` | `TESTV` | 供應商編號字首 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 28 行）
- 函式 `def out_path(out, src, name)`（第 33 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 45 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 85 行）
- 函式 `def main()`（第 101 行）

## 執行方式
```powershell
python store/excel/uat_fake_vendors.py --count <值> --seed <值>
```
