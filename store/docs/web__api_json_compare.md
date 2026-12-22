# JSON API 回應結構比較

- **檔案路徑**：`store/web/api_json_compare.py`
- **分類**：🌐 網頁 / 爬蟲
- **規模**：167 行 · 7163 bytes · 更新時間 `2026-12-22 11:09`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
比較預期同實際 JSON 樣本，列出缺少欄位、類型改變同新增欄位，唔需要連線。

> **程式碼內註解（Docstring）**：
> JSON API 回應結構比較 (covers n300_py_082)
> 
> 比較預期同實際 JSON 樣本，列出缺少欄位、類型改變同新增欄位，唔需要連線。
> 
> Input :
>     --expected   預期 JSON 檔（必填）
>     --actual     實際 JSON 檔（必填）
>     --values     同時比較值（唔填就只比較結構同類型）
>     --ignore     忽略路徑，用 ; 分隔，例如 $.timestamp;$.items[].id
> Output:
>     JSON_Compare.xlsx，列出路徑同差異；陣列會檢查每一個項目
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python api_json_compare.py --expected expected.xlsx --actual actual.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--expected`，必須）
- 預期 JSON 檔

**2. 唔係工作表**（參數 `--actual`，必須）
- 實際 JSON 檔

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
- **Python 標準庫**：`argparse`, `json`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--expected` | `-` | 預期 JSON 檔（必填） |
| `--actual` | `-` | 實際 JSON 檔（必填） |
| `--values` | `-` | 同時比較值（唔填就只比較結構同類型） |
| `--ignore` | `-` | 忽略路徑，用 ; 分隔，例如 $.timestamp;$.items[].id |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 29 行）
- 函式 `def txt(v)`（第 34 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def many(v)`（第 43 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 48 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 60 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 100 行）
- 函式 `def main()`（第 150 行）

## 執行方式
```powershell
python store/web/api_json_compare.py --expected <值> --actual <值>
```
