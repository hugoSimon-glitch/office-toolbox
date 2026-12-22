# 正式資料抽樣並保留關聯關係

- **檔案路徑**：`store/database/uat_sample_with_links.py`
- **分類**：🗄️ 資料庫 / SQL
- **規模**：173 行 · 7804 bytes · 更新時間 `2026-12-22 11:06`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
由多張表抽取少量客戶同相關單據，保留主從關係並替換識別資料，輸出小型測試集。

> **程式碼內註解（Docstring）**：
> 正式資料抽樣並保留關聯關係 (covers n300_py_026)
> 
> 由多張表抽取少量客戶同相關單據，保留主從關係並替換識別資料，輸出小型測試集。
> 
> Input :
>     --book       多張表嘅 Excel，每張工作表一個資料表（必填）
>     --root       起點表名，例如 Customers（必填）
>     --links      關聯，格式 子表.欄=父表.欄，用 ; 分隔，例如 Invoices.CustID=Customers.CustID（必填）
>     --count      起點表抽幾多列（預設 20）
>     --mask       要替換嘅欄，格式 表.欄，用 ; 分隔
>     --seed       隨機種子（預設 1）
> Output:
>     UAT_Sample.xlsx，保留全部關聯資料；同一個原值會變同一個替代值
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_sample_with_links.py --book book.xlsx --root root.xlsx --links links.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 全部工作表（名稱任意）**（參數 `--book`，必須）
- 每張工作表＝一個資料表，名稱同欄名要同 --root、--links 填嘅一樣，例如 Invoices.CustID=Customers.CustID

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_excel()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--book` | `-` | 多張表嘅 Excel，每張工作表一個資料表（必填） |
| `--root` | `-` | 起點表名，例如 Customers（必填） |
| `--links` | `-` | 關聯，格式 子表.欄=父表.欄，用 ; 分隔，例如 Invoices.CustID=Customers.CustID（必填） |
| `--count` | `20` | 起點表抽幾多列 |
| `--mask` | `-` | 要替換嘅欄，格式 表.欄，用 ; 分隔 |
| `--seed` | `1` | 隨機種子 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 30 行）
- 函式 `def txt(v)`（第 35 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def key(series)`（第 44 行）
- 函式 `def many(v)`（第 48 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 53 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 65 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 105 行）
- 函式 `def main()`（第 154 行）

## 執行方式
```powershell
python store/database/uat_sample_with_links.py --book <值> --root <值>
```
