# 會計科目表 (COA) 健康檢查

- **檔案路徑**：`store/tax_finance/coa_health_check.py`
- **分類**：💰 稅務 / 財務
- **規模**：270 行 · 13046 bytes · 更新時間 `2026-12-22 11:24`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
列出長期冇使用、名稱相似、編號不規則同狀態停用但仍有餘額嘅科目。

> **程式碼內註解（Docstring）**：
> 會計科目表 (COA) 健康檢查 (covers n300_py_150)
> 
> 列出長期冇使用、名稱相似、編號不規則同狀態停用但仍有餘額嘅科目。
> 
> Input :
>     --coa        科目表，欄位：Account、Name，可加 Type、Status（必填）
>     --activity   科目交易或餘額表，欄位：Account，可加 Date、Amount（餘額或交易金額）
>     --months     幾多個月冇交易當作冇使用（預設 12）
>     --similar    名稱相似度門檻（預設 0.85）
>     --inactive   停用狀態（預設 Inactive;Blocked;停用）
>     --asof       計至邊日（留空就係今日）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     COA_Health.xlsx，工作表：Issues、Similar Names、Summary
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python coa_health_check.py --coa coa.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--coa`，必須）
- 科目表，欄位：Account、Name，可加 Type、Status

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Account | 必填 | 科目、科目編號 |
| Name | 必填 | 姓名、名稱 |
| Type | 可選 | 類型 |
| Status | 可選 | 狀態 |

**2. 第一張工作表（名稱任意）**（參數 `--activity`，可選）
- 科目交易或餘額表，欄位：Account，可加 Date、Amount（餘額或交易金額）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Account | 必填 | 科目、科目編號 |
| Date | 可選 | 日期 |
| Amount | 可選 | 金額 |

**唔同名點算**：欄名唔同：填 --map，例如 Account=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- `df.to_excel()` 輸出報表或檔案
- `pd.ExcelWriter()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `openpyxl` — 讀寫與格式化 Excel (.xlsx) 工作簿
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `collections`, `datetime`, `difflib`, `itertools`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--coa` | `-` | 科目表，欄位：Account、Name，可加 Type、Status（必填） |
| `--activity` | `-` | 科目交易或餘額表，欄位：Account，可加 Date、Amount（餘額或交易金額） |
| `--months` | `12` | 幾多個月冇交易當作冇使用 |
| `--similar` | `0.85` | 名稱相似度門檻 |
| `--inactive` | `Inactive;Blocked;停用` | 停用狀態 |
| `--asof` | `-` | 計至邊日（留空就係今日） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 49 行）
- 函式 `def txt(v)`（第 54 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 63 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 106 行）
- 函式 `def num(series)`（第 110 行） — 文字數字轉數值，支援 1,234.50、(20.00) 同 20-。
- 函式 `def day(series)`（第 125 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def many(v)`（第 138 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 143 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 155 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 195 行）
- 函式 `def main()`（第 249 行）

## 執行方式
```powershell
python store/tax_finance/coa_health_check.py --coa <值> --activity <值>
```
