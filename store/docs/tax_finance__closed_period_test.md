# 期間關閉後入帳測試分析

- **檔案路徑**：`store/tax_finance/closed_period_test.py`
- **分類**：💰 稅務 / 財務
- **規模**：215 行 · 11166 bytes · 更新時間 `2026-12-22 11:10`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
用期間狀態表核對入帳時間同會計日期，列出喺已關閉期間成功入帳嘅交易。

> **程式碼內註解（Docstring）**：
> 期間關閉後入帳測試分析 (covers n300_py_099)
> 
> 用期間狀態表核對入帳時間同會計日期，列出喺已關閉期間成功入帳嘅交易。
> 
> Input :
>     --txns       入帳紀錄表，欄位：Document、Posting Date（會計日期）、Created（實際入帳時間），可加 Company、User、Module（必填）
>     --periods    期間狀態表，欄位：Period（例如 2026-01）、Closed（關閉時間，未關就留空），可加 Reopened、Company（必填）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Closed_Period_Check.xlsx，工作表：Violations、Summary
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python closed_period_test.py --txns txns.xlsx --periods periods.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--txns`，必須）
- 入帳紀錄表，欄位：Document、Posting Date（會計日期）、Created（實際入帳時間），可加 Company、User、Module

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Document | 必填 | - |
| Posting Date | 必填 | - |
| Created | 必填 | 開單日期、Created Date |
| Company | 可選 | 公司 |
| User | 可選 | 用戶、使用者 |
| Module | 可選 | 模組、功能模組 |

**2. 第一張工作表（名稱任意）**（參數 `--periods`，必須）
- 期間狀態表，欄位：Period（例如 2026-01）、Closed（關閉時間，未關就留空），可加 Reopened、Company

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Period | 必填 | - |
| Closed | 必填 | 關閉日期、Closed Date |
| Reopened | 可選 | - |
| Company | 可選 | 公司 |

**唔同名點算**：欄名唔同：填 --map，例如 Document=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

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
- **Python 標準庫**：`argparse`, `collections`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--txns` | `-` | 入帳紀錄表，欄位：Document、Posting Date（會計日期）、Created（實際入帳時間），可加 Company、User、Module（必填） |
| `--periods` | `-` | 期間狀態表，欄位：Period（例如 2026-01）、Closed（關閉時間，未關就留空），可加 Reopened、Company（必填） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 43 行）
- 函式 `def txt(v)`（第 48 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 57 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def day(series)`（第 100 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def out_path(out, src, name)`（第 113 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 125 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 165 行）
- 函式 `def main()`（第 198 行）

## 執行方式
```powershell
python store/tax_finance/closed_period_test.py --txns <值> --periods <值>
```
