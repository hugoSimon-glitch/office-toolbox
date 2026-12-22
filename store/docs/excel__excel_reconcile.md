# Excel / CSV 雙表對數 (Reconciliation)

- **檔案路徑**：`store/excel/excel_reconcile.py`
- **分類**：📊 Excel / 對數
- **規模**：86 行 · 3536 bytes · 更新時間 `2026-12-20 02:42`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
比較兩份 Excel/CSV（例如 Bank Statement 同 GL 明細）嘅金額與編號，自動列出已配對、只喺表 A、只喺表 B、金額唔一致嘅差異報表到 data_out。

> **程式碼內註解（Docstring）**：
> Excel / CSV 雙表對數工具 (Reconciliation)
> 依賴：pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--file-a`，必須）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Ref | 必填 | `--key` |
| Amount | 必填 | `--amount` |

**2. 第一張工作表（名稱任意）**（參數 `--file-b`，必須）
- 欄名要同表 A 一樣

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Ref | 必填 | `--key` |
| Amount | 必填 | `--amount` |

**唔同名點算**：欄名唔同：填返表入面列明嘅欄名參數；冇參數嘅欄要將標題改成一樣。欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
- `pd.read_excel()` 讀取資料檔
- 環境變數 `PYSTORE_DATA_IN`（`workspace/data_in/`）
**寫入 / 輸出結果**：
- `pd.ExcelWriter()` 輸出報表或檔案
- `to_excel()` 輸出報表或檔案
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--file-a` | `-` | - |
| `--file-b` | `-` | - |
| `--key` | `Ref` | - |
| `--amount` | `Amount` | - |

## 程式結構
- 函式 `def load_table(path)`（第 16 行）
- 函式 `def main()`（第 22 行）

## 執行方式
```powershell
python store/excel/excel_reconcile.py --file-a <值> --file-b <值>
```
