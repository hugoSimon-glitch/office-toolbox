# PDF 加密 / 解除密碼

- **檔案路徑**：`store/invoice_pdf/pdf_password.py`
- **分類**：🧾 發票 / PDF
- **規模**：92 行 · 3476 bytes · 更新時間 `2026-12-20 16:43`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
用 AES-256 加開啟密碼，或者用你已知嘅密碼解除加密。

> **程式碼內註解（Docstring）**：
> PDF 加密 / 解除密碼
> 
> 輸入：--pdf 一份 PDF（放喺 data_in）；--password 密碼；--unlock 解除密碼（要知道原密碼，程式唔會破解）。
> 輸出：<檔名>_locked.pdf 或者 <檔名>_unlocked.pdf，原檔唔會改動。
> 注意：忘記密碼係冇得救返；密碼唔好同檔案放喺同一封電郵。
>       由工具箱介面執行時，密碼唔會存入「上次參數」。
> 
> 例子
>     python pdf_password.py --pdf payslip.pdf --password ********
>     python pdf_password.py --pdf statement.pdf --password ******** --unlock
> 
> 套件：已包括喺 requirements.txt。

**自動推斷主要動作**：
- 處理 PDF 單據或月結單

## 要準備嘅工作表同欄位對照

**1. 唔係工作表**（參數 `--pdf`，必須）
- 一份 PDF

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
**寫入 / 輸出結果**：
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `pypdf` — 讀取、合併或分拆 PDF 檔案
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--pdf` | `-` | 來源 PDF 檔名 |
| `--password` | `-` | 密碼（唔會儲存） |
| `--unlock` | `-` | 解除密碼（留空 = 加密） |
| `--out` | `-` | 輸出名稱 |

## 程式結構
- 函式 `def fail(msg)`（第 24 行）
- 函式 `def new_path(src, name, out)`（第 29 行） — 輸出位置：--out，否則 PYSTORE_DATA_OUT，否則輸入檔隔離。已有同名就加 (2)，絕不覆寫。
- 函式 `def open_pdf(path)`（第 40 行）
- 函式 `def main()`（第 53 行）

## 自動檢查注意點
- ⚠️ 包含刪除檔案/資料夾操作（`out.unlink`），請小心使用。

## 執行方式
```powershell
python store/invoice_pdf/pdf_password.py --pdf <值> --password <值>
```
