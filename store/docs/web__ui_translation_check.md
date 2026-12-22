# 多語言畫面文字匯出檔檢查

- **檔案路徑**：`store/web/ui_translation_check.py`
- **分類**：🌐 網頁 / 爬蟲
- **規模**：216 行 · 10513 bytes · 更新時間 `2026-12-22 11:09`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
比較中英文翻譯檔，列出漏譯、變數標記唔一致、過長文字同繁簡混用。

> **程式碼內註解（Docstring）**：
> 多語言畫面文字匯出檔檢查 (covers n300_py_089)
> 
> 比較中英文翻譯檔，列出漏譯、變數標記唔一致、過長文字同繁簡混用。
> 
> Input :
>     --file       翻譯表，要有 Key 同各語言欄（必填）
>     --base       原文欄名（預設 EN）
>     --target     譯文欄名（預設 ZH）
>     --script     譯文應該用嘅字體：trad 繁體、simp 簡體、none 唔檢查（預設 trad）
>     --max-len    譯文最多字數（留空唔檢查）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Translation_Check.xlsx，列出漏譯、變數標記唔同、太長同繁簡混用
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python ui_translation_check.py --file file.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--file`，必須）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Key | 必填 | - |
| EN | 必填 | `--base` |
| ZH | 必填 | `--target` |

**唔同名點算**：欄名唔同：填 --map，例如 Key=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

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
- **Python 標準庫**：`argparse`, `collections`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--file` | `-` | 翻譯表，要有 Key 同各語言欄（必填） |
| `--base` | `EN` | 原文欄名 |
| `--target` | `ZH` | 譯文欄名 |
| `--script` | `trad` | 譯文應該用嘅字體：trad 繁體、simp 簡體、none 唔檢查 |
| `--max-len` | `-` | 譯文最多字數（留空唔檢查） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 45 行）
- 函式 `def txt(v)`（第 50 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 59 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 102 行）
- 函式 `def out_path(out, src, name)`（第 106 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 118 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 158 行）
- 函式 `def main()`（第 196 行）

## 執行方式
```powershell
python store/web/ui_translation_check.py --file <值> --base <值>
```
