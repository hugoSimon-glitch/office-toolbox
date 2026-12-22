# 缺陷描述完整度評分

- **檔案路徑**：`store/excel/defect_quality_score.py`
- **分類**：📊 Excel / 對數
- **規模**：183 行 · 9534 bytes · 更新時間 `2026-12-22 11:08`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
檢查有冇重現步驟、預期、實際、環境同證據，為每張單評分並列出要補嘅資料。

> **程式碼內註解（Docstring）**：
> 缺陷描述完整度評分 (covers n300_py_056)
> 
> 檢查有冇重現步驟、預期、實際、環境同證據，為每張單評分並列出要補嘅資料。
> 
> Input :
>     --defects    缺陷表，欄位：Defect ID、Title、Description，可加 Steps、Expected、Actual、Environment、Evidence、Severity、Reporter（必填）
>     --pass       合格分數（預設 70）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Defect_Quality.xlsx，工作表：Score（列明欠缺資料）、By Reporter
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python defect_quality_score.py --defects defects.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--defects`，必須）
- 缺陷表，欄位：Defect ID、Title、Description，可加 Steps、Expected、Actual、Environment、Evidence、Severity、Reporter

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Defect ID | 必填 | 缺陷編號、Bug ID、Issue Key |
| Title | 必填 | 標題、名稱、Summary |
| Description | 必填 | 描述、內容、說明 |
| Steps | 可選 | 步驟、測試步驟 |
| Expected | 可選 | 預期結果、Expected Result |
| Actual | 可選 | 實際結果、Actual Result |
| Environment | 可選 | - |
| Evidence | 可選 | - |
| Severity | 可選 | 嚴重程度 |
| Reporter | 可選 | - |

**唔同名點算**：欄名唔同：填 --map，例如 Defect ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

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
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--defects` | `-` | 缺陷表，欄位：Defect ID、Title、Description，可加 Steps、Expected、Actual、Environment、Evidence、Severity、Reporter（必填） |
| `--pass` | `70` | 合格分數 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 41 行）
- 函式 `def txt(v)`（第 46 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 55 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def out_path(out, src, name)`（第 98 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 110 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 150 行）
- 函式 `def main()`（第 166 行）

## 執行方式
```powershell
python store/excel/defect_quality_score.py --defects <值> --pass <值>
```
