# 供應商缺陷回覆檔對照更新

- **檔案路徑**：`store/excel/defect_vendor_reply.py`
- **分類**：📊 Excel / 對數
- **規模**：203 行 · 9967 bytes · 更新時間 `2026-12-22 11:08`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
讀取供應商交回 Excel，按編號比較狀態同備註，產生待更新清單並標示雙方唔一致項目。

> **程式碼內註解（Docstring）**：
> 供應商缺陷回覆檔對照更新 (covers n300_py_060)
> 
> 讀取供應商交回 Excel，按編號比較狀態同備註，產生待更新清單並標示雙方唔一致項目。
> 
> Input :
>     --master     我方缺陷表，欄位：Defect ID、Status，可加 Remark（必填）
>     --reply      供應商回覆檔，欄位：Defect ID、Status，可加 Remark（必填）
>     --compare    另外要比較嘅欄位，用 ; 分隔，例如 Version;Due Date
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Vendor_Reply_Check.xlsx，工作表：Differences、Vendor Only、No Reply；唔會改動主表
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python defect_vendor_reply.py --master master.xlsx --reply reply.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--master`，必須）
- --compare 填咗嘅欄都要有

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Defect ID | 必填 | 缺陷編號、Bug ID、Issue Key |
| Status | 必填 | 狀態 |
| Remark | 可選 | - |

**2. 第一張工作表（名稱任意）**（參數 `--reply`，必須）
- --compare 填咗嘅欄都要有

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Defect ID | 必填 | 缺陷編號、Bug ID、Issue Key |
| Status | 必填 | 狀態 |
| Remark | 可選 | - |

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
| `--master` | `-` | 我方缺陷表，欄位：Defect ID、Status，可加 Remark（必填） |
| `--reply` | `-` | 供應商回覆檔，欄位：Defect ID、Status，可加 Remark（必填） |
| `--compare` | `-` | 另外要比較嘅欄位，用 ; 分隔，例如 Version;Due Date |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 42 行）
- 函式 `def txt(v)`（第 47 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 56 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 99 行）
- 函式 `def many(v)`（第 103 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 108 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 120 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 160 行）
- 函式 `def main()`（第 185 行）

## 執行方式
```powershell
python store/excel/defect_vendor_reply.py --master <值> --reply <值>
```
