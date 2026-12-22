# 介面傳送與接收數量核對

- **檔案路徑**：`store/automation/iface_send_receive.py`
- **分類**：⚙️ 自動歸檔 / 提醒
- **規模**：223 行 · 11294 bytes · 更新時間 `2026-12-22 11:09`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
將來源傳送紀錄同目標接收紀錄按訊息編號配對，列出遺失、重複同延遲訊息。

> **程式碼內註解（Docstring）**：
> 介面傳送與接收數量核對 (covers n300_py_084)
> 
> 將來源傳送紀錄同目標接收紀錄按訊息編號配對，列出遺失、重複同延遲訊息。
> 
> Input :
>     --sent       來源傳送紀錄，欄位：Message ID、Time，可加 Type（必填）
>     --received   目標接收紀錄，欄位：Message ID、Time，可加 Status（必填）
>     --max-minutes 超過幾多分鐘當作延遲（預設 15）
>     --errors     視為失敗嘅接收狀態（預設 Error;Failed;Rejected;失敗）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Interface_Match.xlsx，工作表：Issues、All、By Type
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python iface_send_receive.py --sent sent --received received
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--sent`，必須）
- 來源傳送紀錄，欄位：Message ID、Time，可加 Type

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Message ID | 必填 | - |
| Time | 必填 | - |
| Type | 可選 | 類型 |

**2. 第一張工作表（名稱任意）**（參數 `--received`，必須）
- 目標接收紀錄，欄位：Message ID、Time，可加 Status

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Message ID | 必填 | - |
| Time | 必填 | - |
| Status | 可選 | 狀態 |

**唔同名點算**：欄名唔同：填 --map，例如 Message ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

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
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--sent` | `-` | 來源傳送紀錄，欄位：Message ID、Time，可加 Type（必填） |
| `--received` | `-` | 目標接收紀錄，欄位：Message ID、Time，可加 Status（必填） |
| `--max-minutes` | `15` | 超過幾多分鐘當作延遲 |
| `--errors` | `Error;Failed;Rejected;失敗` | 視為失敗嘅接收狀態 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 44 行）
- 函式 `def txt(v)`（第 49 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 58 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def key(series)`（第 101 行）
- 函式 `def day(series)`（第 105 行） — 日期：先認 2026-12-31，再認日先行 31/12/2026。
- 函式 `def many(v)`（第 118 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 123 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 135 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 175 行）
- 函式 `def main()`（第 204 行）

## 執行方式
```powershell
python store/automation/iface_send_receive.py --sent <值> --received <值>
```
