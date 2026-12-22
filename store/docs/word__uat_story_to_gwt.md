# 用戶故事轉 Given-When-Then 格式

- **檔案路徑**：`store/word/uat_story_to_gwt.py`
- **分類**：📝 Word / 文件
- **規模**：148 行 · 6843 bytes · 更新時間 `2026-12-22 11:06`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
將用戶故事表轉成 Given-When-Then 段落，輸出 Word 初稿俾業務用戶審閱。

> **程式碼內註解（Docstring）**：
> 用戶故事轉 Given-When-Then 格式 (covers n300_py_013)
> 
> 將用戶故事表轉成 Given-When-Then 段落，輸出 Word 初稿俾業務用戶審閱。
> 
> Input :
>     --stories    用戶故事表，欄位：ID、Role、Action、Benefit，可加 Criteria（每行一條驗收條件）（必填）
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     UAT_GWT.docx，每個故事有 Given / When / Then 初稿
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python uat_story_to_gwt.py --stories stories.xlsx
> 
> Dependencies: pandas, openpyxl, python-docx

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--stories`，必須）
- 用戶故事表，欄位：ID、Role、Action、Benefit，可加 Criteria（每行一條驗收條件）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| ID | 必填 | 編號、Req ID、需求編號、Requirement ID |
| Role | 必填 | 角色 |
| Action | 必填 | - |
| Benefit | 可選 | - |
| Criteria | 可選 | - |

**唔同名點算**：欄名唔同：填 --map，例如 ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `docx` — 讀寫 Word (.docx) 報表
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `os`, `pathlib`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--stories` | `-` | 用戶故事表，欄位：ID、Role、Action、Benefit，可加 Criteria（每行一條驗收條件）（必填） |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 40 行）
- 函式 `def txt(v)`（第 45 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 54 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def out_path(out, src, name)`（第 97 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def run(a)`（第 109 行）
- 函式 `def main()`（第 132 行）

## 執行方式
```powershell
python store/word/uat_story_to_gwt.py --stories <值> --map <值>
```
