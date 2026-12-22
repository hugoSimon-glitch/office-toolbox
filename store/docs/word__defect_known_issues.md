# 已知問題清單自動產生

- **檔案路徑**：`store/word/defect_known_issues.py`
- **分類**：📝 Word / 文件
- **規模**：165 行 · 7691 bytes · 更新時間 `2026-12-22 11:08`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
由延後修復缺陷產生 Word 已知問題清單，包括影響、臨時處理方法同計劃修復版本。

> **程式碼內註解（Docstring）**：
> 已知問題清單自動產生 (covers n300_py_059)
> 
> 由延後修復缺陷產生 Word 已知問題清單，包括影響、臨時處理方法同計劃修復版本。
> 
> Input :
>     --defects    缺陷表，欄位：Defect ID、Title、Status、Severity，可加 Impact、Workaround、Target Version、Module、Owner（必填）
>     --status     要列入嘅狀態（預設 Deferred;延後;Won't-Fix;On-Hold）
>     --release    上線版本名稱
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     Known_Issues.docx，按嚴重程度排序，未填嘅影響同臨時方法會標示
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python defect_known_issues.py --defects defects.xlsx
> 
> Dependencies: pandas, openpyxl, python-docx

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--defects`，必須）
- 缺陷表，欄位：Defect ID、Title、Status、Severity，可加 Impact、Workaround、Target Version、Module、Owner

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Defect ID | 必填 | 缺陷編號、Bug ID、Issue Key |
| Title | 必填 | 標題、名稱、Summary |
| Status | 必填 | 狀態 |
| Severity | 必填 | 嚴重程度 |
| Impact | 可選 | - |
| Workaround | 可選 | - |
| Target Version | 可選 | - |
| Module | 可選 | 模組、功能模組 |
| Owner | 可選 | 負責人、Assignee |

**唔同名點算**：欄名唔同：填 --map，例如 Defect ID=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

## 輸入與輸出
**讀取 / 輸入來源**：
- `pd.read_csv()` 讀取資料檔
**寫入 / 輸出結果**：
- 環境變數 `PYSTORE_DATA_OUT`（`workspace/data_out/`）

## 使用套件
**第三方套件（需 pip 安裝）**：
- `docx` — 讀寫 Word (.docx) 報表
- `pandas` — 表格數據處理、Excel/CSV 合併、分組與對數
- **Python 標準庫**：`argparse`, `datetime`, `os`, `pathlib`, `re`, `sys`

## 可用參數（CLI Arguments）
| 參數 | 預設值 | 說明 |
| --- | --- | --- |
| `--defects` | `-` | 缺陷表，欄位：Defect ID、Title、Status、Severity，可加 Impact、Workaround、Target Version、Module、Owner（必填） |
| `--status` | `Deferred;延後;Won't-Fix;On-Hold` | 要列入嘅狀態 |
| `--release` | `-` | 上線版本名稱 |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 44 行）
- 函式 `def txt(v)`（第 49 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 58 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def many(v)`（第 101 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 106 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def run(a)`（第 118 行）
- 函式 `def main()`（第 147 行）

## 執行方式
```powershell
python store/word/defect_known_issues.py --defects <值> --status <值>
```
