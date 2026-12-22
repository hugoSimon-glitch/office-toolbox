# 職責分離 (SoD) 衝突檢查

- **檔案路徑**：`store/excel/sod_conflicts.py`
- **分類**：📊 Excel / 對數
- **規模**：201 行 · 10584 bytes · 更新時間 `2026-12-22 11:10`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
按衝突規則表（例如建立供應商同批核付款）檢查每個用戶，列出涉及角色同權限。

> **程式碼內註解（Docstring）**：
> 職責分離 (SoD) 衝突檢查 (covers n300_py_092)
> 
> 按衝突規則表（例如建立供應商同批核付款）檢查每個用戶，列出涉及角色同權限。
> 
> Input :
>     --users      用戶角色表，欄位：User、Role（多個用 ; 分隔）（必填）
>     --roles      角色權限表，欄位：Role、Permission（必填）
>     --rules      衝突規則表，欄位：Permission A、Permission B，可加 Risk、Description（必填）
>     --approved   已批准例外表，欄位：User、Permission A、Permission B
>     --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
> Output:
>     SoD_Conflicts.xlsx，工作表：Conflicts、By User、Role Conflicts（單一角色本身有衝突）
>     原始檔唔會被改動；同名輸出會自動加 (2)。
> 
> Example
>     python sod_conflicts.py --users users.xlsx --roles roles.xlsx --rules rules.xlsx
> 
> Dependencies: pandas, openpyxl

**自動推斷主要動作**：
- 讀取外部檔案或 `data_in/` 資料
- 用 pandas 進行表格整理、篩選或計算
- 產生 / 匯出 Excel (.xlsx) 報表

## 要準備嘅工作表同欄位對照

**1. 第一張工作表（名稱任意）**（參數 `--users`，必須）
- 用戶角色表，欄位：User、Role（多個用 ; 分隔）

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| User | 必填 | 用戶、使用者 |
| Role | 必填 | 角色 |

**2. 第一張工作表（名稱任意）**（參數 `--roles`，必須）
- 角色權限表，欄位：Role、Permission

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Role | 必填 | 角色 |
| Permission | 必填 | 權限 |

**3. 第一張工作表（名稱任意）**（參數 `--rules`，必須）
- 衝突規則表，欄位：Permission A、Permission B，可加 Risk、Description

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| Permission A | 必填 | - |
| Permission B | 必填 | - |
| Risk | 可選 | - |
| Description | 可選 | 描述、內容、說明 |

**4. 第一張工作表（名稱任意）**（參數 `--approved`，可選）
- 已批准例外表，欄位：User、Permission A、Permission B

| 欄位 | 必填 | 亦認得 / 改欄名參數 |
| --- | --- | --- |
| User | 必填 | 用戶、使用者 |
| Permission A | 必填 | - |
| Permission B | 必填 | - |

**唔同名點算**：欄名唔同：填 --map，例如 User=你嘅欄名（幾個用 ; 分隔）；欄位次序唔拘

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
| `--users` | `-` | 用戶角色表，欄位：User、Role（多個用 ; 分隔）（必填） |
| `--roles` | `-` | 角色權限表，欄位：Role、Permission（必填） |
| `--rules` | `-` | 衝突規則表，欄位：Permission A、Permission B，可加 Risk、Description（必填） |
| `--approved` | `-` | 已批准例外表，欄位：User、Permission A、Permission B |
| `--map` | `-` | 欄名對照，例如 Case ID=個案號碼;Status=結果 |
| `--out` | `-` | 輸出檔名（留空自動命名） |

## 程式結構
- 函式 `def fail(msg)`（第 44 行）
- 函式 `def txt(v)`（第 49 行） — 儲存格轉文字：空白變空字串，1.0 變 1。
- 函式 `def read(path, cols, sheet, header)`（第 58 行） — 讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。
- 函式 `def many(v)`（第 101 行） — 將 A;B,C 或者換行分隔文字拆成清單。
- 函式 `def out_path(out, src, name)`（第 106 行） — 輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。
- 函式 `def save(sheets, out, src, name, widths)`（第 118 行） — 寫 Excel：粗體標題、凍結首列、自動欄寬、❌ / ⚠ 標色；以 = 開頭嘅文字唔會變公式。
- 函式 `def run(a)`（第 158 行）
- 函式 `def main()`（第 182 行）

## 執行方式
```powershell
python store/excel/sod_conflicts.py --users <值> --roles <值>
```
