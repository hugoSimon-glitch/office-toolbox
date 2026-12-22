# 自動檢查 Python 用途並產生中文 MD

- **檔案路徑**：`store/automation/auto_doc_generator.py`
- **分類**：⚙️ 自動歸檔 / 提醒
- **規模**：33 行 · 1208 bytes · 更新時間 `2026-12-20 02:52`
- **狀態**：✅ 語法正常

## 呢個 Python 做緊咩？
用 AST 靜態分析 Store 內所有 Python 腳本（套件、輸入輸出、參數、函式結構與注意點），免 API 費自動產生繁體中文說明文件 store/DOCS.md 及個別 .md。

> **程式碼內註解（Docstring）**：
> 自動檢查 Store 內所有 Python 腳本用途並產生中文 Markdown 文件
> 輸出：store/DOCS.md、store/docs/*.md、workspace/data_out/STORE_DOCS.md
> 依賴：標準庫（使用 AST 靜態分析，免 API 費）

**自動推斷主要動作**：
- 執行本地計算或邏輯處理並輸出文字結果

## 要準備嘅工作表同欄位對照

唔使準備檔案，自動讀 store/ 入面嘅腳本

## 輸入與輸出
- **讀取 / 輸入來源**：無明顯檔案讀取（可能係純參數計算）
- **寫入 / 輸出結果**：主要透過畫面 `print()` 輸出文字結果

## 使用套件
**第三方套件（需 pip 安裝）**：
- `doc_analyzer` — 第三方功能套件
- **Python 標準庫**：`os`, `pathlib`, `sys`

## 程式結構
- 函式 `def main()`（第 17 行）

## 執行方式
```powershell
python store/automation/auto_doc_generator.py
```
