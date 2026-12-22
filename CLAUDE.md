# CLAUDE.md — Claude / AI 協作指引（慳 Token 版）

> 用途：俾 Claude（或 Claude Code）快速掌握本專案，避免每次重讀成個 Repo 浪費 Token。

## 專案定位
- 名稱：**Office Toolbox — Excel・Word・PDF 私人工具庫**
- 語言：回覆用戶請用 **繁體中文（zh-hk）**；程式碼註解可中英夾雜保持清晰。
- 技術棧：**Python 3.11 + Flask 3.1.3 + 純 HTML/CSS/JS + Excel VBA (`.bas`)**（零 Node.js、零前端 Build）。
- 主要依賴：見 `requirements.txt`（`start.bat` 會自動建立 `.venv` 並安裝）。

## 核心目錄（只讀你需要改嘅檔案）
- `app.py`：Flask 主程式 + 所有 REST API + 腳本執行器
- `doc_analyzer.py`：Python AST 自動檢查並產生中文 Markdown 說明（`store/DOCS.md`）
- `vba_manager.py`：VBA `.bas` 掃描、品質檢查、建議清單與中文 `.md` 讀取
- `json_store.py`：所有 JSON 一律用 `read_json` / `write_json`（自動備份至 `workspace/backups/json/`；檔案損壞會報錯，唔好自行改為當空白處理）
- `backup_manager.py`：工具庫 ZIP 備份 / 還原
- `templates/index.html` / `static/style.css` / `static/app.js`：單頁 UI
- `store/registry.json` & `store/<category>/<script>.py`：正式 Python 工具庫；分類：`excel`、`invoice_pdf`、`tax_finance`、`word`、`web`、`database`、`automation`。`registry.json` 好大，用搜尋，唔好成份讀
- `vba_store/store/<category>/mod_*.bas` & `vba_store/docs/*.md`：正式 VBA 模組庫
- `tests/run_store_tests.py`：用假資料測試 Store 腳本（唔會連外網）
- `workspace/drafts/`、`workspace/data_in/`、`workspace/data_out/`：Python 工作區
- `suggest/ideas.json`、`suggest/prompts.json`、`vba_store/suggest/suggestions.json`：建議與 Prompt 庫

## 腳本約定（新增/修改 Store 腳本時遵守）
1. 每個腳本應可獨立執行：`python script.py [--arg value]`。
2. 支援讀取環境變數 `PYSTORE_DATA_IN`（預設 `workspace/data_in`）及 `PYSTORE_DATA_OUT`（預設 `workspace/data_out`）。
   - 由介面執行時，工作目錄係 `data_out`，輸入檔名會由 `app.py` 自動轉成完整路徑；預設輸出唔好寫喺輸入檔隔離。新增輸出類參數要加入 `app.py` 嘅 `OUTPUT_FLAGS`。
3. 執行完畢以 `print(...)` 輸出清楚嘅繁中結果摘要；有錯誤就 print 清楚原因並 `sys.exit(1)`。
4. 盡量優先用標準庫 + 已安裝套件（`pandas`, `openpyxl`, `numpy`）。如需要新套件，於 docstring 明確註明 `pip install ...`。

## 慳 Token 協作守則
- 只修改與任務相關嘅檔案，唔好無故重構整個專案。
- 回覆時重點交代「改咗邊個檔、點樣測、有咩要注意」，免冗長解釋。
- 每次完成較大改動，於 `TASK_LOG.md` 最頂新增 1-2 行紀錄。
