# Office Toolbox — Excel・Word・PDF 私人工具庫

專為日常會計工作設計嘅本地 Python 工具管理平台（繁體中文 zh-hk，免 API 費、免 Node.js、雙擊即開）。

## 三大核心模組

1. **工具庫（Store）`store/`**：存放已完成並分類好嘅日常會計 Python 腳本，支援搜尋、篩選、參數填寫、一鍵執行同結果預覽。
2. **工作區（Workspace）`workspace/`**：草稿編輯、語法檢查、即時測試執行，測完可一鍵「發佈至工具庫」。
   - `workspace/drafts/`：開發中草稿腳本
   - `workspace/data_in/`：測試輸入檔案（Excel / CSV / PDF 等）
   - `workspace/data_out/`：腳本執行輸出結果
3. **建議區（Suggest）`suggest/`**：內建會計自動化建議庫、自訂靈感清單、以及「慳 Token AI Prompt 產生器」（一鍵複製俾 Claude / Antigravity）。

## 項目、工作流同 UAT Toolbox

- **項目 / 期間**（左上角）：每個月結或者 UAT 項目有自己嘅輸入夾、輸出夾同上次參數，放喺 `workspace/projects/`。呢個資料夾唔會上傳 GitHub，亦**唔會包入備份 ZIP**，要自己另外備份。
- **執行前檢查**：撳「執行工具」會先檢查檔案、工作表同必填欄；欄名唔同可以即場對應。每個要表格嘅工具都可以下載空白範本。
- **工作流**：每步可以設定參數、用之前步驟嘅輸出（`{{step1}}`），出錯就停。
- **UAT Toolbox**：項目進度（通過率、未關閉缺陷、欠缺證據）、3 條現成流程，同按 8 個階段排列嘅 UAT 工具。

## 快速啟動（Windows）

- **方法一（最簡單）**：雙擊 `start.bat`，自動啟動本地伺服器並打開瀏覽器 `http://127.0.0.1:5050`。
- **方法二（終端機）**：
  ```powershell
  .venv\Scripts\python app.py
  ```
  然後打開瀏覽器前往 `http://127.0.0.1:5050`。

## 安裝到另一部電腦（例如公司 PC）

1. 安裝 Python 3.11 或以上，安裝時剔選 **Add python.exe to PATH**。
2. 將專案資料夾抄過去。**唔好抄** `.venv`、`config.json`、`workspace/data_in/`、`workspace/data_out/`、`workspace/backups/`、`workspace/run_history.json`、`workspace/param_presets.json`、`workspace/workflow_values.json` 同 `workspace/projects/`（除非你想連項目檔案一齊搬）。
3. 雙擊 `start.bat`。第一次會自動建立 `.venv` 並安裝 `requirements.txt`；Python 3.11 會用內附套件，唔使上網。電腦冇 Python 就喺選單揀 5，用內附 Python 3.11.9（`portable/`）。

之後要同步工具：喺「⚙️ 設定」匯出備份 ZIP，再喺另一部電腦還原。還原會合併工具，但**唔會同步刪除**。

只安裝、唔啟動：`start.bat --setup-only`。測試工具庫：`.venv\Scripts\python tests\run_store_tests.py`。

## 與 Claude / Antigravity 協作

為咗慳 Token 同避免重複講解背景：
- 開始新對話時，直接喺網頁右上角或建議區撳 **「複製 AI 交接摘要」**，貼俾 Claude / Antigravity。
- 詳細開發規範放喺 `CLAUDE.md` 同 `AGENTS.md`，改動紀錄放喺 `TASK_LOG.md`。
