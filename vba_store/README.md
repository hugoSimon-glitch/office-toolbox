# VBA Store — 會計師日常工具箱

呢個係專為你日常會計工作設計嘅 **離線 VBA Store**，直接雙擊 `index.html` 就用得，無需安裝任何軟件。

## 三大功能
1. **Store（模組庫）**：按 5 大會計範疇分類，支援關鍵字搜尋、即時預覽、一鍵複製、下載 `.bas` 匯入 Excel（`Alt + F11` → 右鍵專案 → Import File）。
2. **Workspace（工作區）**：喺瀏覽器直接起草、修改、套用範本、做基本 VBA 品質檢查（`Option Explicit`、`Error Handler`、`ScreenUpdating` 還原等）、自動儲存草稿、下載 `.bas`，同埋一鍵產生「慳 Token AI Prompt」。
3. **Suggest（建議箱）**：精選會計自動化靈感，附預計慳時間、難度、狀態追蹤，可一鍵開去 Workspace 或複製精簡 Prompt 交俾 Claude / Gemini 幫手寫。

## 資料夾結構
- `index.html` — 主介面（直接雙擊開啟）
- `store/` — 正式已整理嘅 `.bas` 模組（分 5 類：`reconciliation`、`closing`、`files`、`cleaning`、`export`）
- `workspace/` — 開發中嘅草稿同範本 (`_TEMPLATE_Draft.bas`)
- `suggest/suggestions.json` — 自動化建議清單
- `scripts/sync_catalog.ps1` — 一鍵更新 `data/catalog.js` 同 `INDEX.md`
- `AGENTS.md` / `CLAUDE.md` / `HANDOFF.md` / `INDEX.md` — 專為同 Claude / Gemini 交替協作設計嘅**極簡交接檔**

## 新增 `.bas` 模組後點樣同步到網頁？
1. 將新嘅 `.bas` 檔放入 `store/` 對應分類資料夾（建議保留頂部 `' @Title:` 等註解）。
2. 喺專案資料夾開 PowerShell 執行：
   ```powershell
   powershell -ExecutionPolicy Bypass -File scripts/sync_catalog.ps1
   ```
3. 重新整理 `index.html` 就會見到新模組，同時 `INDEX.md` 亦會自動更新。

## 同 Claude 交替慳 Token 小貼士
- 開新對話時，只叫 Claude 讀 **`CLAUDE.md` + `HANDOFF.md` + `INDEX.md`**，唔好成個資料夾貼過去。
- 要寫新宏時，喺 `index.html` 嘅 **Suggest** 或 **Workspace** 撳「複製 AI Prompt」，貼過去就可以精準生成。
