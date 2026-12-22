# AGENTS.md — VBA Store (AI 協作極簡規則)

本專案係會計師日常工作用嘅 **Excel VBA Store**（本機離線網頁 + `.bas` 模組庫）。
為咗慳 Token（方便同 Claude / Gemini 交替協作），請遵守以下規則：

## 1. 讀取順序（最慳 Token）
1. 先讀 `HANDOFF.md`（只睇目前任務與待辦）
2. 再讀 `INDEX.md`（只睇模組名稱、分類、功能摘要）
3. **唔好一次過讀哂全部 `.bas` 檔**；只喺需要修改或參考時，讀相關單一模組。

## 2. VBA 開發標準（強制）
所有放入 `store/` 嘅 `.bas` 檔案必須：
- 頂部有 `Attribute VB_Name = "mod_XXX"` 同 `Option Explicit`
- 附標準註解 Header（`@Title`, `@Category`, `@Summary`, `@Tags`, `@Status`, `@Updated`）方便 `scripts/sync_catalog.ps1` 自動索引
- 使用 `Application.ScreenUpdating = False` / `Calculation = xlCalculationManual` / `EnableEvents = False`（涉及大量寫入時），並於 `CleanExit:` 還原
- 附 `On Error GoTo ErrHandler` 同清晰嘅 `MsgBox`（繁體中文或簡單英文）
- 盡量避免 `Select` / `Activate`，改用物件變數（`ws`, `wb`, `rng`）或 Array 處理
- 涉及財務數字核對時，留意浮點誤差（用 `Round(..., 2)` 或 `CCur`）

## 3. 完成改動後
- 如果有新增/修改 `store/`、`workspace/` 嘅 `.bas` 或 `suggest/suggestions.json`：
  - 提示用戶或直接執行 `powershell -ExecutionPolicy Bypass -File scripts/sync_catalog.ps1`
  - 更新 `HANDOFF.md`（保持 30 行以內）
- 預設用 **zh-hk（香港繁體中文）** 回覆用戶。
