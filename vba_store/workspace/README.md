# Workspace 工作區

呢度用嚟放 **起草中 / 測試中** 嘅 `.bas` 模組。

## 建議流程
1. 喺 `index.html` 嘅 **Workspace** 分頁寫草稿（會自動儲存喺瀏覽器），或者複製 `_TEMPLATE_Draft.bas` 改名。
2. 撳「品質檢查」確保有 `Option Explicit`、`Error Handler` 同還原 `ScreenUpdating`。
3. 試好無問題後，下載 `.bas` 放入 `store/<分類>/`，改 `@Status: ready`。
4. 執行 `powershell -ExecutionPolicy Bypass -File scripts/sync_catalog.ps1` 更新目錄同 `INDEX.md`。
