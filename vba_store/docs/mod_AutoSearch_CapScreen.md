# 自動搜尋並截圖匯出 PNG — 多關鍵字版 (`mod_AutoSearch_CapScreen.bas`)

- **分類**：📤 PDF / Outlook Draft（匯出佐證）
- **檔案路徑**：`vba_store/store/export/mod_AutoSearch_CapScreen.bas`
- **品質檢查**：4/4（`Option Explicit`、`Error Handler`、`ScreenUpdating` 還原、無 `Select/Activate`）

## 功能說明
1. 彈出輸入框，支援輸入 **單一或多個關鍵字**（可用半形/全形逗號 `,` `，` 或分號 `;` `；` 分隔，例如：`INV-001, INV-005, ABC Ltd`）。
2. 自動逐個關鍵字喺 `ActiveSheet` 搜尋（唔分大細寫）。
3. 每個關鍵字獨立將 **標題列 + 符合資料列** 抄至暫存表、命中儲存格**標黃粗體**，並匯出成一張 `.png` 截圖至 `Screenshots\Search_<關鍵字>_<時間>.png`。
4. 搵唔到資料嘅關鍵字會自動跳過，最後彈出完整彙總報告（成功幾張、邊個無符合）。

## 匯入與使用步驟
1. 喺 Excel 按 `Alt + F11` 開啟 VBA 編輯器。
2. 右鍵左側 **VBAProject** → `Import File...` → 選擇 `mod_AutoSearch_CapScreen.bas`。
3. 返去 Excel 按 `Alt + F8`，執行 **`AutoSearch_And_CapScreen`**。
4. 輸入 `INV-001, INV-005, ABC Ltd` → 一鍵批量出齊所有佐證截圖！
