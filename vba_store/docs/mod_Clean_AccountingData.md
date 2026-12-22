# 會計資料一鍵清理 (空格 / 文字數字 / 負號尾)

- **檔案路徑**：`vba_store/store/cleaning/mod_Clean_AccountingData.bas`
- **分類**：🧹 資料清理 / 去重
- **用喺**：Excel
- **巨集名稱 (`Public Sub`)**：`Clean_Selected_Range`
- **品質檢查**：4 / 4

## 用途說明
清理選取範圍內嘅多餘空格、不可見字元 (Chr(160))，並將文字格式數字及尾置負號 (如 123.45-) 轉換成真正數值。

## 準備資料與輸出
- **需要準備**：目前開啟嘅工作表 (ActiveSheet)
- **預期輸出**：直接更新工作表或彈出結果視窗

## 品質檢查明細
- ✅ **Option Explicit** — 強制宣告變數，避免拼錯字 bug
- ✅ **Error Handler** — 加上 On Error GoTo ErrHandler 防閃退
- ✅ **ScreenUpdating 還原** — 關咗畫面更新記得喺 CleanExit 還原
- ✅ **避免 Select / Activate** — 改用物件變數 (ws / rng) 更快更穩

## 匯入與執行方法
1. 喺 Excel 按 `Alt + F11` 開啟 VBA 編輯器。
2. 右鍵專案 → `Import File...` → 揀選 `mod_Clean_AccountingData.bas`。
3. 返去按 `Alt + F8` 執行 `Clean_Selected_Range`。
