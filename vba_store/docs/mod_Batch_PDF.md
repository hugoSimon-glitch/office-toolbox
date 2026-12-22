# Word 批量另存為 PDF（附日期檔名）

- **檔案路徑**：`vba_store/store/closing/mod_Batch_PDF.bas`
- **分類**：📑 月結 / 報表排版
- **用喺**：Word
- **巨集名稱 (`Public Sub`)**：`Batch_Save_As_PDF`
- **對應建議 ID**：`vba_wd_05`
- **品質檢查**：4 / 4

## 用途說明
掃描資料夾內所有 `.docx` 自動轉出 PDF 檔案。

## 準備資料與輸出
- **需要準備**：選擇資料夾（支援 .pdf / .docx）
- **預期輸出**：匯出 PDF 檔案至指定資料夾

## 可以改嘅設定（模組頂部 `Private Const`）
```vba
Private Const USE_FILE_DATE As Boolean = False
Private Const OUT_SUB As String = "PDF"
```

## 品質檢查明細
- ✅ **Option Explicit** — 強制宣告變數，避免拼錯字 bug
- ✅ **Error Handler** — 加上 On Error GoTo ErrHandler 防閃退
- ✅ **ScreenUpdating 還原** — 關咗畫面更新記得喺 CleanExit 還原
- ✅ **避免 Select / Activate** — 改用物件變數 (ws / rng) 更快更穩

## 匯入與執行方法
1. 喺 Word 按 `Alt + F11` 開啟 VBA 編輯器。
2. 右鍵專案 → `Import File...` → 揀選 `mod_Batch_PDF.bas`。
3. 返去按 `Alt + F8` 執行 `Batch_Save_As_PDF`。
