# 月結報表一鍵專業排版 (TB / P&L / BS)

> VBA 自動分析報告（由 `scripts/sync_catalog.ps1` 生成，更新日期：2026-12-20）

| 項目 | 內容 |
| --- | --- |
| 語言 | **Excel VBA (.bas)** |
| 模組 ID | `mod_Report_Format` |
| 檔案路徑 | `store/closing/mod_Report_Format.bas` |
| 分類 | 月結 / 報表整理 (`closing`) |
| 狀態 | `ready` |
| 行數 | 106 行 |
| 品質評分 | **100 / 100** |
| 標籤 | Formatting, 月結, P&L, Balance Sheet, 排版, Print Setup |

## 功能簡介
自動設定統一字體 (Calibri 10)、凍結首行、標題深藍底白字、會計數字格式 (#,##0.00)、自動欄寬同 A4 橫向列印版面。

## 自動偵測：呢個 VBA 做緊乜
- 使用 AutoFilter 篩選資料
- 調整列印版面設定（例如 A4 / 橫向 / 一頁闊）
- 自動設定數字/會計格式
- 自動凍結窗格（方便捲動查閱標題）
- 完成或出錯時彈出訊息提示
- 操作對象為目前作用中工作表 (ActiveSheet)

## 包含嘅程序 (Sub / Function)
| 範圍 | 類型 | 名稱 | 參數 |
| --- | --- | --- | --- |
| Public | Sub | `Report_Format_Standard` | （無） |

## 品質與安全檢查
- ✅ **Option Explicit**
- ✅ **Attribute VB_Name**
- ✅ **Error Handling (On Error GoTo)**
- ✅ **ScreenUpdating 還原**
- ✅ **避免 .Select / .Activate**

## 使用步驟（匯入 Excel）
1. 開啟 Excel，按 `Alt + F11` 進入 VBA 編輯器。
2. 右鍵左側專案 → `Import File...` → 揀選 `store/closing/mod_Report_Format.bas`。
3. 按 `Alt + F8` 揀選對應嘅 `Public Sub` 即可執行。