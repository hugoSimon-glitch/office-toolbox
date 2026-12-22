# INDEX.md — Accountant Automation Store (VBA + Python)

> 自動生成於 2026-12-20 03:19。AI 只需要讀呢個表，按需先打開單一檔案。

| 語言 | ID | 分類 | 標題 | 評分 | 路徑 | 簡介 |
| --- | --- | --- | --- | --- | --- | --- |
| VBA | mod_Clean_AccountingData | cleaning | 會計資料一鍵清理 (空格 / 文字數字 / 負號尾) | 100 | `store/cleaning/mod_Clean_AccountingData.bas` | 清理選取範圍內嘅多餘空格、不可見字元 (Chr(160))，並將文字格式數字及尾置負號 (如 123.45-) 轉換成真正數值。 |
| VBA | mod_Deduplicate_KeepLatest | cleaning | 智能去重（保留最新一筆並匯出重複紀錄） | 90 | `store/cleaning/mod_Deduplicate_KeepLatest.bas` | 根據指定關鍵欄（如 Invoice No.）檢查重複，保留最尾一筆並將被移除嘅重複項另存去 Duplicates_Removed 工作表方便 Audit Trail。 |
| VBA | mod_Report_Format | closing | 月結報表一鍵專業排版 (TB / P&L / BS) | 100 | `store/closing/mod_Report_Format.bas` | 自動設定統一字體 (Calibri 10)、凍結首行、標題深藍底白字、會計數字格式 (#,##0.00)、自動欄寬同 A4 橫向列印版面。 |
| VBA | mod_TB_CheckBalance | closing | Trial Balance (TB) 借貸平衡檢查 | 100 | `store/closing/mod_TB_CheckBalance.bas` | 自動計算 TB 嘅 Debit 同 Credit 總額及差額，並檢查單欄式 Amount 總和是否歸零（支援浮點誤差容忍）。 |
| VBA | mod_Export_BatchPDF | export | 批量匯出每張工作表為獨立 PDF | 100 | `store/export/mod_Export_BatchPDF.bas` | 將目前活頁簿所有可見工作表，逐一按 A4 橫向一頁闊設定匯出成 PDF 至指定資料夾，檔名自動附日期。 |
| VBA | mod_Outlook_DraftReminder | export | 批量建立 Outlook 追數 / 月結提醒草稿 | 100 | `store/export/mod_Outlook_DraftReminder.bas` | 讀取表格內 To / CC / Subject / Body / Attachment 欄位，批量建立 Outlook 草稿 (.Display / Save)，安全唔會誤發。 |
| VBA | mod_Merge_Workbooks | files | 批量合併資料夾內多個 Excel 檔案 | 100 | `store/files/mod_Merge_Workbooks.bas` | 彈出資料夾選擇視窗，將入面所有 .xlsx / .xls / .xlsm 嘅第一張工作表合併去新工作表，並自動加上來源檔名欄位。 |
| VBA | mod_Split_ByColumn | files | 按指定欄位自動拆分工作表 (如 Department / Vendor) | 90 | `store/files/mod_Split_ByColumn.bas` | 讀取指定欄位嘅所有唯一值，為每個值建立一張獨立工作表並複製標題同對應資料列（自動清理非法工作表字元）。 |
| VBA | mod_APAR_AgingFlag | reconciliation | AP / AR 賬齡自動分組 (Aging Bucket) | 100 | `store/reconciliation/mod_APAR_AgingFlag.bas` | 根據 Cutoff Date 同 Invoice Date / Due Date 自動計算逾期日數，並填寫 0-30 / 31-60 / 61-90 / 90+ 賬齡區間。 |
| VBA | mod_BankRec_Match | reconciliation | Bank Rec 自動金額核對 (1-to-1) | 100 | `store/reconciliation/mod_BankRec_Match.bas` | 比對 Bank Statement 同 GL 兩張工作表嘅金額（支援正負誤差容忍度），自動標記 Matched / Unmatched 並輸出核對摘要。 |
| PYTHON | py_auto_archive_files | automation | 檔案自動按月份 / 類型歸檔 | 100 | `python/store/automation/auto_archive_files.py` | 將指定資料夾（預設 workspace/data_in）內嘅檔案，按「修改年月 (YYYY-MM) / 副檔名」預覽或實際搬移整理到 data_out/archived，預設啟用模擬預覽模式，安全防誤搬。 |
| PYTHON | py_auto_doc_generator | automation | 自動檢查 Python 用途並產生中文 MD | 100 | `python/store/automation/auto_doc_generator.py` | 用 AST 靜態分析 Store 內所有 Python 腳本（套件、輸入輸出、參數、函式結構與注意點），免 API 費自動產生繁體中文說明文件 store/DOCS.md 及個別 .md。 |
| PYTHON | py_ar_aging_report | excel | 應收帳款帳齡分析表 (AR Aging 0-30 / 31-60 / 61-90 / 90+) | 100 | `python/store/excel/ar_aging_report.py` | 讀取未收發票 Excel/CSV，按截止日期自動分組到 Current / 1-30 / 31-60 / 61-90 / 90+ 日區間，並按客戶匯總輸出雙工作表 Excel。 |
| PYTHON | py_excel_merger | excel | 批量合併 Excel / CSV | 100 | `python/store/excel/excel_merger.py` | 一鍵將 workspace/data_in 入面所有 .xlsx / .csv 檔案合併成一份總表（自動加上來源檔名欄位），輸出到 data_out/merged_result.xlsx。 |
| PYTHON | py_excel_reconcile | excel | Excel / CSV 雙表對數 (Reconciliation) | 100 | `python/store/excel/excel_reconcile.py` | 比較兩份 Excel/CSV（例如 Bank Statement 同 GL 明細）嘅金額與編號，自動列出已配對、只喺表 A、只喺表 B、金額唔一致嘅差異報表到 data_out。 |
| PYTHON | py_invoice_csv_summary | invoice_pdf | 發票 / 開支明細彙總報表 | 100 | `python/store/invoice_pdf/invoice_csv_summary.py` | 讀取發票或開支清單（CSV / Excel），按供應商 / 類別自動計出總額、筆數與佔比，輸出多工作表 Excel 摘要（含類別匯總與供應商匯總）。 |
| PYTHON | py_depreciation_calc | tax_finance | 固定資產折舊計算表 (直線法 / 餘額遞減) | 100 | `python/store/tax_finance/depreciation_calc.py` | 輸入資產成本、殘值、使用年期同折舊方法，即時計出逐年折舊額、累計折舊同帳面淨值 (NBV)，並匯出 Excel 折舊表到 data_out。 |
| PYTHON | py_financial_ratios | tax_finance | 常用財務比率快速計算器 | 100 | `python/store/tax_finance/financial_ratios.py` | 輸入基本財務數字（流動資產、流動負債、存貨、營收、毛利、純利、總資產、權益），即時計算流動比率、速動比率、毛利率、淨利率、ROA、ROE 同負債權益比。 |

## Suggest 建議箱 (16 項)
- [VBA] **sug-001** [reconciliation] Intercompany 對賬自動差異表
- [VBA] **sug-002** [closing] FX 匯率重估 (Month-End Revaluation)
- [VBA] **sug-003** [closing] 月結 Checklist 同進度儀表板
- [VBA] **sug-004** [cleaning] Bank Statement 日期格式統一修復
- [VBA] **sug-005** [files] 按供應商拆分 AP 明細並另存獨立 xlsx
- [VBA] **sug-006** [reconciliation] ERP 匯出檔自動套用 Journal Entry 檢查
- [VBA] **sug-007** [export] P&L / Balance Sheet 隱藏空白列 (列印前整理)
- [VBA] **sug-008** [files] CSV / 文字檔批次轉 Excel (UTF-8 安全)
- [PYTHON] **idea_bank_recon_pdf** [invoice_pdf] 銀行月結單 PDF 自動提取交易轉 Excel
- [PYTHON] **idea_ar_aging** [excel] 應收帳款帳齡分析表 (AR Aging 0-30 / 31-60 / 61-90 / 90+)
- [PYTHON] **idea_mpf_payroll** [tax_finance] 香港薪資與強積金 (MPF) 供款自動核對
- [PYTHON] **idea_excel_split** [excel] 總表按部門 / 客戶自動分拆成多份獨立 Excel
- [PYTHON] **idea_invoice_rename** [automation] 單據 / 發票檔案批量改名 (YYYYMMDD_供應商_金額)
- [PYTHON] **idea_dup_check** [invoice_pdf] 重複發票 / 重複報銷自動偵測
- [PYTHON] **idea_deadline_reminder** [automation] 稅期 / 月結死線提醒清單產生器
- [PYTHON] **idea_hk_tax_estimate** [tax_finance] 香港利得稅（兩級制 8.25% / 16.5%）試算表