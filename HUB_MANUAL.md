# Office Toolbox — 總使用手冊（自動產生）

> 產生時間：`2026-12-20 14:22` · Python 工具：**115** 個 · VBA 模組：**111** 個

## 一、Python 工具總表

| ID | 工具名稱 | 分類 | 路徑 | 依賴套件 |
| --- | --- | --- | --- | --- |
| `excel_reconcile` | Excel / CSV 雙表對數 (Reconciliation) | `excel` | `store/excel/excel_reconcile.py` | pandas, openpyxl |
| `excel_merger` | 批量合併 Excel / CSV | `excel` | `store/excel/excel_merger.py` | pandas, openpyxl |
| `invoice_csv_summary` | 發票 / 開支明細彙總報表 | `invoice_pdf` | `store/invoice_pdf/invoice_csv_summary.py` | pandas, openpyxl |
| `depreciation_calc` | 固定資產折舊計算表 (直線法 / 餘額遞減) | `tax_finance` | `store/tax_finance/depreciation_calc.py` | pandas, openpyxl |
| `financial_ratios` | 常用財務比率快速計算器 | `tax_finance` | `store/tax_finance/financial_ratios.py` | 標準庫 |
| `auto_archive_files` | 檔案自動按月份 / 類型歸檔 | `automation` | `store/automation/auto_archive_files.py` | 標準庫 |
| `auto_doc_generator` | 自動檢查 Python 用途並產生中文 MD | `automation` | `store/automation/auto_doc_generator.py` | 標準庫 |
| `ar_aging_report` | 應收帳齡分析（AR 簡易版，自動讀 data_in） | `tax_finance` | `store/tax_finance/ar_aging_report.py` | pandas, openpyxl |
| `py_acc_03` | 應計費用 (Accrual) 月底沖銷追蹤 | `tax_finance` | `store/tax_finance/accrual_reversal_tracker.py` | pandas, openpyxl |
| `idea_ar_aging, py_acc_02` | 應收 / 應付帳齡分析（AR / AP，可自訂欄位） | `tax_finance` | `store/tax_finance/aging_report.py` | pandas, openpyxl |
| `py_scr_03` | 上市公司公告 / 財報 PDF 連結收集 | `web` | `store/web/announcement_pdf_links.py` | requests, beautifulsoup4 |
| `py_scr_10` | 公開 API JSON 數據定期抓取消化 | `web` | `store/web/api_json_to_table.py` | requests, pandas |
| `py_doc_10` | 審計詢證函 (Confirmation) 批量生成 | `word` | `store/word/audit_confirmations.py` | python-docx, pandas |
| `py_acc_09` | 銀行存款餘額調節表 (Bank Rec Template) | `excel` | `store/excel/bank_reconciliation.py` | pandas, openpyxl |
| `idea_bank_recon_pdf` | 銀行月結單 PDF 自動提取交易轉 Excel | `invoice_pdf` | `store/invoice_pdf/bank_statement_pdf_to_excel.py` | pdfplumber, pandas, openpyxl |
| `py_db_08` | 大型 CSV 分批轉入 SQLite 防爆記憶體 | `database` | `store/database/big_csv_to_sqlite.py` | sqlite3, pandas |
| `py_scr_09` | 網站連結死鏈 (404 Broken Link) 檢查 | `web` | `store/web/broken_link_checker.py` | requests, beautifulsoup4 |
| `py_acc_07` | Budget vs Actual 預算差異分析表 | `tax_finance` | `store/tax_finance/budget_vs_actual.py` | pandas, openpyxl |
| `py_xl_05` | 批量清理空格、全形字元與文字數字 | `excel` | `store/excel/clean_text_numbers.py` | pandas, openpyxl |
| `py_xl_04` | 兩份 Excel 欄位結構與數值差異比較 | `excel` | `store/excel/compare_workbooks.py` | pandas, openpyxl |
| `py_doc_06` | Word 合同關鍵條款/日期/金額抽取 | `word` | `store/word/contract_terms_extractor.py` | python-docx, re, pandas |
| `py_db_04` | 跨月份歷史交易 SQL 快速對數 | `excel` | `store/excel/cross_month_recon.py` | sqlite3, pandas |
| `idea_dup_check` | 重複發票 / 重複報銷自動偵測 | `invoice_pdf` | `store/invoice_pdf/duplicate_invoices.py` | pandas, openpyxl |
| `py_db_06` | ERP 匯出檔差異同步 (Upsert) | `database` | `store/database/erp_upsert_sync.py` | sqlite3, pandas |
| `py_xl_07` | Excel 大型檔案轉輕量 Parquet/CSV | `excel` | `store/excel/excel_to_csv_parquet.py` | pandas |
| `py_db_01` | 多份 Excel 批量匯入 SQLite 資料庫 | `database` | `store/database/excel_to_sqlite.py` | sqlite3, pandas |
| `py_acc_08` | 員工報銷單據合規檢查 | `tax_finance` | `store/tax_finance/expense_claim_check.py` | pandas, openpyxl |
| `py_xl_03` | 自動套用會計專業排版與條件格式 | `excel` | `store/excel/format_accounting.py` | openpyxl |
| `py_xl_06` | 智能模糊比對 (Fuzzy Match 供應商名) | `excel` | `store/excel/fuzzy_match_names.py` | pandas, difflib |
| `py_scr_01` | 每日外幣匯率自動抓取存 Excel | `web` | `store/web/fx_rates_scraper.py` | requests, beautifulsoup4, pandas |
| `py_acc_06` | 外幣餘額月底匯率重估 (FX Revaluation) | `tax_finance` | `store/tax_finance/fx_revaluation.py` | pandas, openpyxl |
| `py_scr_02` | 香港政府公告 / 稅務局新聞監察 | `web` | `store/web/gov_notice_monitor.py` | requests, beautifulsoup4 |
| `idea_hk_tax_estimate` | 香港利得稅（兩級制 8.25% / 16.5%）試算表 | `tax_finance` | `store/tax_finance/hk_profits_tax.py` | 標準庫 |
| `py_scr_06` | 公開網頁 HTML 表格一鍵轉 Excel | `web` | `store/web/html_table_to_excel.py` | pandas, lxml, requests |
| `py_acc_01` | Intercompany 集團往來對帳表 | `excel` | `store/excel/ic_recon.py` | pandas, openpyxl |
| `py_doc_02` | 批量產生標準發票 / 收據 Word 檔 | `invoice_pdf` | `store/invoice_pdf/invoice_receipt_generator.py` | python-docx, pandas |
| `py_acc_05` | Journal Entry (JE) 借貸平衡檢查 | `tax_finance` | `store/tax_finance/je_balance_check.py` | pandas, openpyxl |
| `py_db_10` | 簡易記帳 SQLite CLI / CSV 雙向同步 | `tax_finance` | `store/tax_finance/ledger_cli.py` | sqlite3, csv |
| `py_doc_01` | Excel 名單批量套印 Word 信件/通知書 | `word` | `store/word/mail_merge_letters.py` | python-docx, pandas |
| `py_doc_07` | 會議紀錄 Word 自動產生 Action Items 表 | `word` | `store/word/meeting_action_items.py` | python-docx, re |
| `py_xl_02` | Excel 多工作表一鍵合併成單一總表 | `excel` | `store/excel/merge_sheets.py` | pandas, openpyxl |
| `py_doc_04` | 多份 Word 文件自動合併成一本 | `word` | `store/word/merge_word_docs.py` | python-docx |
| `py_doc_08` | 財務摘要自動填入 Word 月結報告 | `word` | `store/word/monthly_report_filler.py` | python-docx, pandas |
| `py_xl_10` | 自動產生月度趨勢圖並嵌入 Excel | `excel` | `store/excel/monthly_trend_chart.py` | openpyxl |
| `idea_mpf_payroll` | 香港薪資與強積金 (MPF) 供款自動核對 | `tax_finance` | `store/tax_finance/mpf_check.py` | pandas, openpyxl |
| `py_db_09` | 資料庫重複主鍵 / 孤兒紀錄檢查 | `database` | `store/database/orphan_check.py` | sqlite3, pandas |
| `py_xl_08` | 多維度樞紐匯總 (Pivot Summary Generator) | `excel` | `store/excel/pivot_summary.py` | pandas, openpyxl |
| `py_acc_04` | 預付費用 (Prepayment) 攤銷時間表 | `tax_finance` | `store/tax_finance/prepayment_schedule.py` | pandas, openpyxl |
| `py_scr_05` | 電商 / 供應商商品價格變動追蹤 | `web` | `store/web/price_change_tracker.py` | requests, beautifulsoup4, pandas |
| `idea_invoice_rename` | 單據 / 發票檔案批量改名 (YYYYMMDD_供應商_金額) | `invoice_pdf` | `store/invoice_pdf/rename_receipts.py` | 標準庫, openpyxl (或 pypdf) |
| `py_scr_08` | RSS 新聞摘要自動收集器 | `web` | `store/web/rss_digest.py` | requests, lxml |
| `py_xl_09` | Excel 內含公式錯誤 (#REF/#DIV/0/#N/A) 掃描 | `excel` | `store/excel/scan_formula_errors.py` | openpyxl |
| `py_db_07` | 資料庫結構 (Schema) 自動產生中文 MD | `database` | `store/database/schema_to_markdown.py` | sqlite3 |
| `idea_excel_split, py_xl_01` | 總表按部門 / 客戶自動分拆成多份獨立 Excel | `excel` | `store/excel/split_by_column.py` | pandas, openpyxl |
| `py_db_03` | SQLite 資料庫自動備份與版本命名 | `database` | `store/database/sqlite_backup.py` | sqlite3, shutil |
| `py_db_02` | SQLite 查詢結果一鍵匯出多表 Excel | `database` | `store/database/sqlite_query_to_excel.py` | sqlite3, pandas, openpyxl |
| `py_scr_04` | 股票收市價與股息歷史抓取 | `web` | `store/web/stock_price_history.py` | requests, pandas |
| `py_acc_10` | Trial Balance 一鍵映射至 P&L / BS | `tax_finance` | `store/tax_finance/tb_to_financials.py` | pandas, openpyxl |
| `py_scr_07` | 網頁 PDF / Excel 附件批量下載器 | `web` | `store/web/web_attachment_downloader.py` | requests, beautifulsoup4 |
| `py_doc_05` | Word 批量文字取代 (合約年度/公司名) | `word` | `store/word/word_batch_replace.py` | python-docx |
| `py_doc_09` | Word 文件字數、標題結構與圖片統計 | `word` | `store/word/word_doc_stats.py` | python-docx |
| `py_doc_03` | Word 內所有表格批量提取轉 Excel | `word` | `store/word/word_tables_to_excel.py` | python-docx, pandas, openpyxl |
| `tool_0fc084` | PDF 按 Excel 頁碼表拆分 | `invoice_pdf` | `store/invoice_pdf/pdf_split.py` | 標準庫, pandas |
| `idea_deadline_reminder` | 稅期 / 月結死線提醒清單產生器 | `automation` | `store/automation/deadline_reminder.py` | 標準庫 |
| `py_db_05` | CSV 欄位型態與空值品質稽核 | `database` | `store/database/data_quality_audit.py` | sqlite3, pandas |
| `py2_acc_10` | 損益兩平點 (Break-even) 敏感度分析 | `tax_finance` | `store/tax_finance/breakeven_sensitivity.py` | pandas, openpyxl |
| `py2_acc_08` | 員工佣金 / 花紅階梯式計算器 | `tax_finance` | `store/tax_finance/commission_tiers.py` | pandas, openpyxl |
| `py2_acc_05` | 個人/公司信用卡帳單分類與核對 | `invoice_pdf` | `store/invoice_pdf/credit_card_categorise.py` | pandas, openpyxl |
| `py2_acc_06` | 壞帳撥備矩陣 (ECL 預期信用損失) | `tax_finance` | `store/tax_finance/ecl_provision_matrix.py` | pandas, openpyxl |
| `py2_acc_04` | 香港薪俸稅 (Salaries Tax) 標準/累進稅試算 | `tax_finance` | `store/tax_finance/hk_salaries_tax.py` | 標準庫 |
| `py2_acc_01` | IFRS 16 租賃負債與使用權資產攤銷表 | `tax_finance` | `store/tax_finance/ifrs16_lease_schedule.py` | pandas, openpyxl |
| `py2_acc_02` | 存貨成本計算器 (FIFO / 加權平均) | `tax_finance` | `store/tax_finance/inventory_costing.py` | pandas, openpyxl |
| `py2_acc_03` | 應計薪金與年假撥備計算 (Leave Provision) | `tax_finance` | `store/tax_finance/leave_provision.py` | pandas, openpyxl |
| `py2_acc_07` | 損益表同比 / 環比變動分析 (YoY / MoM) | `tax_finance` | `store/tax_finance/pl_yoy_mom.py` | pandas, openpyxl |
| `py2_acc_09` | 三方對數 (PO vs GRN vs Invoice) | `excel` | `store/excel/three_way_match.py` | pandas, openpyxl |
| `py2_xl_05` | 動態下拉選單 (Data Validation) 批量加入 | `excel` | `store/excel/add_dropdowns.py` | openpyxl |
| `py2_xl_06` | 金額大寫英文 / 繁體中文自動轉換欄 | `excel` | `store/excel/amount_in_words.py` | pandas, openpyxl |
| `py2_xl_08` | 隨機抽樣工具 (Audit Sampling Generator) | `tax_finance` | `store/tax_finance/audit_sampling.py` | pandas, openpyxl |
| `py2_xl_03` | 敏感資料匿名化工具 (Data Masking) | `excel` | `store/excel/data_masking.py` | pandas, openpyxl |
| `py2_xl_01` | Excel 批量加上/更新自動欄寬與凍結標題 | `excel` | `store/excel/excel_autofit_freeze.py` | openpyxl |
| `py2_xl_10` | 單一 Excel 檔案瘦身與格式垃圾清理 | `excel` | `store/excel/excel_slim_cleanup.py` | openpyxl |
| `py2_xl_09` | Excel 日期時間序列補齊 (填補缺失月份) | `excel` | `store/excel/fill_missing_months.py` | pandas, openpyxl |
| `py2_xl_07` | Excel 多層表頭 (Multi-header) 攤平工具 | `excel` | `store/excel/flatten_multiheader.py` | pandas, openpyxl |
| `py2_xl_02` | Excel 跨工作表公式依賴關係清單 | `excel` | `store/excel/formula_dependency_map.py` | openpyxl, re |
| `py2_xl_04` | Excel 工作表批量轉獨立 CSV (UTF-8 BOM) | `excel` | `store/excel/sheets_to_csv.py` | pandas, openpyxl |
| `py2_scr_06` | 公開銀行定期存款利率比較表 | `web` | `store/web/deposit_rate_compare.py` | requests, beautifulsoup4, pandas |
| `py2_scr_09` | 公開假期 / 交易日曆自動同步 CSV | `web` | `store/web/hk_holidays_calendar.py` | requests, pandas |
| `py2_scr_04` | 網頁圖片批量下載與自動分類 | `web` | `store/web/image_downloader.py` | requests, beautifulsoup4 |
| `py2_scr_03` | 招聘網站會計/財務職位薪酬市場抓取 | `web` | `store/web/job_salary_scraper.py` | requests, beautifulsoup4, pandas |
| `py2_scr_05` | 競爭對手服務/定價頁面變更通知 | `web` | `store/web/page_change_monitor.py` | requests, difflib |
| `py2_scr_07` | PDF 公開報告目錄與關鍵字快速檢索 | `web` | `store/web/pdf_report_search.py` | requests, pypdf |
| `py2_scr_02` | 物業/租金成交價公開資料追蹤 | `web` | `store/web/public_table_tracker.py` | requests, beautifulsoup4, pandas |
| `py2_scr_08` | Sitemap.xml 網站全頁清單匯出 | `web` | `store/web/sitemap_export.py` | requests, lxml, pandas |
| `py2_scr_10` | 多網頁 Batch 狀態碼與載入時間檢測 | `web` | `store/web/url_health_check.py` | requests, pandas |
| `py2_scr_01` | 網頁文字轉乾淨 Markdown 存檔 | `web` | `store/web/web_to_markdown.py` | requests, beautifulsoup4 |
| `py2_db_05` | 資料表異常數值偵測 (Z-Score / IQR) | `tax_finance` | `store/tax_finance/amount_anomaly_detect.py` | sqlite3, pandas, numpy |
| `py2_db_03` | 自動產生假測試數據填入 SQLite | `database` | `store/database/fake_test_data.py` | sqlite3, random |
| `py2_db_10` | Excel 欄位對照規則匯入 DB 自動清洗 | `database` | `store/database/mapping_rules_import.py` | sqlite3, pandas, json |
| `py2_db_06` | 客戶主檔 (Vendor/Customer Master) 模糊去重 | `database` | `store/database/master_fuzzy_dedupe.py` | sqlite3, difflib, pandas |
| `py2_db_08` | SQLite 全文搜尋 (FTS5) 單據索引庫 | `invoice_pdf` | `store/invoice_pdf/pdf_fulltext_index.py` | sqlite3, pypdf |
| `py2_db_07` | 資料庫歷史快照自動滾動清理 | `database` | `store/database/snapshot_rotation.py` | pathlib, datetime |
| `py2_db_09` | SQL 語句批次執行器（讀 `.sql` 檔） | `database` | `store/database/sql_batch_runner.py` | sqlite3 |
| `py2_db_02` | SQL 查詢耗時與效能記錄器 | `database` | `store/database/sql_query_timer.py` | sqlite3, time |
| `py2_db_01` | 兩份 SQLite 資料庫差異比較工具 | `database` | `store/database/sqlite_db_compare.py` | sqlite3, pandas |
| `py2_db_04` | SQLite 轉存 JSON / SQL Dump 匯出器 | `database` | `store/database/sqlite_export_json_sql.py` | sqlite3, json |
| `py2_doc_04` | 雙語 (中/英) 合約段落並排對照表 | `word` | `store/word/bilingual_side_by_side.py` | python-docx |
| `py2_doc_06` | Word 註解 (Comments) 抽取出 Excel 追蹤表 | `word` | `store/word/docx_comments_extract.py` | zipfile, lxml, pandas |
| `py2_doc_07` | 兩份 Word 文件文字差異比對報告 | `word` | `store/word/docx_compare_report.py` | python-docx, difflib |
| `py2_doc_08` | Word 文件圖片批量抽取另存資料夾 | `word` | `store/word/docx_extract_images.py` | zipfile, pathlib |
| `py2_doc_03` | Word 內所有超連結抽出並驗證有效性 | `word` | `store/word/docx_link_checker.py` | python-docx, requests |
| `py2_doc_01` | Word 文件批量轉純文字 / Markdown | `word` | `store/word/docx_to_markdown.py` | python-docx |
| `py2_doc_05` | Word 批量加上機密浮水印 / 頁尾免責聲明 | `word` | `store/word/docx_watermark_footer.py` | python-docx |
| `py2_doc_02` | 自動產生月度工作報告 Word 封面與目錄 | `word` | `store/word/monthly_report_cover.py` | python-docx |
| `py2_doc_10` | Word 薪資單 (Payslip) 批量個人化生成 | `tax_finance` | `store/tax_finance/payslip_generator.py` | python-docx, pandas |
| `py2_doc_09` | 報表 FAQ / SOP 手冊自動由 JSON 生成 Word | `word` | `store/word/sop_from_json.py` | python-docx, json |

## 二、VBA 模組總表

| ID | 模組名稱 | 用喺 | 巨集 | 品質 | 檔案 |
| --- | --- | --- | --- | --- | --- |
| `vba2_xl_03` | 一鍵批量轉成純大寫 / 首字大寫 / 小寫 | Excel | `Make_Upper / Make_Proper / Make_Lower` | 4/4 | `vba_store/store/cleaning/mod_Change_Case.bas` |
| `cleaning__mod_Clean_AccountingData` | 會計資料一鍵清理 (空格 / 文字數字 / 負號尾) | Excel | `Clean_Selected_Range` | 4/4 | `vba_store/store/cleaning/mod_Clean_AccountingData.bas` |
| `cleaning__mod_Deduplicate_KeepLatest` | 智能去重（保留最新一筆並匯出重複紀錄） | Excel | `Deduplicate_Keep_Latest` | 3/4 | `vba_store/store/cleaning/mod_Deduplicate_KeepLatest.bas` |
| `vba2_xl_11` | 工作表內所有超連結批量提取為網址欄 | Excel | `Extract_Hyperlink_URLs` | 4/4 | `vba_store/store/cleaning/mod_Extract_Hyperlinks.bas` |
| `vba2_xl_01` | 一鍵敏感資料匿名化 (Masking) | Excel | `Mask_Selected_Columns` | 3/4 | `vba_store/store/cleaning/mod_Mask_Data.bas` |
| `vba2_acc_18` | 應收帳款逾期提醒等級自動標記 | Excel | `Mark_Dunning_Levels` | 3/4 | `vba_store/store/closing/mod_AR_Dunning.bas` |
| `vba_acc_13` | Audit Trail 改動紀錄工作表自動記錄 | Excel | `Take_Snapshot / Log_Changes` | 3/4 | `vba_store/store/closing/mod_Audit_Trail.bas` |
| `vba_xl_20` | 活頁簿一鍵安全備份至 Backup 子資料夾 | Excel | `Backup_Active_Workbook` | 4/4 | `vba_store/store/closing/mod_Backup_Workbook.bas` |
| `vba2_acc_11` | 銀行調節表未兌現支票自動篩選 | Excel | `Find_Unpresented_Items` | 3/4 | `vba_store/store/closing/mod_Bank_Outstanding.bas` |
| `vba_wd_05` | Word 批量另存為 PDF（附日期檔名） | Word | `Batch_Save_As_PDF` | 4/4 | `vba_store/store/closing/mod_Batch_PDF.bas` |
| `vba_xl_06` | 批量清除所有外部連結 (Break Links) | Excel | `List_External_Links / Break_All_Links / Break_Missing_Links` | 3/4 | `vba_store/store/closing/mod_Break_Links.bas` |
| `vba_acc_07` | Budget vs Actual 超支項目自動標色 | Excel | `Run_Budget_Variance` | 4/4 | `vba_store/store/closing/mod_Budget_Variance.bas` |
| `vba2_acc_06` | 信用卡帳單關鍵字自動分類 | Excel | `Categorise_Card_Lines` | 3/4 | `vba_store/store/closing/mod_Card_Categorise.bas` |
| `vba2_acc_17` | 月度現金收支分類彙總 Dashboard | Excel | `Build_Cash_Dashboard` | 3/4 | `vba_store/store/closing/mod_Cash_Dashboard.bas` |
| `vba_acc_10` | 現金流 (Cash Flow) 週度滾動預測表 | Excel | `Build_CashFlow_13W` | 3/4 | `vba_store/store/closing/mod_CashFlow_13W.bas` |
| `vba_xl_17` | 一鍵移除所有重複條件格式規則 | Excel | `Report_CF_Rules / Remove_Duplicate_CF / Clear_CF_ActiveSheet` | 3/4 | `vba_store/store/closing/mod_CF_Cleanup.bas` |
| `vba_acc_14` | 支票號碼連號斷號檢查 | Excel | `Check_Cheque_Sequence` | 3/4 | `vba_store/store/closing/mod_Cheque_Sequence.bas` |
| `sug-003, vba_acc_17` | 月結 Checklist 同進度儀表板 | Excel | `Update_Closing_Dashboard` | 4/4 | `vba_store/store/closing/mod_Closing_Dashboard.bas` |
| `vba_xl_19` | 自動匯總多個活頁簿指定單一儲存格 | Excel | `Collect_KPI_From_Folder` | 3/4 | `vba_store/store/closing/mod_Collect_KPI.bas` |
| `vba_wd_08` | Word 文件內註解 (Comments) 匯出 Excel | Word | `Export_Comments_To_Excel` | 3/4 | `vba_store/store/closing/mod_Comments_Export.bas` |
| `vba2_acc_09` | 員工佣金階梯比例自動計算 | Excel | `Calc_Commission` | 3/4 | `vba_store/store/closing/mod_Commission_Tiers.bas` |
| `vba_xl_07` | 兩張工作表逐格比對差異高亮 | Excel | `Compare_Two_Sheets` | 3/4 | `vba_store/store/closing/mod_Compare_Sheets.bas` |
| `vba_xl_10` | 條件篩選結果一鍵複製至新工作表 | Excel | `Copy_Visible_To_New_Sheet` | 3/4 | `vba_store/store/closing/mod_Copy_Visible.bas` |
| `vba2_xl_12` | 批量刪除選定範圍內嘅圖片與圖案物件 | Excel | `Delete_Shapes_In_Selection / Delete_All_Shapes_On_Sheet` | 4/4 | `vba_store/store/closing/mod_Delete_Shapes.bas` |
| `vba_acc_08` | 重複發票偵測 (Vendor+Date+Amount) | Excel | `Find_Duplicate_Invoices` | 4/4 | `vba_store/store/closing/mod_Dup_Invoice.bas` |
| `vba2_acc_03` | 壞帳撥備 ECL 比率自動套用 | Excel | `Apply_ECL_Rates` | 3/4 | `vba_store/store/closing/mod_ECL_Matrix.bas` |
| `vba2_acc_19` | 費用報銷超額政策檢查 | Excel | `Check_Expense_Policy` | 3/4 | `vba_store/store/closing/mod_Expense_Policy.bas` |
| `vba2_xl_07` | 自動將選定範圍儲存格註解匯出成新表 | Excel | `Export_Cell_Comments` | 3/4 | `vba_store/store/closing/mod_Export_Cell_Comments.bas` |
| `vba_acc_11` | 固定資產折舊表一鍵重算 (SL / DB) | Excel | `Recalc_FA_Depreciation` | 4/4 | `vba_store/store/closing/mod_FA_Depreciation.bas` |
| `vba2_acc_02` | 存貨 FIFO 批次扣減核對宏 | Excel | `Run_FIFO_Costing` | 3/4 | `vba_store/store/closing/mod_FIFO_Inventory.bas` |
| `sug-004, vba_acc_03` | Bank Statement 日期格式統一修復 | Excel | `Fix_Selected_Dates / ParseTextDate` | 4/4 | `vba_store/store/closing/mod_Fix_BankDates.bas` |
| `vba_xl_13` | 公式錯誤 (#REF/#DIV/0/#N/A) 總清單 | Excel | `List_Formula_Errors` | 3/4 | `vba_store/store/closing/mod_Formula_Errors.bas` |
| `sug-002, vba_acc_06` | FX 匯率重估 (Month-End Revaluation) | Excel | `Run_FX_Reval` | 4/4 | `vba_store/store/closing/mod_FX_Reval.bas` |
| `vba2_acc_13` | 多幣別金額自動換算 HKD 總表 | Excel | `Convert_To_HKD` | 4/4 | `vba_store/store/closing/mod_FX_To_HKD.bas` |
| `vba2_acc_14` | GL 科目餘額變動方向異常檢查 | Excel | `Check_Abnormal_Balances` | 3/4 | `vba_store/store/closing/mod_GL_Sign_Check.bas` |
| `vba2_xl_14` | 自動在每個群組之間插入空白分隔列 | Excel | `Insert_Blank_Rows_Between_Groups` | 4/4 | `vba_store/store/closing/mod_Group_Gap_Rows.bas` |
| `vba_xl_14` | 自動生成每季 / 每月分組小計 (Subtotals) | Excel | `Add_Group_Subtotals / Remove_Subtotals` | 4/4 | `vba_store/store/closing/mod_Group_Subtotals.bas` |
| `vba2_acc_01` | IFRS 16 租賃攤銷表自動產生器 | Excel | `Build_IFRS16_Schedule` | 3/4 | `vba_store/store/closing/mod_IFRS16_Schedule.bas` |
| `sug-008, vba_xl_02` | CSV / 文字檔批次轉 Excel (UTF-8 安全) | Excel | `Import_UTF8_CSV / Batch_CSV_To_XLSX` | 3/4 | `vba_store/store/closing/mod_Import_UTF8_CSV.bas` |
| `sug-006, vba_acc_02` | ERP 匯出檔自動套用 Journal Entry 檢查 | Excel | `Run_JE_BalanceCheck` | 3/4 | `vba_store/store/closing/mod_JE_BalanceCheck.bas` |
| `vba2_acc_08` | 年假撥備 Leave Provision 自動計算 | Excel | `Calc_Leave_Provision` | 4/4 | `vba_store/store/closing/mod_Leave_Provision.bas` |
| `vba_acc_19` | 大額異動交易 (Materiality) 抽樣標記 | Excel | `Flag_Material_Items` | 3/4 | `vba_store/store/closing/mod_Materiality_Flag.bas` |
| `vba_wd_09` | Excel 產生會議紀錄並直接轉 Word PDF | Excel | `Minutes_To_Word_PDF` | 4/4 | `vba_store/store/closing/mod_Minutes_To_Word.bas` |
| `vba_acc_09` | AP / AR 客戶彙總對賬單產生器 | Excel | `Build_Party_Statements` | 3/4 | `vba_store/store/closing/mod_Party_Statement.bas` |
| `vba_acc_04` | 預付費用 (Prepayment) 攤銷公式自動填入 | Excel | `Build_Prepay_Schedule` | 4/4 | `vba_store/store/closing/mod_Prepay_Amort.bas` |
| `vba_xl_09` | 一鍵自動設定所有工作表列印邊界 | Excel | `Setup_Print_All_Sheets` | 4/4 | `vba_store/store/closing/mod_Print_Setup.bas` |
| `vba2_acc_05` | 香港利得稅兩級制 (8.25% / 16.5%) 試算 | Excel | `Calc_Profits_Tax_Selection / HKProfitsTax` | 4/4 | `vba_store/store/closing/mod_Profits_Tax_TwoTier.bas` |
| `vba_xl_12` | 一鍵鎖定公式格並只開放輸入格 | Excel | `Protect_Formulas_ActiveSheet / Protect_Formulas_AllSheets / Unprotect_All_Sheets` | 4/4 | `vba_store/store/closing/mod_Protect_Formulas.bas` |
| `vba2_xl_19` | 自動為目前表格產生簡易柱狀圖表 | Excel | `Create_Quick_Chart` | 3/4 | `vba_store/store/closing/mod_Quick_Chart.bas` |
| `vba2_xl_10` | 自動產生隨機審計抽樣 (Sample Rows) | Excel | `Take_Random_Sample` | 3/4 | `vba_store/store/closing/mod_Random_Sample.bas` |
| `vba_wd_02` | Excel 表格一鍵貼入 Word 並自動排版 | Word | `Send_Selection_To_Word` | 3/4 | `vba_store/store/closing/mod_Range_To_Word.bas` |
| `closing__mod_Report_Format` | 月結報表一鍵專業排版 (TB / P&L / BS) | Excel | `Report_Format_Standard` | 4/4 | `vba_store/store/closing/mod_Report_Format.bas` |
| `vba2_xl_08` | 一鍵建立標準會計表頭範本 | Excel | `Insert_Report_Header` | 3/4 | `vba_store/store/closing/mod_Report_Header.bas` |
| `vba2_xl_16` | 一鍵檢查並高亮空白必填欄位 | Excel | `Check_Required_Fields / Clear_Required_Highlight` | 3/4 | `vba_store/store/closing/mod_Required_Fields.bas` |
| `vba2_xl_04` | 一鍵解除所有工作表篩選並顯示全部列 | Excel | `Reset_All_Filters` | 4/4 | `vba_store/store/closing/mod_Reset_Filters.bas` |
| `vba2_xl_20` | 活頁簿所有工作表一鍵設為 A1 視角存檔 | Excel | `Reset_All_Sheets_To_A1` | 3/4 | `vba_store/store/closing/mod_Reset_View_A1.bas` |
| `vba_xl_15` | 批量調整資料夾 Excel 所有圖片大小 | Excel | `Resize_Pictures_ActiveWorkbook / Resize_Pictures_InFolder` | 4/4 | `vba_store/store/closing/mod_Resize_Pictures.bas` |
| `vba_acc_18` | 小數尾數 Rounding 差異自動對平 | Excel | `Plug_Rounding_Difference` | 3/4 | `vba_store/store/closing/mod_Rounding_Plug.bas` |
| `vba2_acc_04` | 香港薪俸稅標準 vs 累進試算 | Excel | `Calc_Salaries_Tax / HKSalariesTax` | 4/4 | `vba_store/store/closing/mod_Salaries_Tax.bas` |
| `vba_xl_11` | 工作表名稱批量加前綴 / 後綴 / 改日期 | Excel | `Add_Prefix_Suffix / Replace_In_Names` | 4/4 | `vba_store/store/closing/mod_Sheet_Rename.bas` |
| `vba_xl_03` | 一鍵建立目錄工作表 (Sheet TOC 超連結) | Excel | `Build_Sheet_TOC` | 3/4 | `vba_store/store/closing/mod_Sheet_TOC.bas` |
| `sug-005, vba_xl_01` | 按供應商拆分 AP 明細並另存獨立 xlsx | Excel | `Split_To_Workbooks` | 3/4 | `vba_store/store/closing/mod_Split_ToWorkbooks.bas` |
| `vba_wd_04` | Word 內所有表格自動統一字體與邊框 | Word | `Format_All_Tables` | 4/4 | `vba_store/store/closing/mod_Table_Format.bas` |
| `vba_acc_15` | VAT / GST / 進銷項稅額自動複算 | Excel | `Recalc_Tax` | 4/4 | `vba_store/store/closing/mod_Tax_Recalc.bas` |
| `closing__mod_TB_CheckBalance` | Trial Balance (TB) 借貸平衡檢查 | Excel | `TB_Check_Balance` | 4/4 | `vba_store/store/closing/mod_TB_CheckBalance.bas` |
| `vba_acc_12` | TB 科目映射 P&L / BS 分類檢查 | Excel | `Check_TB_Mapping` | 4/4 | `vba_store/store/closing/mod_TB_MappingCheck.bas` |
| `sug-007` | P&L / Balance Sheet 隱藏空白列 (列印前整理) | Excel | `Hide_Zero_Rows / Show_All_Rows` | 4/4 | `vba_store/store/closing/mod_Toggle_ZeroRows.bas` |
| `vba_xl_04` | 一鍵移除所有隱藏空白列與空白欄 | Excel | `Trim_All_Sheets` | 4/4 | `vba_store/store/closing/mod_Trim_UsedRange.bas` |
| `vba_xl_08` | 批量取消合併儲存格並向下填滿 | Excel | `Unmerge_And_Fill / Fill_Down_Blanks` | 4/4 | `vba_store/store/closing/mod_Unmerge_Fill.bas` |
| `vba2_xl_15` | 將多欄交叉表還原成標準清單 (Unpivot) | Excel | `Unpivot_Selection` | 3/4 | `vba_store/store/closing/mod_Unpivot.bas` |
| `vba_xl_05` | 全活頁簿所有公式轉純數值 (保留格式) | Excel | `Save_Values_Copy` | 4/4 | `vba_store/store/closing/mod_Values_Copy.bas` |
| `vba_acc_20` | 供應商銀行戶口變更風險比對 | Excel | `Compare_Vendor_Banks` | 3/4 | `vba_store/store/closing/mod_Vendor_Bank_Change.bas` |
| `vba2_acc_10` | YoY / MoM 財務比率變動高亮 | Excel | `Highlight_Variances` | 4/4 | `vba_store/store/closing/mod_YoY_MoM_Highlight.bas` |
| `vba2_wd_09` | Word 文件一鍵接受所有追蹤修訂 | Word | `Accept_All_Revisions` | 4/4 | `vba_store/store/export/mod_Accept_Revisions.bas` |
| `export__mod_AutoSearch_CapScreen` | 自動搜尋並截圖匯出 PNG (支援單一 / 多關鍵字) | Excel | `AutoSearch_And_CapScreen` | 4/4 | `vba_store/store/export/mod_AutoSearch_CapScreen.bas` |
| `vba2_xl_17` | 批量將資料夾所有 `.xlsx` 轉存成 PDF | Excel | `Batch_Excel_To_PDF` | 4/4 | `vba_store/store/export/mod_Batch_Excel_To_PDF.bas` |
| `export__mod_Export_BatchPDF` | 批量匯出每張工作表為獨立 PDF | Excel | `Export_All_VisibleSheets_To_PDF` | 4/4 | `vba_store/store/export/mod_Export_BatchPDF.bas` |
| `vba2_wd_07` | Word 自動提取所有標題成大綱清單 | Word | `Export_Headings_Outline` | 4/4 | `vba_store/store/export/mod_Headings_Outline.bas` |
| `vba2_wd_04` | Word 自動將指定關鍵字加粗/標黃 | Word | `Highlight_Keywords / Clear_Keyword_Highlight` | 4/4 | `vba_store/store/export/mod_Highlight_Keywords.bas` |
| `vba2_wd_06` | Word 多份文件合併成單一主報告 | Word | `Merge_Docs_In_Folder` | 4/4 | `vba_store/store/export/mod_Merge_Word_Docs.bas` |
| `vba2_acc_12` | 支票/收據金額轉英文大寫函式 (UDF) | Excel | `NumToWords / Write_Words_Next_To_Selection` | 4/4 | `vba_store/store/export/mod_NumToWords.bas` |
| `export__mod_Outlook_DraftReminder` | 批量建立 Outlook 追數 / 月結提醒草稿 | Excel | `Outlook_Create_Drafts_FromSheet` | 4/4 | `vba_store/store/export/mod_Outlook_DraftReminder.bas` |
| `vba2_wd_02` | Word 文件內所有圖片統一設寬度並置中 | Word | `Resize_All_Pictures` | 4/4 | `vba_store/store/export/mod_Picture_Resize_Center.bas` |
| `vba2_wd_08` | Word 保護文件並鎖定只允許填表單 | Word | `Protect_For_Forms / Unprotect_Document` | 4/4 | `vba_store/store/export/mod_Protect_Form.bas` |
| `vba2_xl_18` | 快速將工作表另存為 UTF-8 CSV | Excel | `Save_Sheet_As_UTF8_CSV` | 4/4 | `vba_store/store/export/mod_Save_UTF8_CSV.bas` |
| `vba2_xl_05` | 批量隱藏或顯示所有含特定字眼工作表 | Excel | `Hide_Sheets_Containing / Show_Sheets_Containing` | 4/4 | `vba_store/store/export/mod_Sheets_By_Keyword.bas` |
| `vba2_wd_01` | Word 批量建立標準表格目錄 | Word | `Build_Table_Index` | 4/4 | `vba_store/store/export/mod_Table_Index.bas` |
| `vba2_wd_05` | Word 表格內所有數值自動靠右對齊 | Word | `Align_Numbers_Right` | 4/4 | `vba_store/store/export/mod_Table_Numbers_Right.bas` |
| `vba2_wd_10` | Excel 批量產生 Word 標籤/信封地址 | Excel | `Build_Address_Labels` | 3/4 | `vba_store/store/export/mod_Word_Labels.bas` |
| `vba2_wd_03` | Word 批量轉為純文字 `.txt` 檔案 | Word | `Batch_Word_To_Text` | 4/4 | `vba_store/store/export/mod_Word_To_Text.bas` |
| `vba2_xl_13` | 一鍵複製所有工作表名稱到清單 | Excel | `List_All_Sheets` | 3/4 | `vba_store/store/files/mod_List_Sheet_Names.bas` |
| `vba2_xl_02` | 雙欄文字智能合併 (保留日期格式) | Excel | `Merge_Selected_Columns` | 4/4 | `vba_store/store/files/mod_Merge_Columns.bas` |
| `files__mod_Merge_Workbooks` | 批量合併資料夾內多個 Excel 檔案 | Excel | `Merge_All_Workbooks_In_Folder` | 4/4 | `vba_store/store/files/mod_Merge_Workbooks.bas` |
| `vba2_xl_06` | 工作表按字母或指定清單重新排序 | Excel | `Sort_Sheets_AZ / Sort_Sheets_By_List` | 3/4 | `vba_store/store/files/mod_Sort_Sheets.bas` |
| `files__mod_Split_ByColumn` | 按指定欄位自動拆分工作表 (如 Department / Vendor) | Excel | `Split_Sheet_By_Column` | 3/4 | `vba_store/store/files/mod_Split_ByColumn.bas` |
| `vba_acc_05` | 應計費用 (Accrual) 到期未沖銷標紅 | Excel | `Flag_Overdue_Accruals` | 4/4 | `vba_store/store/reconciliation/mod_Accrual_Aging.bas` |
| `reconciliation__mod_APAR_AgingFlag` | AP / AR 賬齡自動分組 (Aging Bucket) | Excel | `APAR_Calculate_Aging` | 4/4 | `vba_store/store/reconciliation/mod_APAR_AgingFlag.bas` |
| `reconciliation__mod_BankRec_Match` | Bank Rec 自動金額核對 (1-to-1) | Excel | `BankRec_AutoMatch_ByAmount` | 4/4 | `vba_store/store/reconciliation/mod_BankRec_Match.bas` |
| `vba_wd_10` | 審計詢證函批量建立並存 Outlook 草稿 | Excel | `Build_Confirmation_Drafts` | 4/4 | `vba_store/store/reconciliation/mod_Confirmations_Outlook.bas` |
| `vba_xl_18` | 快速產生工作表欄位差異對照報告 | Excel | `Compare_Headers` | 3/4 | `vba_store/store/reconciliation/mod_Header_Compare.bas` |
| `vba_wd_06` | Word 頁首頁尾批量更新（公司標誌/日期） | Word | `Update_Active_Document / Update_All_Documents_InFolder` | 4/4 | `vba_store/store/reconciliation/mod_HeaderFooter.bas` |
| `vba2_xl_09` | 批量檢查重複值並自動填色標示 | Excel | `Highlight_Duplicates_In_Selection / Clear_Duplicate_Highlight` | 4/4 | `vba_store/store/reconciliation/mod_Highlight_Duplicates.bas` |
| `sug-001, vba_acc_01` | Intercompany 對賬自動差異表 | Excel | `Run_IC_Recon` | 4/4 | `vba_store/store/reconciliation/mod_IC_Recon.bas` |
| `vba2_acc_20` | Journal Entry 自動加上標準敘述編號 | Excel | `Assign_JE_Ref_Numbers` | 4/4 | `vba_store/store/reconciliation/mod_JE_RefNo.bas` |
| `vba_wd_07` | Word 刪除所有空白段落與多餘空行 | Word | `Remove_Empty_Paragraphs` | 4/4 | `vba_store/store/reconciliation/mod_Remove_EmptyParas.bas` |
| `vba_xl_16` | 多工作表欄位順序自動對齊重排 | Excel | `Reorder_Columns_To_Standard` | 3/4 | `vba_store/store/reconciliation/mod_Reorder_Columns.bas` |
| `vba2_acc_16` | 整數大額手工傳票篩選器 | Excel | `Flag_Round_Large_JE` | 3/4 | `vba_store/store/reconciliation/mod_Round_Amount_JE.bas` |
| `vba2_acc_07` | 三方對數 PO / GRN / Invoice 標差異 | Excel | `Run_Three_Way_Match` | 3/4 | `vba_store/store/reconciliation/mod_Three_Way_Match.bas` |
| `vba2_acc_15` | 週末/公眾假期入帳交易抽查標記 | Excel | `Flag_Weekend_Holiday_Postings` | 3/4 | `vba_store/store/reconciliation/mod_Weekend_Holiday_JE.bas` |
| `vba_wd_03` | Word 批量文字搜尋取代（保留格式） | Word | `Batch_Replace_In_Folder` | 4/4 | `vba_store/store/reconciliation/mod_Word_BatchReplace.bas` |
| `vba_wd_01` | Excel 名單自動批量生成 Word 函件 | Excel | `Make_Word_Letters` | 4/4 | `vba_store/store/reconciliation/mod_Word_MailMerge.bas` |
