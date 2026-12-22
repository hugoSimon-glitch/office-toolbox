# PY + VBA 自動化 100 選（總覽目錄）

> Python 新增 **50** 項（共 58 項）· VBA 新增 **50** 項（共 58 項）
> 全部已匯入網頁控制台 **「💡 建議與 AI Prompt」**，可直接搜尋、建立草稿骨架或複製 AI Prompt！

## Python 50 選（會計 / 爬蟲 / 資料庫 / Word / Excel）

| ID | 標題 | 難度 | 預計慳時 | 套件 |
| --- | --- | --- | --- | --- |
| `py_acc_01` | Intercompany 集團往來對帳表 | 中 | 每月 2 小時 | `pandas, openpyxl` |
| `py_acc_02` | AP 應付帳款帳齡分析 (0-30/31-60/61-90/90+) | 低 | 每週 1 小時 | `pandas, openpyxl` |
| `py_acc_03` | 應計費用 (Accrual) 月底沖銷追蹤 | 中 | 每月 1 小時 | `pandas, openpyxl` |
| `py_acc_04` | 預付費用 (Prepayment) 攤銷時間表 | 低 | 每月 45 分鐘 | `pandas, openpyxl` |
| `py_acc_05` | Journal Entry (JE) 借貸平衡檢查 | 低 | 每週 30 分鐘 | `pandas, openpyxl` |
| `py_acc_06` | 外幣餘額月底匯率重估 (FX Revaluation) | 中 | 每月 1 小時 | `pandas, openpyxl` |
| `py_acc_07` | Budget vs Actual 預算差異分析表 | 低 | 每月 1 小時 | `pandas, openpyxl` |
| `py_acc_08` | 員工報銷單據合規檢查 | 中 | 每月 45 分鐘 | `pandas, openpyxl` |
| `py_acc_09` | 銀行存款餘額調節表 (Bank Rec Template) | 中 | 每月 1.5 小時 | `pandas, openpyxl` |
| `py_acc_10` | Trial Balance 一鍵映射至 P&L / BS | 中 | 每月 2 小時 | `pandas, openpyxl` |
| `py_scr_01` | 每日外幣匯率自動抓取存 Excel | 低 | 每週 20 分鐘 | `requests, beautifulsoup4, pandas` |
| `py_scr_02` | 香港政府公告 / 稅務局新聞監察 | 中 | 每週 30 分鐘 | `requests, beautifulsoup4` |
| `py_scr_03` | 上市公司公告 / 財報 PDF 連結收集 | 中 | 每月 1 小時 | `requests, beautifulsoup4` |
| `py_scr_04` | 股票收市價與股息歷史抓取 | 低 | 每週 30 分鐘 | `requests, pandas` |
| `py_scr_05` | 電商 / 供應商商品價格變動追蹤 | 中 | 每週 45 分鐘 | `requests, beautifulsoup4, pandas` |
| `py_scr_06` | 公開網頁 HTML 表格一鍵轉 Excel | 低 | 每次 15 分鐘 | `pandas, lxml, requests` |
| `py_scr_07` | 網頁 PDF / Excel 附件批量下載器 | 低 | 每次 20 分鐘 | `requests, beautifulsoup4` |
| `py_scr_08` | RSS 新聞摘要自動收集器 | 低 | 每日 15 分鐘 | `requests, lxml` |
| `py_scr_09` | 網站連結死鏈 (404 Broken Link) 檢查 | 低 | 每次 20 分鐘 | `requests, beautifulsoup4` |
| `py_scr_10` | 公開 API JSON 數據定期抓取消化 | 低 | 每週 30 分鐘 | `requests, pandas` |
| `py_db_01` | 多份 Excel 批量匯入 SQLite 資料庫 | 低 | 每月 1 小時 | `sqlite3, pandas` |
| `py_db_02` | SQLite 查詢結果一鍵匯出多表 Excel | 低 | 每週 30 分鐘 | `sqlite3, pandas, openpyxl` |
| `py_db_03` | SQLite 資料庫自動備份與版本命名 | 低 | 每週 15 分鐘 | `sqlite3, shutil` |
| `py_db_04` | 跨月份歷史交易 SQL 快速對數 | 中 | 每月 1.5 小時 | `sqlite3, pandas` |
| `py_db_05` | CSV 欄位型態與空值品質稽核 | 低 | 每次 20 分鐘 | `sqlite3, pandas` |
| `py_db_06` | ERP 匯出檔差異同步 (Upsert) | 高 | 每週 1 小時 | `sqlite3, pandas` |
| `py_db_07` | 資料庫結構 (Schema) 自動產生中文 MD | 低 | 每次 15 分鐘 | `sqlite3` |
| `py_db_08` | 大型 CSV 分批轉入 SQLite 防爆記憶體 | 中 | 每次 30 分鐘 | `sqlite3, pandas` |
| `py_db_09` | 資料庫重複主鍵 / 孤兒紀錄檢查 | 中 | 每月 30 分鐘 | `sqlite3, pandas` |
| `py_db_10` | 簡易記帳 SQLite CLI / CSV 雙向同步 | 中 | 每週 20 分鐘 | `sqlite3, csv` |
| `py_doc_01` | Excel 名單批量套印 Word 信件/通知書 | 中 | 每月 2 小時 | `python-docx, pandas` |
| `py_doc_02` | 批量產生標準發票 / 收據 Word 檔 | 中 | 每月 1.5 小時 | `python-docx, pandas` |
| `py_doc_03` | Word 內所有表格批量提取轉 Excel | 低 | 每次 30 分鐘 | `python-docx, pandas, openpyxl` |
| `py_doc_04` | 多份 Word 文件自動合併成一本 | 低 | 每次 20 分鐘 | `python-docx` |
| `py_doc_05` | Word 批量文字取代 (合約年度/公司名) | 低 | 每次 15 分鐘 | `python-docx` |
| `py_doc_06` | Word 合同關鍵條款/日期/金額抽取 | 中 | 每次 40 分鐘 | `python-docx, re, pandas` |
| `py_doc_07` | 會議紀錄 Word 自動產生 Action Items 表 | 低 | 每週 20 分鐘 | `python-docx, re` |
| `py_doc_08` | 財務摘要自動填入 Word 月結報告 | 中 | 每月 1 小時 | `python-docx, pandas` |
| `py_doc_09` | Word 文件字數、標題結構與圖片統計 | 低 | 每次 10 分鐘 | `python-docx` |
| `py_doc_10` | 審計詢證函 (Confirmation) 批量生成 | 中 | 年結 3 小時 | `python-docx, pandas` |
| `py_xl_01` | 總表按部門/客戶拆分獨立 Excel 檔 | 低 | 每月 1 小時 | `pandas, openpyxl` |
| `py_xl_02` | Excel 多工作表一鍵合併成單一總表 | 低 | 每週 30 分鐘 | `pandas, openpyxl` |
| `py_xl_03` | 自動套用會計專業排版與條件格式 | 中 | 每月 45 分鐘 | `openpyxl` |
| `py_xl_04` | 兩份 Excel 欄位結構與數值差異比較 | 中 | 每週 40 分鐘 | `pandas, openpyxl` |
| `py_xl_05` | 批量清理空格、全形字元與文字數字 | 低 | 每週 30 分鐘 | `pandas, openpyxl` |
| `py_xl_06` | 智能模糊比對 (Fuzzy Match 供應商名) | 中 | 每月 1 小時 | `pandas, difflib` |
| `py_xl_07` | Excel 大型檔案轉輕量 Parquet/CSV | 低 | 每次 20 分鐘 | `pandas` |
| `py_xl_08` | 多維度樞紐匯總 (Pivot Summary Generator) | 低 | 每週 30 分鐘 | `pandas, openpyxl` |
| `py_xl_09` | Excel 內含公式錯誤 (#REF/#DIV/0/#N/A) 掃描 | 低 | 每月 20 分鐘 | `openpyxl` |
| `py_xl_10` | 自動產生月度趨勢圖並嵌入 Excel | 中 | 每月 40 分鐘 | `openpyxl` |

## VBA 50 選（會計 / Excel / Word）

| ID | 標題 | 分類 | 難度 | 預計慳時 |
| --- | --- | --- | --- | --- |
| `vba_acc_01` | Intercompany 雙表自動對賬差異表 | `reconciliation` | 中 | 每月 2 小時 |
| `vba_acc_02` | JE 逐張傳票借貸平衡檢查 | `reconciliation` | 中 | 每週 45 分鐘 |
| `vba_acc_03` | Bank Statement 日期格式統一修復 | `cleaning` | 易 | 每週 30 分鐘 |
| `vba_acc_04` | 預付費用 (Prepayment) 攤銷公式自動填入 | `closing` | 易 | 每月 30 分鐘 |
| `vba_acc_05` | 應計費用 (Accrual) 到期未沖銷標紅 | `closing` | 易 | 每月 30 分鐘 |
| `vba_acc_06` | FX 月底匯率重估計算器 | `closing` | 中 | 每月 1 小時 |
| `vba_acc_07` | Budget vs Actual 超支項目自動標色 | `closing` | 易 | 每月 30 分鐘 |
| `vba_acc_08` | 重複發票偵測 (Vendor+Date+Amount) | `reconciliation` | 中 | 每月 45 分鐘 |
| `vba_acc_09` | AP / AR 客戶彙總對賬單產生器 | `reconciliation` | 中 | 每月 1.5 小時 |
| `vba_acc_10` | 現金流 (Cash Flow) 週度滾動預測表 | `closing` | 中 | 每週 45 分鐘 |
| `vba_acc_11` | 固定資產折舊表一鍵重算 (SL / DB) | `closing` | 中 | 每季 1 小時 |
| `vba_acc_12` | TB 科目映射 P&L / BS 分類檢查 | `closing` | 易 | 每月 30 分鐘 |
| `vba_acc_13` | Audit Trail 改動紀錄工作表自動記錄 | `reconciliation` | 中 | 每月 30 分鐘 |
| `vba_acc_14` | 支票號碼連號斷號檢查 | `reconciliation` | 易 | 每月 20 分鐘 |
| `vba_acc_15` | VAT / GST / 進銷項稅額自動複算 | `closing` | 易 | 每月 30 分鐘 |
| `vba_acc_16` | 香港 MPF 供款上限下限核對 | `closing` | 易 | 每月 30 分鐘 |
| `vba_acc_17` | 月結 Checklist 進度燈號儀表板 | `closing` | 易 | 每月 30 分鐘 |
| `vba_acc_18` | 小數尾數 Rounding 差異自動對平 | `reconciliation` | 中 | 每月 20 分鐘 |
| `vba_acc_19` | 大額異動交易 (Materiality) 抽樣標記 | `reconciliation` | 易 | 年結 1 小時 |
| `vba_acc_20` | 供應商銀行戶口變更風險比對 | `reconciliation` | 中 | 每月 30 分鐘 |
| `vba_xl_01` | 按欄位拆分並另存獨立 .xlsx 檔案 | `files` | 中 | 每月 1 小時 |
| `vba_xl_02` | 批量將資料夾 CSV 轉存為 .xlsx | `files` | 易 | 每週 30 分鐘 |
| `vba_xl_03` | 一鍵建立目錄工作表 (Sheet TOC 超連結) | `closing` | 易 | 每次 15 分鐘 |
| `vba_xl_04` | 一鍵移除所有隱藏空白列與空白欄 | `cleaning` | 易 | 每週 20 分鐘 |
| `vba_xl_05` | 全活頁簿所有公式轉純數值 (保留格式) | `export` | 易 | 每月 20 分鐘 |
| `vba_xl_06` | 批量清除所有外部連結 (Break Links) | `cleaning` | 易 | 每月 20 分鐘 |
| `vba_xl_07` | 兩張工作表逐格比對差異高亮 | `reconciliation` | 中 | 每週 40 分鐘 |
| `vba_xl_08` | 批量取消合併儲存格並向下填滿 | `cleaning` | 易 | 每週 30 分鐘 |
| `vba_xl_09` | 一鍵自動設定所有工作表列印邊界 | `export` | 易 | 每月 30 分鐘 |
| `vba_xl_10` | 條件篩選結果一鍵複製至新工作表 | `files` | 易 | 每週 20 分鐘 |
| `vba_xl_11` | 工作表名稱批量加前綴 / 後綴 / 改日期 | `files` | 易 | 每月 15 分鐘 |
| `vba_xl_12` | 一鍵鎖定公式格並只開放輸入格 | `closing` | 易 | 每月 25 分鐘 |
| `vba_xl_13` | 公式錯誤 (#REF/#DIV/0/#N/A) 總清單 | `cleaning` | 易 | 每月 20 分鐘 |
| `vba_xl_14` | 自動生成每季 / 每月分組小計 (Subtotals) | `closing` | 中 | 每季 40 分鐘 |
| `vba_xl_15` | 批量調整資料夾 Excel 所有圖片大小 | `cleaning` | 易 | 每次 15 分鐘 |
| `vba_xl_16` | 多工作表欄位順序自動對齊重排 | `cleaning` | 中 | 每月 30 分鐘 |
| `vba_xl_17` | 一鍵移除所有重複條件格式規則 | `cleaning` | 易 | 每月 20 分鐘 |
| `vba_xl_18` | 快速產生工作表欄位差異對照報告 | `reconciliation` | 易 | 每次 20 分鐘 |
| `vba_xl_19` | 自動匯總多個活頁簿指定單一儲存格 | `files` | 中 | 每月 1 小時 |
| `vba_xl_20` | 活頁簿一鍵安全備份至 Backup 子資料夾 | `export` | 易 | 每日 10 分鐘 |
| `vba_wd_01` | Excel 名單自動批量生成 Word 函件 | `export` | 中 | 每月 2 小時 |
| `vba_wd_02` | Excel 表格一鍵貼入 Word 並自動排版 | `export` | 易 | 每月 45 分鐘 |
| `vba_wd_03` | Word 批量文字搜尋取代（保留格式） | `export` | 易 | 每次 20 分鐘 |
| `vba_wd_04` | Word 內所有表格自動統一字體與邊框 | `export` | 易 | 每次 30 分鐘 |
| `vba_wd_05` | Word 批量另存為 PDF（附日期檔名） | `export` | 易 | 每月 30 分鐘 |
| `vba_wd_06` | Word 頁首頁尾批量更新（公司標誌/日期） | `export` | 易 | 每次 20 分鐘 |
| `vba_wd_07` | Word 刪除所有空白段落與多餘空行 | `cleaning` | 易 | 每次 15 分鐘 |
| `vba_wd_08` | Word 文件內註解 (Comments) 匯出 Excel | `export` | 中 | 每次 30 分鐘 |
| `vba_wd_09` | Excel 產生會議紀錄並直接轉 Word PDF | `export` | 中 | 每週 30 分鐘 |
| `vba_wd_10` | 審計詢證函批量建立並存 Outlook 草稿 | `export` | 中 | 年結 3 小時 |