# HANDOFF.md — 跨 AI 交接狀態板

> **保持精簡（30 行以內）**：只記錄「目前狀態」、「剛完成」、「下一步」，唔好貼長代碼。

## Current Status
- **Last Updated**: 2026-12-20
- **Active Agent**: Gemini
- **Store Version**: v2.1 (VBA + Python 統一版 + 側邊欄 UI)
- **Ready Modules**: 18 個（10 VBA `.bas` + 8 Python `.py`）+ 16 項統一建議

## Latest Done
- 新增 Python 腳本 `python/store/excel/ar_aging_report.py`（AR Aging 0-30/31-60/61-90/90+）並登記入 `registry.json`
- 重做 `index.html` 為深藍側邊欄 UI：總覽工作流卡、雙語篩選、中文 `.md` 預覽、即時動態 AI 交接摘要
- 升級 `建議與 AI Prompt 區`：加入「記低新靈感」表單（`localStorage` 持久化）+ 兩欄式 Prompt 產生器
- 重新執行 `scripts/sync_catalog.ps1` 更新 `data/catalog.js`、`docs/` 同 `INDEX.md`

## Next Step (Backlog)
- 用戶透過 GitHub Desktop 上傳此統一資料夾到 Private GitHub Repo 並連接 Netlify 部署
- 後續新增 `.bas` 放 `store/<分類>/`、新增 `.py` 放 `python/store/<分類>/`，再行 `scripts/sync_catalog.ps1`

## Notes for Next AI
- 公司環境假設：Windows + Microsoft Excel (Office 365 / 2019+) + Outlook (Draft Email 用)
- 回覆語言：zh-hk
