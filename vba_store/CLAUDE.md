# CLAUDE.md

請先遵守 [AGENTS.md](./AGENTS.md) 入面嘅全部規則（特別係 **VBA 開發標準** 同 **zh-hk 回覆**）。

## 快速接手步驟（慳 Token 模式）
1. 只讀 `HANDOFF.md`（知道上次做到邊）
2. 如要查現有模組，只讀 `INDEX.md`（**唔好掃描成個 `store/` 資料夾**）
3. 只喺用戶指明要改邊個 `.bas` 或做邊個建議時，先打開對應檔案。

## 交接紀律
- 完成任務後，簡短更新 `HANDOFF.md` 嘅 `Latest Done` 同 `Next Step`（每項 1 行）。
- 新增或修改模組後，提醒或執行 `scripts/sync_catalog.ps1` 同步 `data/catalog.js` 同 `INDEX.md`。
