# AGENTS.md — 多 AI 通用協作指引

本專案由 **Claude** 與 **Gemini**（包括 Antigravity）交替協作。

1. **回覆語言**：繁體中文（香港用語 zh-hk）。
2. **架構概要**：請參閱 `CLAUDE.md`（單一真實來源，避免重複維護）。
3. **交接習慣**：
   - 開始前先睇 `TASK_LOG.md` 最新 5 行。
   - 完成功能或修正後，更新 `TASK_LOG.md`。
   - 新增或改動 Python / VBA 工具，必須更新 `tool_specs.json`（工作表名 + 欄位對照，格式見 `CLAUDE.md`），再行 `python tests/check_tool_specs.py`。
   - 紀錄開頭註明邊個做：`[Claude]` 或 `[Gemini]`；未做完就寫明做到邊、下一步係乜。
   - 改檔前先行 `git status`：有唔係自己做嘅未提交改動，唔好覆蓋、還原或者代為提交；同一時間唔好兩個 AI 改同一個檔案。
4. **安全原則**：
   - 所有檔案路徑操作必須限制喺本專案目錄內（防止 Path Traversal）。
   - `workspace/data_in/` 與 `workspace/data_out/` 可能包含真實會計數據，建議切勿隨便將內容貼上外部服務。
