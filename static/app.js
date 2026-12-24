// Office Toolbox Frontend Logic (zh-hk)

const TAB_META = {
  overview: { title: "總覽", sub: "統一管理日常會計 Python 腳本、Excel VBA 模組、工作區與自動化靈感" },
  store: { title: "Python 工具庫 (Store)", sub: "分類存放、搜尋與一鍵執行已完成嘅會計 Python 腳本" },
  vba: { title: "VBA 模組庫 (.bas)", sub: "瀏覽、搜尋、品質檢查、一鍵複製或下載匯入 Excel" },
  combined: { title: "🔗 PY + VBA 組合與工作流", sub: "月結 / 審計串聯批次執行 + 統一瀏覽全部 Python & VBA 工具" },
  uat: { title: "✅ UAT Toolbox", sub: "由計劃到簽收 8 個階段，Python 同 VBA 工具、項目進度同現成流程集中一頁" },
  workspace: { title: "Python 工作區 (Workspace)", sub: "撰寫草稿、語法檢查、測試執行，完成後可一鍵發佈至工具庫" },
  "vba-workspace": { title: "VBA 工作區 (.bas Drafts)", sub: "撰寫 VBA 草稿、即時品質檢查、自動改名，完成後可一鍵發佈至 VBA 模組庫" },
  suggest: { title: "建議與 AI Prompt 區 (Suggest)", sub: "Python / VBA 會計自動化靈感庫 + 慳 Token AI Prompt 範本產生器" },
  formula: { title: "🧮 Excel 公式", sub: "公式分析、一鍵修復、拼裝器、收藏夾、32 條常用範本及 164 項中英速查手冊（含 Excel 2024 新函數）" },
  "excel-tools": { title: "🧰 Excel 小工具", sub: "金額大寫、欄位互換、日期序號、數字格式代碼、清單轉換、工作表清理、條件格式與快捷鍵" },
  "word-tools": { title: "📝 Word 小工具", sub: "功能變數代碼、尋找取代公式、VBA 函式、快捷鍵與現有 Word 工具" },
  "pdf-tools": { title: "📄 PDF 小工具", sub: "合併、拆分、轉換、加密、壓縮與比較 PDF" },
  settings: { title: "⚙️ 系統設定", sub: "自訂本機預設 📂 輸入夾、📤 輸出夾與執行選項（即時生效）" },
};

const CAT_LABELS = {
  excel: "📊 Excel / 對數",
  invoice_pdf: "🧾 發票 / PDF",
  tax_finance: "💰 稅務 / 財務",
  word: "📝 Word / 文件",
  web: "🌐 網頁 / 爬蟲",
  database: "🗄️ 資料庫 / SQL",
  automation: "⚙️ 自動歸檔 / 提醒",
};

let currentCategory = "all";
let currentVbaCategory = "all";
let currentTool = null;
let currentVbaModule = null;
let currentDraft = "";
let currentVbaDraft = "";
let promptTemplates = [];
let selectedPrompt = null;

function toast(msg) {
  const el = document.getElementById("toast");
  el.textContent = msg;
  el.classList.remove("hidden");
  clearTimeout(window._toastTimer);
  window._toastTimer = setTimeout(() => el.classList.add("hidden"), 2600);
}

// 伺服器停止操作（例如資料檔損壞）時，一定要話俾用戶知
const nativeFetch = window.fetch.bind(window);
window.fetch = async (...args) => {
  const res = await nativeFetch(...args);
  if (res.status === 500 || res.status === 403) {
    res.clone().json().then((d) => d.error && toast(d.error)).catch(() => {});
  }
  return res;
};

function escapeHtml(s) {
  return String(s ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function fmtSize(bytes) {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
}

async function copyText(text, successMsg = "已複製到剪貼簿！") {
  try {
    await navigator.clipboard.writeText(text);
    toast(successMsg);
  } catch {
    const ta = document.createElement("textarea");
    ta.value = text;
    document.body.appendChild(ta);
    ta.select();
    document.execCommand("copy");
    ta.remove();
    toast(successMsg);
  }
}

function switchTab(tab) {
  document.querySelectorAll(".nav-btn").forEach((b) => {
    b.classList.toggle("active", b.dataset.tab === tab);
  });
  document.querySelectorAll(".tab-panel").forEach((p) => {
    p.classList.toggle("active", p.id === `tab-${tab}`);
  });
  const meta = TAB_META[tab] || TAB_META.overview;
  document.getElementById("page-title").textContent = meta.title;
  document.getElementById("page-sub").textContent = meta.sub;

  if (tab === "overview") loadOverview();
  if (tab === "store") loadStore();
  if (tab === "vba") loadVbaStore();
  if (tab === "combined") {
    loadWorkflows();
    loadCombined();
  }
  if (tab === "uat") loadUatTab();
  if (tab === "workspace") {
    loadDrafts();
    loadFiles();
  }
  if (tab === "vba-workspace") {
    loadVbaDrafts();
  }
  if (tab === "suggest") {
    loadIdeas();
    loadVbaIdeas();
    loadPrompts();
  }
  if (tab === "formula") {
    loadFormulaTemplates();
    loadSavedFormulas();
    loadFormulaCheckbook();
    buildFormula();
  }
  if (tab === "excel-tools") {
    renderExcelMiniTools();
  }
  if (tab === "word-tools") {
    loadWordTools();
  }
  if (tab === "pdf-tools") {
    loadPdfTools();
  }
  if (tab === "settings") {
    loadSettings();
  }
}

function scrollIfAtBottom(el, update) {
  const atBottom = el.scrollHeight - el.scrollTop - el.clientHeight < 40;
  update();
  if (atBottom) el.scrollTop = el.scrollHeight;
}

function runHeader(d) {
  return d.command
    ? `▶ ${d.command}\n📂 執行位置：${d.work_dir}\n📥 輸入夾：${d.data_in}\n🕒 開始：${d.started}\n${"─".repeat(40)}\n`
    : "";
}

// 送出執行要求，同時每 0.4 秒攞一次新輸出；完成後先回傳結果。
// 如果期間用戶開咗另一個工具，current() 會係 false，就唔好再寫入個視窗。
async function runWithLiveOutput(url, payload, consoleEl, metaEl) {
  const run_id = crypto.randomUUID();
  consoleEl.dataset.run = run_id;
  const current = () => consoleEl.dataset.run === run_id;
  let done = false;
  let pos = 0;
  let started = false;
  const poll = async () => {
    while (!done && current()) {
      await new Promise((r) => setTimeout(r, 400));
      const res = await nativeFetch(`/api/runs/${run_id}?pos=${pos}`).catch(() => null);
      if (!res || !res.ok) continue; // 未開始，或者 server 仲係舊版
      const d = await res.json();
      if (done || !current()) return;
      scrollIfAtBottom(consoleEl, () => {
        if (!started) consoleEl.textContent = runHeader(d);
        started = true;
        pos = d.pos;
        if (d.text) consoleEl.append(d.text);
      });
      metaEl.textContent = `⏳ 執行中 · ${Math.round(d.elapsed)}s（上限 ${d.timeout}s）`;
    }
  };
  poll();
  let r;
  try {
    const res = await fetch(url, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ ...payload, run_id }),
    });
    r = await res.json();
  } catch {
    r = { error: "連接中斷，攞唔到執行結果。請檢查 start.bat 嘅黑色視窗係咪仲開緊。" };
  }
  done = true;
  return { r, current: current() };
}

let _consoleObserver = null;

function openConsolePopup(sourceId, title) {
  const src = document.getElementById(sourceId);
  if (!src) return;
  const content = document.getElementById("mcf-content");
  document.getElementById("mcf-title").textContent = title || "完整執行結果";
  const meta = document.getElementById(sourceId.replace("console", "run-meta"));
  const sync = () => scrollIfAtBottom(content, () => {
    content.textContent = src.textContent || "（無輸出內容）";
    content.classList.toggle("is-error", src.classList.contains("is-error"));
    document.getElementById("mcf-sub").textContent = (meta && meta.textContent) || "支援自動換行切換與一鍵複製";
  });
  sync();
  // 執行期間同步更新大視窗
  if (_consoleObserver) _consoleObserver.disconnect();
  _consoleObserver = new MutationObserver(sync);
  _consoleObserver.observe(src, { childList: true, characterData: true, subtree: true, attributes: true, attributeFilter: ["class"] });
  if (meta) _consoleObserver.observe(meta, { childList: true });
  content.style.whiteSpace = "pre-wrap";
  document.getElementById("modal-console-full").classList.remove("hidden");
}

function toggleConsoleWrap() {
  const content = document.getElementById("mcf-content");
  if (!content) return;
  content.style.whiteSpace = content.style.whiteSpace === "pre" ? "pre-wrap" : "pre";
}

function closeModal(id) {
  document.getElementById(id).classList.add("hidden");
}

async function openFolder(bucket) {
  const res = await fetch(`/api/open-folder/${bucket}`, { method: "POST" });
  const data = await res.json();
  if (data.ok) toast(`已打開資料夾：${bucket}`);
  else toast(data.error || "無法打開資料夾");
}

// ---------- Overview ----------

let _favorites = { py: [], vba: [] };

async function loadFavorites() {
  try {
    const res = await fetch("/api/favorites");
    const data = await res.json();
    if (data.ok) _favorites = data.favorites || { py: [], vba: [] };
  } catch {}
  renderFavoritesBar();
}

async function toggleFavorite(kind, id, ev) {
  if (ev) ev.stopPropagation();
  const res = await fetch("/api/favorites/toggle", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ kind, id }),
  });
  const data = await res.json();
  if (!data.ok) return;
  _favorites = data.favorites;
  toast(data.pinned ? "已釘選至總覽常用列 ⭐" : "已取消釘選");
  renderFavoritesBar();
  if (kind === "py") {
    loadStore();
    if (pdfTools.length) renderPdfTools();
  }
  else loadVbaStore();
}

function renderFavoritesBar() {
  const el = document.getElementById("favorites-bar");
  if (!el) return;
  const pyList = _favorites.py || [];
  const vbaList = _favorites.vba || [];
  if (!pyList.length && !vbaList.length) {
    el.innerHTML = `<span class="empty-msg" style="padding:4px;">暫無釘選工具 — 去 Python 工具庫或 VBA 模組庫撳卡片右上角粒星 ☆ 即可釘選！</span>`;
    return;
  }
  const chips = [
    ...pyList.map(
      (id) =>
        `<button type="button" class="pill" style="border-color:#93c5fd;background:#eff6ff;color:#1e40af;" onclick="openToolModal('${escapeHtml(id)}')">⭐ PY: ${escapeHtml(id)}</button>`
    ),
    ...vbaList.map(
      (id) =>
        `<button type="button" class="pill" style="border-color:#6ee7b7;background:#ecfdf5;color:#065f46;" onclick="openVbaModal('${escapeHtml(id)}')">⭐ VBA: ${escapeHtml(id.split("__").pop())}</button>`
    ),
  ];
  el.innerHTML = chips.join("");
}

async function generateHubManual() {
  toast("正在產生合併版 HUB_MANUAL.md…");
  const res = await fetch("/api/docs/hub-manual", { method: "POST" });
  const data = await res.json();
  if (!data.ok) return toast("產生失敗");
  showMarkdownModal(
    "📚 總使用手冊 (HUB_MANUAL.md)",
    `已儲存至專案根目錄及 data_out/HUB_MANUAL.md · Python ${data.py_count} + VBA ${data.vba_count}`,
    data.markdown,
    "/api/files/download/data_out/HUB_MANUAL.md"
  );
  loadOverview();
}

async function resetToolPreset() {
  if (!currentTool) return;
  await fetch(`/api/store/${currentTool.id}/presets`, { method: "DELETE" });
  toast("已重設上次參數記憶");
  openToolModal(currentTool.id);
}

async function runDataMask() {
  const filename = document.getElementById("mask-filename").value.trim();
  const columns = document.getElementById("mask-columns").value.trim();
  const prefix = document.getElementById("mask-prefix").value.trim() || "MASK";
  const resEl = document.getElementById("mask-result");
  if (!filename || !columns) return toast("請填寫檔名同要匿名化嘅欄位名");
  const res = await fetch("/api/mask-file", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ filename, columns, prefix }),
  });
  const data = await res.json();
  if (!data.ok) return toast(data.error || "脫敏失敗");
  resEl.innerHTML =
    `<span class="badge-ok">✓ 已匿名化 ${data.rows} 行（${data.unique_tokens} 個唯一代號）</span>` +
    `<a class="out-chip" href="/api/files/download/data_out/${encodeURIComponent(data.masked_file)}" target="_blank">⬇ ${escapeHtml(data.masked_file)}（可俾 AI 睇）</a>` +
    `<a class="out-chip" style="border-color:#fca5a5;background:#fef2f2;color:#991b1b;" href="/api/files/download/data_out/${encodeURIComponent(data.mapping_file)}" target="_blank">🔒 ${escapeHtml(data.mapping_file)}（只留本地）</a>`;
  toast("匿名化完成！");
  loadOverview();
}

async function clearDataOut() {
  if (!confirm(`確定清空「${activeProjectName()}」輸出夾入面所有檔案？\n${_projects.data_out || "data_out"}`)) return;
  const res = await fetch("/api/settings/clear-data-out", { method: "POST" });
  const data = await res.json();
  if (data.ok) {
    toast(`已清理 ${data.removed} 個暫存檔`);
    loadFiles();
    loadOverview();
  } else toast(data.error || "清理失敗");
}

async function loadOverview() {
  loadFavorites();
  const res = await fetch("/api/overview");
  const data = await res.json();
  const c = data.counts;
  document.getElementById("stat-tools").textContent = c.tools;
  document.getElementById("stat-vba").textContent = c.vba ?? 0;
  document.getElementById("stat-drafts").textContent = c.drafts;
  document.getElementById("stat-ideas").textContent = c.ideas_todo;

  document.getElementById("badge-tools").textContent = c.tools;
  document.getElementById("badge-vba").textContent = c.vba ?? 0;
  document.getElementById("badge-uat").textContent = c.uat ?? 0;
  document.getElementById("badge-drafts").textContent = c.drafts;
  const vbBadge = document.getElementById("badge-vba-drafts");
  if (vbBadge) vbBadge.textContent = c.vba_drafts ?? 0;
  document.getElementById("badge-ideas").textContent = c.ideas_todo;
  document.getElementById("py-version").textContent = `Python ${data.python_version}`;

  const histEl = document.getElementById("history-list");
  window._historyCache = data.history || [];
  if (!window._historyCache.length) {
    histEl.innerHTML = `<div class="empty-msg">暫無執行紀錄，試下喺 Store 或者 Workspace 執行一個腳本！</div>`;
    return;
  }
  histEl.innerHTML = window._historyCache
    .map(
      (h, idx) => `
      <div class="history-item is-link" onclick="openHistoryItem(${idx})" title="撳一下直接打開對應工具 / 分頁">
        <span class="${h.ok ? "badge-ok" : "badge-err"}">${h.ok ? "成功" : "錯誤"}</span>
        <div class="history-main">
          <div class="history-name">${escapeHtml(h.name)} <span style="color:#64748b;font-weight:400;">(${escapeHtml(h.kind)})</span> <span style="color:#2563eb;font-size:11px;">↗</span></div>
          <div class="history-sub">${escapeHtml(h.time)} · ${h.duration}s ${h.summary ? "· " + escapeHtml(h.summary) : ""}</div>
        </div>
      </div>`
    )
    .join("");
}

async function openHistoryItem(idx) {
  const h = (window._historyCache || [])[idx];
  if (!h) return;
  if (h.kind === "Store") {
    if (h.target_id) {
      switchTab("store");
      openToolModal(h.target_id);
      return;
    }
    // Fallback for older history records without target_id: match by title or summary filename
    const res = await fetch("/api/store");
    const data = await res.json();
    const tools = data.tools || [];
    let match = tools.find((t) => t.title === h.name);
    if (!match && h.summary) {
      match = tools.find((t) => {
        const fn = (t.path || "").split("/").pop();
        return fn && h.summary.includes(fn);
      });
    }
    switchTab("store");
    if (match) {
      openToolModal(match.id);
    } else {
      document.getElementById("store-search").value = h.name;
      loadStore();
    }
    return;
  }
  if (h.kind === "Workspace") {
    switchTab("workspace");
    await loadDrafts();
    openDraft(h.target_id || h.name);
    return;
  }
  if (h.kind === "流程") {
    switchTab(String(h.target_id || "").startsWith("uat_") ? "uat" : "combined");
    return;
  }
  if (h.kind === "VBA") {
    switchTab("vba");
    return;
  }
  if (h.kind === "DocCheck") {
    switchTab("store");
    return;
  }
  if (h.kind === "BatchImport") {
    switchTab(String(h.summary || "").includes("vba_store") ? "vba" : "store");
    return;
  }
  if (h.kind === "Pip") {
    document.getElementById("modal-pip").classList.remove("hidden");
  }
}

// ---------- Store ----------

// 要準備嘅工作表同欄位對照（資料：tool_specs.json）
function sheetSpecHtml(io) {
  const spec = io && io.sheet_spec;
  if (!spec) {
    return `<div class="spec-block"><strong>📋 要準備嘅工作表：</strong>${escapeHtml(io.input_summary)} <span class="tag">自動估計，未核對</span></div>`;
  }
  const items = spec.sheets.map((s, i) => {
    if (s.kind === "none") return `<div>${escapeHtml(s.note || "唔使準備工作表")}</div>`;
    const need = s.auto ? "自動建立" : s.need === "optional" ? "可選" : s.need === "either" ? "同其他來源揀一樣" : "必須";
    const hasOther = (s.fields || []).some((f) => f.option || (f.aliases || []).length);
    const rows = (s.fields || [])
      .map((f) => {
        const other = f.option
          ? `<code>${escapeHtml(f.option)}</code> 可以改`
          : escapeHtml((f.aliases || []).join("、")) || "—";
        return `<tr><td>${f.col ? `<strong>${escapeHtml(f.col)} 欄</strong> ` : ""}${escapeHtml(f.name)}</td><td>${f.required ? "必填" : s.auto ? "標題已建立" : "可選"}</td>${hasOther ? `<td>${other}</td>` : ""}</tr>`;
      })
      .join("");
    return (
      `<div class="spec-sheet"><div><strong>${i + 1}. ${escapeHtml(s.sheet)}</strong>` +
      `${s.param ? ` <code>${escapeHtml(s.param)}</code>` : ""} <span class="tag">${need}</span></div>` +
      `${s.note ? `<div class="spec-note">${escapeHtml(s.note)}</div>` : ""}` +
      `${rows ? `<div class="spec-scroll"><table class="spec-table"><thead><tr><th>欄位</th><th>必填？</th>${hasOther ? "<th>亦認得 / 改欄名參數</th>" : ""}</tr></thead><tbody>${rows}</tbody></table></div>` : ""}</div>`
    );
  });
  return (
    `<div class="spec-block"><strong>📋 要準備嘅工作表同欄位對照</strong>${items.join("")}` +
    `${spec.remap ? `<div>🔁 ${escapeHtml(spec.remap)}</div>` : ""}</div>`
  );
}

function storeCard(t) {
  const pinned = (_favorites.py || []).includes(t.id);
  return `
  <div class="tool-card">
    <div style="display:flex;justify-content:space-between;align-items:center;">
      <div class="tool-cat">${CAT_LABELS[t.category] || escapeHtml(t.category)}</div>
      <button type="button" class="icon-btn" style="font-size:16px;" onclick="toggleFavorite('py', '${escapeHtml(t.id)}', event)" title="${pinned ? "取消釘選" : "釘選至總覽常用列"}">${pinned ? "⭐" : "☆"}</button>
    </div>
    <h3 class="tool-title">${escapeHtml(t.title)}</h3>
    <p class="tool-desc">${escapeHtml(t.description)}</p>
    ${t.io_spec ? `<div class="spec-card">📥 ${escapeHtml(t.io_spec.input_summary)}</div>` : ""}
    <div class="tag-row">
      ${(t.tags || []).map((tag) => `<span class="tag">${escapeHtml(tag)}</span>`).join("")}
    </div>
    <div class="tool-actions">
      <button class="btn btn-sm btn-success" onclick="openToolModal('${escapeHtml(t.id)}')">▶ 開啟 / 執行</button>
      <button class="btn btn-sm btn-ghost" onclick="sendToolToDraft('${escapeHtml(t.id)}')">✏️ 改碼</button>
    </div>
  </div>`;
}

async function loadStore() {
  const q = encodeURIComponent(document.getElementById("store-search").value.trim());
  const sort = encodeURIComponent(document.getElementById("store-sort")?.value || "default");
  const res = await fetch(`/api/store?category=${currentCategory}&q=${q}&sort=${sort}`);
  const data = await res.json();
  const grid = document.getElementById("store-grid");
  if (!data.tools.length) {
    grid.innerHTML = `<div class="empty-msg" style="grid-column:1/-1;">搵唔到符合條件嘅工具。</div>`;
    return;
  }
  grid.innerHTML = data.tools.map(storeCard).join("");
}

let _dataInFilesCache = [];
let _customDataInDir = "";

function isSecretParam(name) {
  return /password/i.test(name || "");
}

function isFileParam(p) {
  const n = (p.name || "").toLowerCase();
  const fl = (p.flag || "").toLowerCase();
  const lbl = (p.label || "").toLowerCase();
  const keys = [
    "file", "input", "book", "bank", "tb", "map", "template", "data",
    "old", "new", "pdf", "left", "right", "list", "master", "detail",
    "budget", "actual", "balances", "rates", "db", "csv", "watchlist",
    "limits", "holidays", "pairs_file", "sources_file", "symbols_file",
    "feeds_file", "a", "b",
  ];
  if (keys.includes(n)) return true;
  if (["file", "input", "檔名", "檔案"].some((k) => lbl.includes(k))) return true;
  return fl.endsWith("-file") || fl.endsWith("-a") || fl.endsWith("-b");
}

async function refreshDataInChoices() {
  if (_customDataInDir) {
    try {
      const res = await fetch("/api/list-custom-folder", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ path: _customDataInDir }),
      });
      const data = await res.json();
      _dataInFilesCache = data.ok ? data.files || [] : [];
    } catch {
      _dataInFilesCache = [];
    }
  } else {
    try {
      const res = await fetch("/api/files");
      const data = await res.json();
      _dataInFilesCache = (data.data_in || []).map((f) => f.name);
    } catch {
      _dataInFilesCache = [];
    }
  }
  const dl = document.getElementById("mt-data-in-datalist");
  if (dl) {
    dl.innerHTML = _dataInFilesCache.map((n) => `<option value="${escapeHtml(n)}"></option>`).join("");
  }
  const dirLabel = document.getElementById("mt-active-in-dir");
  if (dirLabel) {
    dirLabel.innerHTML = _customDataInDir
      ? `<code>${escapeHtml(_customDataInDir)}</code> <button type="button" class="icon-btn" onclick="resetCustomDataInDir()" title="恢復預設 data_in">↩ 恢復預設</button>`
      : `<code>${escapeHtml(_projects.data_in || "workspace/data_in/")}</code>`;
  }
  const chipEl = document.getElementById("mt-data-in-chips");
  if (chipEl) {
    if (_dataInFilesCache.length) {
      chipEl.innerHTML =
        `<span style="font-size:11.5px;color:#475569;margin-right:4px;">資料夾現有：</span>` +
        _dataInFilesCache
          .slice(0, 20)
          .map(
            (n) =>
              `<button type="button" class="pill" style="padding:2px 9px;font-size:11.5px;" onclick="pickDataInFile(this.textContent)">${escapeHtml(n)}</button>` +
              pdfPreviewBtn(_customDataInDir ? "custom" : "data_in", n, _customDataInDir)
          )
          .join("");
    } else {
      chipEl.innerHTML = `<span style="font-size:11.5px;color:#64748b;">目前資料夾係空嘅，可直接上傳或揀其他資料夾。</span>`;
    }
  }
}

async function pickCustomDataInFolder() {
  toast("正在開啟資料夾選擇視窗（請留意工具列）…");
  const res = await fetch("/api/pick-folder", { method: "POST" });
  const data = await res.json();
  if (data.cancelled) return;
  if (!data.ok) return toast(data.error || "無法選擇資料夾");
  _customDataInDir = data.path;
  await refreshDataInChoices();
  toast(`已切換輸入資料夾：${data.path}`);
}

async function resetCustomDataInDir() {
  _customDataInDir = "";
  await refreshDataInChoices();
  toast("已恢復目前項目嘅輸入夾");
}

let _lastFocusedFileInput = null;

function pickDataInFile(filename) {
  let target = _lastFocusedFileInput;
  if (!target || !document.body.contains(target)) {
    const inputs = Array.from(document.querySelectorAll(".mt-param-input[data-is-file='1']"));
    target = inputs.find((inp) => !inp.value.trim()) || inputs[0];
  }
  if (!target) {
    copyText(filename, `已複製檔名：${filename}`);
    return;
  }
  target.value = filename;
  target.focus();
  toast(`已填入檔案：${filename}`);
}

async function uploadFromToolModal(fileList) {
  if (!fileList || !fileList.length) return;
  const fd = new FormData();
  for (const f of fileList) fd.append("files", f);
  const res = await fetch("/api/files/upload", { method: "POST", body: fd });
  const data = await res.json();
  if (!data.ok) return toast(data.error || "上傳失敗");
  toast(`已上傳 ${data.saved.length} 個檔案到 data_in`);
  await refreshDataInChoices();
  if (data.saved.length === 1) {
    pickDataInFile(data.saved[0]);
  }
  loadFiles();
  loadOverview();
}

async function openToolModal(toolId) {
  const res = await fetch(`/api/store/${toolId}`);
  const data = await res.json();
  if (data.error) return toast(data.error);
  currentTool = data.tool;

  document.getElementById("mt-title").textContent = currentTool.title;
  document.getElementById("mt-path").textContent =
    currentTool.path + (currentTool.covers_ids && currentTool.covers_ids.length ? `  ·  ID: ${currentTool.covers_ids.join(", ")}` : "");
  document.getElementById("mt-desc").textContent = currentTool.description;
  const docDetails = document.getElementById("mt-doc-details");
  const docPre = document.getElementById("mt-usage-doc");
  if (docDetails && docPre) {
    if (currentTool.usage_doc) {
      docPre.textContent = currentTool.usage_doc;
      docDetails.classList.remove("hidden");
    } else {
      docDetails.classList.add("hidden");
    }
  }
  const ioBox = document.getElementById("mt-io-box");
  if (ioBox && currentTool.io_spec) {
    const io = currentTool.io_spec;
    ioBox.innerHTML =
      `<div style="width:100%;display:flex;align-items:center;justify-content:space-between;gap:8px;flex-wrap:wrap;">` +
      `<div><strong>📥 輸入來源（<span id="mt-active-in-dir"><code>workspace/data_in/</code></span>）</strong></div>` +
      `<div class="btn-row">` +
      `<button type="button" class="btn btn-sm btn-ghost" onclick="pickCustomDataInFolder()">📁 選擇其他資料夾</button>` +
      `<label class="btn btn-sm btn-primary upload-label" style="margin:0;">📤 選擇 / 上傳檔案<input type="file" multiple hidden onchange="uploadFromToolModal(this.files); this.value='';" /></label>` +
      `</div>` +
      `</div>` +
      sheetSpecHtml(io) +
      (currentTool.has_sample
        ? `<div class="btn-row js-online"><a class="btn btn-sm btn-ghost" style="text-decoration:none;" href="/api/samples/py/${encodeURIComponent(currentTool.id)}">⬇ 下載空白範本</a>` +
          `<button type="button" class="btn btn-sm btn-ghost" onclick="saveSampleToInput()">📄 將空白範本放入輸入夾</button></div>`
        : "") +
      `<div><strong>📤 預期輸出結果：</strong>${escapeHtml(io.output_summary)}</div>` +
      `<div id="mt-data-in-chips" class="tag-row" style="margin-top:4px;align-items:center;"></div>` +
      `<datalist id="mt-data-in-datalist"></datalist>`;
  }
  document.getElementById("mt-code").textContent = data.code || "";
  document.getElementById("mt-code").classList.add("hidden");
  renderPipBar("mt-pip-bar", currentTool.packages);
  document.getElementById("mt-console").textContent = "撳「執行工具」開始…";
  document.getElementById("mt-console").dataset.run = "";
  document.getElementById("mt-console").classList.remove("is-error");
  document.getElementById("mt-run-meta").textContent = "";
  document.getElementById("mt-new-outputs").innerHTML = "";
  document.getElementById("mt-check").innerHTML = "";
  const timeoutEl = document.getElementById("mt-timeout");
  timeoutEl.value = currentTool.timeout_seconds || "";
  timeoutEl.placeholder = currentTool.default_timeout || 60;

  const paramsEl = document.getElementById("mt-params");
  const lastParams = currentTool.last_params || {};
  const hasSavedPreset = Object.keys(lastParams).length > 0;
  const paramRowsHtml =
    currentTool.params && currentTool.params.length
      ? currentTool.params
          .map((p) => {
            const fileFlag = isFileParam(p);
            const listAttr = fileFlag ? `list="mt-data-in-datalist" data-is-file="1" onfocus="_lastFocusedFileInput=this"` : "";
            const val = Object.prototype.hasOwnProperty.call(lastParams, p.name) ? lastParams[p.name] : (p.default ?? "");
            return `
            <div class="form-group">
              <label>${escapeHtml(p.label)} ${fileFlag ? `<span style="color:#2563eb;font-weight:400;">（可點選上面資料夾檔案）</span>` : ""} ${p.hint ? `<span style="color:#64748b;font-weight:400;">(${escapeHtml(p.hint)})</span>` : ""}</label>
              <input type="${isSecretParam(p.name) ? "password" : "text"}" autocomplete="${isSecretParam(p.name) ? "new-password" : "off"}" class="input mt-param-input" data-name="${escapeHtml(p.name)}" ${listAttr} value="${escapeHtml(val)}" placeholder="${escapeHtml(p.placeholder ?? "")}" />
            </div>`;
          })
          .join("")
      : "";
  paramsEl.innerHTML =
    `<div style="display:flex;align-items:center;justify-content:space-between;margin:14px 0 10px;padding-top:12px;border-top:1px solid #e2e8f0;gap:6px;flex-wrap:wrap;">` +
    `<span style="font-size:13px;font-weight:700;color:#0f172a;">⚙️ 執行參數 ${hasSavedPreset ? `<span class="badge-ok" style="margin-left:6px;">已載入上次值</span>` : ""}</span>` +
    `<div class="btn-row">` +
    (hasSavedPreset ? `<button type="button" class="btn btn-sm btn-ghost" onclick="resetToolPreset()">↩ 重設預設</button>` : "") +
    `<button type="button" class="btn btn-sm btn-ghost" onclick="addExtraParamRow()">+ 新增參數</button>` +
    `</div>` +
    `</div>` +
    paramRowsHtml +
    `<div id="mt-extra-params" style="display:flex;flex-direction:column;gap:8px;margin-top:6px;"></div>`;

  _lastFocusedFileInput = null;
  refreshDataInChoices();
  document.getElementById("modal-tool").classList.remove("hidden");
}

function addExtraParamRow() {
  const wrap = document.getElementById("mt-extra-params");
  if (!wrap) return;
  const row = document.createElement("div");
  row.className = "form-row mt-extra-row";
  row.style.marginBottom = "0";
  row.innerHTML =
    `<input type="text" class="input mt-extra-flag" placeholder="參數名（例：--rate）" style="max-width:190px;font-family:Consolas,monospace;" />` +
    `<input type="text" class="input mt-extra-val" placeholder="值（可留空，例：USD=7.78）" style="flex:1;" />` +
    `<button type="button" class="btn btn-sm btn-danger" onclick="this.parentElement.remove()">✕</button>`;
  wrap.appendChild(row);
}

function collectToolInputs() {
  const params = {};
  const extra_args = [];
  document.querySelectorAll(".mt-param-input").forEach((inp) => {
    if (!isSecretParam(inp.dataset.name)) {
      params[inp.dataset.name] = inp.value;
    } else if (inp.value) {
      // 「上次參數」會儲存 params；密碼改行 extra_args，唔會寫入檔案
      const p = currentTool.params.find((x) => x.name === inp.dataset.name);
      extra_args.push({ flag: p.flag, value: inp.value });
    }
  });
  document.querySelectorAll(".mt-extra-row").forEach((row) => {
    const flag = row.querySelector(".mt-extra-flag").value.trim();
    const value = row.querySelector(".mt-extra-val").value.trim();
    if (flag) extra_args.push({ flag, value });
  });
  return { params, extra_args };
}

let _toolCheck = null;

// 執行前檢查檔案、工作表同欄名。回傳 true = 冇問題（或者檢查唔到，唔阻住執行）
async function checkCurrentTool(showOk) {
  const toolId = currentTool.id;
  const { params, extra_args } = collectToolInputs();
  extra_args.forEach((x) => {
    const p = currentTool.params.find((y) => y.flag === x.flag);
    if (p) params[p.name] = isSecretParam(p.name) ? "（已填）" : x.value;
  });
  const box = document.getElementById("mt-check");
  let r;
  try {
    const res = await fetch(`/api/store/${toolId}/check`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ params, data_in_dir: _customDataInDir }),
    });
    r = await res.json();
  } catch {
    return true;
  }
  if (!currentTool || currentTool.id !== toolId) return false;
  if (!r.items) return true;
  _toolCheck = r;
  const warns = r.items.filter((i) => i.status === "warn");
  if (r.ok) {
    box.innerHTML = showOk
      ? `<div class="check-box good">✅ 檔案同必填欄位齊全，可以執行。${warns.map((w) => `<div class="check-row">⚠️ <code>${escapeHtml(w.param)}</code> ${escapeHtml(w.message)}</div>`).join("")}</div>`
      : "";
    return true;
  }
  box.innerHTML = checkResultHtml(r);
  box.scrollIntoView({ block: "nearest" });
  return false;
}

function checkResultHtml(r) {
  let canFix = false;
  const rows = r.items
    .filter((i) => i.status === "error")
    .map((i) => {
      const at = r.items.indexOf(i);
      const fixes = i.missing
        .map((m, k) => {
          if (!m.fix || !i.headers.length) return "";
          const usable = i.headers.filter((h) => m.fix.mode !== "map" || !h.includes(";"));
          canFix = true;
          return (
            `<div class="check-fix"><label for="fix-${at}-${k}">${escapeHtml(m.name)} ＝</label>` +
            `<select id="fix-${at}-${k}" class="input js-fix" data-item="${at}" data-missing="${k}"><option value="">（揀返你檔案嘅欄）</option>` +
            usable.map((h) => `<option value="${escapeHtml(h)}" ${h === m.guess ? "selected" : ""}>${escapeHtml(h)}</option>`).join("") +
            `</select></div>`
          );
        })
        .join("");
      const manual = i.missing.length && !fixes ? `<div class="check-fix">呢個工具唔可以對應欄名，請喺 Excel 將標題改成一樣。</div>` : "";
      return `<div class="check-row">❌ <code>${escapeHtml(i.param)}</code> ${i.file ? `<strong>${escapeHtml(i.file)}</strong>：` : ""}${escapeHtml(i.message)}</div>${fixes}${manual}`;
    })
    .join("");
  return (
    `<div class="check-box bad"><strong>執行前發現以下問題</strong>${rows}<div class="btn-row" style="margin-top:8px;">` +
    (canFix ? `<button type="button" class="btn btn-sm btn-primary" onclick="applyColumnFixes()">✓ 套用對應欄名再檢查</button>` : "") +
    `<button type="button" class="btn btn-sm btn-ghost" onclick="runCurrentTool(true)">照樣執行</button></div></div>`
  );
}

async function applyColumnFixes() {
  const input = (name) => document.querySelector(`.mt-param-input[data-name="${CSS.escape(name)}"]`);
  let n = 0;
  document.querySelectorAll(".js-fix").forEach((sel) => {
    if (!sel.value) return;
    const m = _toolCheck.items[sel.dataset.item].missing[sel.dataset.missing];
    if (m.fix.mode === "map") {
      const el = input(_toolCheck.map_param);
      const pairs = el.value.split(";").map((x) => x.trim()).filter((x) => x && x.split("=")[0] !== m.name);
      el.value = [...pairs, `${m.name}=${sel.value}`].join(";");
    } else {
      const el = input(m.fix.param);
      const parts = el.value.split(",").map((x) => x.trim());
      el.value = parts.length > 1 && parts.includes(m.looked_for) ? parts.map((x) => (x === m.looked_for ? sel.value : x)).join(",") : sel.value;
    }
    n++;
  });
  if (!n) return toast("請先揀返對應嘅欄");
  if (await checkCurrentTool(true)) toast("已套用欄名對應，可以執行");
}

async function saveSampleToInput() {
  if (_customDataInDir) return toast("而家用緊其他資料夾，請改用「下載空白範本」");
  const res = await fetch(`/api/samples/py/${encodeURIComponent(currentTool.id)}/save`, { method: "POST" });
  const data = await res.json();
  if (!data.ok) return toast(data.error || "建立範本失敗");
  await refreshDataInChoices();
  data.saved.forEach((s) => {
    const p = currentTool.params.find((x) => x.flag === s.flag);
    const el = p && !s.folder && document.querySelector(`.mt-param-input[data-name="${CSS.escape(p.name)}"]`);
    if (el && !el.value.trim()) el.value = s.name;
  });
  toast(`已放入輸入夾：${data.saved.map((s) => s.name).join("、")}，填好資料就可以執行`);
}

async function saveToolTimeout() {
  const el = document.getElementById("mt-timeout");
  const res = await fetch(`/api/store/${currentTool.id}/timeout`, {
    method: "PATCH",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ seconds: Number(el.value) || 0 }),
  });
  const data = await res.json();
  if (!data.ok) {
    el.value = currentTool.timeout_seconds || "";
    return toast(data.error || "儲存失敗");
  }
  currentTool.timeout_seconds = data.timeout_seconds;
  toast(data.timeout_seconds ? `呢個工具嘅時限改做 ${data.timeout_seconds} 秒` : "已改返跟系統設定");
}

async function runCurrentTool(force = false) {
  if (!currentTool) return;
  if (force !== true && !(await checkCurrentTool(false))) return;
  document.getElementById("mt-check").innerHTML = "";
  const { params, extra_args } = collectToolInputs();
  const consoleEl = document.getElementById("mt-console");
  const metaEl = document.getElementById("mt-run-meta");
  const outEl = document.getElementById("mt-new-outputs");
  consoleEl.textContent = "執行中，請稍候…";
  consoleEl.classList.remove("is-error");
  metaEl.textContent = "";
  outEl.innerHTML = "";

  const title = currentTool.title;
  const { r, current } = await runWithLiveOutput(
    `/api/store/${currentTool.id}/run`, { params, extra_args, data_in_dir: _customDataInDir }, consoleEl, metaEl
  );
  if (current) renderRunResult(r, consoleEl, metaEl, outEl);
  else toast(`${r.ok ? "✓ 完成" : "✕ 執行失敗"}：${title}`);
  loadOverview();
}

async function sendToolToDraft(toolId) {
  const res = await fetch(`/api/store/${toolId}/to_draft`, { method: "POST" });
  const data = await res.json();
  if (!data.ok) return toast(data.error || "複製失敗");
  toast(`已複製為草稿：${data.filename}`);
  closeModal("modal-tool");
  switchTab("workspace");
  await loadDrafts();
  openDraft(data.filename);
}

async function deleteCurrentTool() {
  if (!currentTool) return;
  if (!confirm(`確定由 Python 工具庫移除「${currentTool.title}」？`)) return;
  const alsoDeleteFile = confirm(`順便將硬碟上嘅檔案「${currentTool.path}」都一併刪除嗎？\n（按「確定」= 連檔案刪走；按「取消」= 只從清單移除，保留原檔）`);
  const res = await fetch(`/api/store/${currentTool.id}?delete_file=${alsoDeleteFile ? "1" : "0"}`, { method: "DELETE" });
  const data = await res.json();
  if (data.ok) {
    toast(alsoDeleteFile ? "已移除工具並刪除檔案" : "已從工具庫移除（保留原檔）");
    closeModal("modal-tool");
    loadStore();
    loadOverview();
  }
}

async function deleteCurrentVbaModule() {
  if (!currentVbaModule) return;
  if (!confirm(`確定永久刪除 VBA 模組「${currentVbaModule.title}」（${currentVbaModule.filename}）？\n此動作無法復原，建議有需要可先下載備份。`)) return;
  const res = await fetch(`/api/vba/${currentVbaModule.id}?delete_doc=1`, { method: "DELETE" });
  const data = await res.json();
  if (data.ok) {
    toast(`已刪除 VBA 模組：${data.deleted}`);
    closeModal("modal-vba");
    loadVbaStore();
    loadOverview();
  } else {
    toast(data.error || "刪除失敗");
  }
}

function renderRunResult(r, consoleEl, metaEl, outEl) {
  if (r.error) {
    consoleEl.textContent = r.error;
    consoleEl.classList.add("is-error");
    metaEl.textContent = "";
    return;
  }
  const combined = [r.stdout, r.stderr].filter(Boolean).join("\n--- STDERR ---\n");
  scrollIfAtBottom(consoleEl, () => {
    consoleEl.textContent = runHeader(r) + (combined || "（執行完成，無輸出文字）");
  });
  consoleEl.classList.toggle("is-error", !r.ok);
  metaEl.textContent = `${r.ok ? "✓ 成功" : "✕ 錯誤 (code " + r.returncode + ")"} · ${r.duration}s`;
  const parts = [];
  if (r.new_outputs && r.new_outputs.length) {
    parts.push(
      ...r.new_outputs.map(
        (f) =>
          `<a class="out-chip" href="/api/files/download/data_out/${encodeURIComponent(f)}" target="_blank">⬇ ${escapeHtml(f)}</a>` + pdfPreviewBtn("data_out", f)
      )
    );
  }
  if (r.missing_module) {
    parts.push(
      `<button class="btn btn-sm btn-primary" onclick="fillAndInstallPip('${escapeHtml(r.missing_module)}')">📦 一鍵安裝缺少嘅套件：${escapeHtml(r.missing_module)}</button>`
    );
  }
  outEl.innerHTML = parts.join("");
}

async function installPipPackage(pkg) {
  const name = (pkg || "").trim();
  if (!name) return toast("請輸入套件名稱");
  document.getElementById("modal-pip").classList.remove("hidden");
  document.getElementById("pip-pkg-input").value = name;
  const statusEl = document.getElementById("pip-status");
  const consoleEl = document.getElementById("pip-console");
  statusEl.textContent = `正在安裝 ${name}，請稍候…`;
  consoleEl.textContent = `執行中：python -m pip install ${name}\n`;
  consoleEl.classList.remove("is-error");

  const res = await fetch("/api/packages/install", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ package: name }),
  });
  const data = await res.json();
  if (data.ok) {
    statusEl.textContent = `✅ 安裝成功：${name}（${data.duration}s），可以重新執行腳本！`;
    consoleEl.textContent = data.stdout || "安裝完成！";
    toast(`已成功安裝 ${name} ✓`);
    loadOverview();
  } else {
    statusEl.textContent = `❌ 安裝失敗：${name}`;
    consoleEl.classList.add("is-error");
    consoleEl.textContent = data.error || [data.stdout, data.stderr].filter(Boolean).join("\n") || "未知錯誤";
    toast(`安裝 ${name} 失敗`);
  }
}

function renderPipBar(elId, pkgInfo) {
  const el = document.getElementById(elId);
  if (!el) return;
  if (!pkgInfo || pkgInfo.syntax_error) {
    el.innerHTML = "";
    return;
  }
  const missing = pkgInfo.missing || [];
  const installed = pkgInfo.installed || [];
  if (missing.length) {
    const safeList = encodeURIComponent(JSON.stringify(missing));
    el.innerHTML =
      `<span class="badge-err">⚠️ 缺少套件：${escapeHtml(missing.join(", "))}</span>` +
      `<button class="btn btn-sm btn-primary" onclick="installBatchPipEncoded('${safeList}')">📦 一鍵安裝全部 (${missing.length})</button>`;
  } else if (installed.length) {
    el.innerHTML = `<span class="badge-ok">✓ 所需套件已安裝</span>` + installed.map((p) => `<span class="tag">${escapeHtml(p)}</span>`).join("");
  } else {
    el.innerHTML = `<span class="tag">純標準庫（免額外安裝）</span>`;
  }
}

async function checkDraftPackages() {
  const code = document.getElementById("draft-editor").value;
  if (!code.trim()) {
    const el = document.getElementById("draft-pip-bar");
    if (el) el.innerHTML = "";
    return;
  }
  const res = await fetch("/api/packages/check", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ code }),
  });
  const data = await res.json();
  renderPipBar("draft-pip-bar", data);
}

let _lastMissingStorePkgs = [];

async function scanStoreMissingPackages() {
  const listEl = document.getElementById("pip-scan-list");
  const allBtn = document.getElementById("btn-install-all-missing-pip");
  document.getElementById("pip-status").textContent = "正在掃描全 Store 內所有 Python 腳本…";
  const res = await fetch("/api/packages/scan-store");
  const data = await res.json();
  const items = data.missing || [];
  _lastMissingStorePkgs = items.map((x) => x.package);
  if (!items.length) {
    listEl.innerHTML = `<span class="badge-ok">✅ 全部 Store 工具所需套件已安裝齊全！</span>`;
    allBtn.classList.add("hidden");
    document.getElementById("pip-status").textContent = "掃描完成：無缺少套件！";
    return;
  }
  listEl.innerHTML = items
    .map(
      (it) =>
        `<button class="pill" onclick="fillAndInstallPip('${escapeHtml(it.package)}')" title="使用腳本：${escapeHtml(it.used_by.join(", "))}">📦 ${escapeHtml(it.package)} (${it.used_by.length})</button>`
    )
    .join("");
  allBtn.classList.remove("hidden");
  document.getElementById("pip-status").textContent = `搵到 ${items.length} 個缺少嘅套件，撳「一鍵安裝全部」一次過裝齊！`;
}

async function installBatchPipEncoded(enc) {
  let pkgs = [];
  try { pkgs = JSON.parse(decodeURIComponent(enc)); } catch { return; }
  await installBatchPip(pkgs);
}

async function installBatchPip(pkgs) {
  if (!pkgs || !pkgs.length) return;
  document.getElementById("modal-pip").classList.remove("hidden");
  const statusEl = document.getElementById("pip-status");
  const consoleEl = document.getElementById("pip-console");
  statusEl.textContent = `正在批量安裝：${pkgs.join(", ")}…`;
  consoleEl.textContent = `執行中：python -m pip install ${pkgs.join(" ")}\n`;
  consoleEl.classList.remove("is-error");

  const res = await fetch("/api/packages/install-batch", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ packages: pkgs }),
  });
  const data = await res.json();
  if (data.ok) {
    statusEl.textContent = `✅ 批量安裝成功（${data.duration}s）：${pkgs.join(", ")}`;
    consoleEl.textContent = data.stdout || "安裝完成！";
    toast(`✅ 已安裝 ${pkgs.length} 個套件！`);
    checkDraftPackages();
    if (currentTool) openToolModal(currentTool.id);
    loadOverview();
  } else {
    statusEl.textContent = `❌ 批量安裝失敗`;
    consoleEl.classList.add("is-error");
    consoleEl.textContent = data.error || [data.stdout, data.stderr].filter(Boolean).join("\n") || "未知錯誤";
  }
}

function fillAndInstallPip(pkg) {
  installPipPackage(pkg);
}

// ---------- Workspace ----------

async function loadDrafts() {
  const res = await fetch("/api/drafts");
  const data = await res.json();
  const el = document.getElementById("draft-list");
  if (!data.drafts.length) {
    el.innerHTML = `<div class="empty-msg">未有草稿，撳「+ 新增」開始</div>`;
    return;
  }
  el.innerHTML = data.drafts
    .map(
      (d) => `
      <div class="file-item ${d.name === currentDraft ? "active" : ""}" onclick="openDraft('${escapeHtml(d.name)}')">
        <span class="file-name">📄 ${escapeHtml(d.name)}</span>
        <span class="file-size">${fmtSize(d.size)}</span>
      </div>`
    )
    .join("");
}

async function openDraft(name) {
  const res = await fetch(`/api/drafts/${encodeURIComponent(name)}`);
  const data = await res.json();
  if (data.error) return toast(data.error);
  currentDraft = data.name;
  document.getElementById("draft-filename").value = data.name;
  document.getElementById("draft-editor").value = data.code;
  document.getElementById("editor-status").textContent = `已開啟 ${data.name}`;
  checkDraftPackages();
  loadDrafts();
}

function newDraftTemplate() {
  const ts = new Date().toISOString().slice(0, 10).replace(/-/g, "");
  currentDraft = `draft_${ts}.py`;
  document.getElementById("draft-filename").value = currentDraft;
  document.getElementById("draft-editor").value = `"""
新會計自動化草稿
"""
import os
from pathlib import Path

DATA_IN = Path(os.environ.get("PYSTORE_DATA_IN", "workspace/data_in"))
DATA_OUT = Path(os.environ.get("PYSTORE_DATA_OUT", "workspace/data_out"))


def main():
    DATA_OUT.mkdir(parents=True, exist_ok=True)
    print("輸入資料夾：", DATA_IN)
    print("現有檔案：", [p.name for p in DATA_IN.iterdir() if p.is_file()])


if __name__ == "__main__":
    main()
`;
  document.getElementById("editor-status").textContent = "新草稿（未儲存）";
}

async function saveDraft(silent = false) {
  const name = document.getElementById("draft-filename").value.trim() || "draft.py";
  const code = document.getElementById("draft-editor").value;
  const res = await fetch("/api/drafts", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ name, code }),
  });
  const data = await res.json();
  if (data.ok) {
    currentDraft = data.name;
    document.getElementById("draft-filename").value = data.name;
    document.getElementById("editor-status").textContent = `已儲存：${data.name}`;
    if (!silent) toast(`已儲存草稿 ${data.name}`);
    loadDrafts();
    loadOverview();
  }
}

async function checkDraftSyntax() {
  const name = document.getElementById("draft-filename").value.trim() || "draft.py";
  const code = document.getElementById("draft-editor").value;
  const res = await fetch("/api/drafts/check", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ name, code }),
  });
  const data = await res.json();
  document.getElementById("editor-status").textContent = data.message;
  checkDraftPackages();
  toast(data.ok ? "語法正確 ✓" : "發現語法錯誤");
}

async function runDraft() {
  const name = document.getElementById("draft-filename").value.trim() || "draft.py";
  const code = document.getElementById("draft-editor").value;
  const consoleEl = document.getElementById("ws-console");
  const metaEl = document.getElementById("ws-run-meta");
  const outEl = document.getElementById("ws-new-outputs");
  consoleEl.textContent = "執行中…";
  consoleEl.classList.remove("is-error");
  metaEl.textContent = "";

  const { r, current } = await runWithLiveOutput("/api/drafts/run", { name, code }, consoleEl, metaEl);
  if (!current) return;
  if (r.saved_as) {
    currentDraft = r.saved_as;
    document.getElementById("draft-filename").value = r.saved_as;
  }
  renderRunResult(r, consoleEl, metaEl, outEl);
  loadDrafts();
  loadFiles();
  loadOverview();
}

async function deleteDraft() {
  const name = document.getElementById("draft-filename").value.trim();
  if (!name) return;
  if (!confirm(`確定刪除草稿「${name}」？`)) return;
  const res = await fetch(`/api/drafts/${encodeURIComponent(name)}`, { method: "DELETE" });
  const data = await res.json();
  if (data.ok) {
    toast("已刪除草稿");
    currentDraft = "";
    document.getElementById("draft-filename").value = "";
    document.getElementById("draft-editor").value = "";
    loadDrafts();
    loadOverview();
  }
}

async function autoRenameDraft() {
  const oldName = document.getElementById("draft-filename").value.trim() || currentDraft || "draft.py";
  const code = document.getElementById("draft-editor").value;
  if (!code.trim()) return toast("請先貼上或寫一啲程式碼，先可以自動分析改名！");

  const res = await fetch("/api/suggest-name", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ name: oldName, code, kind: "auto" }),
  });
  const s = await res.json();
  if (!s.ok) return toast(s.error || "無法建議名稱");

  if (s.kind === "vba") {
    const msg =
      `偵測到 VBA 程式碼！建議標準命名：\n\n` +
      `• 檔名：${s.filename}\n` +
      `• VB_Name：${s.vb_name}\n` +
      `• 分類：${s.category}\n` +
      `• 原因：${s.reason}\n\n` +
      `按「確定」即會複製建議檔名（${s.filename}）到剪貼簿並更新檔名欄位。`;
    if (confirm(msg)) {
      document.getElementById("draft-filename").value = s.filename;
      document.getElementById("editor-status").textContent = `已套用 VBA 建議名稱：${s.filename}（${s.title}）`;
      copyText(s.filename, `已複製建議 VBA 檔名：${s.filename}`);
    }
    return;
  }

  const msg =
    `建議改名為：\n\n` +
    `• 新檔名：${s.filename}\n` +
    `• 建議標題：${s.title}\n` +
    `• 建議分類：${s.category}\n` +
    `• 判斷依據：${s.reason}\n\n` +
    `按「確定」即刻改名並儲存草稿！`;
  if (!confirm(msg)) return;

  const r2 = await fetch("/api/drafts/rename", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ old_name: oldName, new_name: s.filename, code }),
  });
  const d2 = await r2.json();
  if (!d2.ok) return toast(d2.error || "改名失敗");
  currentDraft = d2.new_name;
  document.getElementById("draft-filename").value = d2.new_name;
  document.getElementById("editor-status").textContent = `已自動改名：${d2.old_name} → ${d2.new_name}`;
  toast(`已自動改名為 ${d2.new_name} ✓`);
  loadDrafts();
  loadOverview();
}

async function autoFillPromoteModal() {
  const code = document.getElementById("draft-editor").value;
  const name = document.getElementById("draft-filename").value.trim();
  const res = await fetch("/api/suggest-name", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ name, code, kind: "py" }),
  });
  const s = await res.json();
  if (!s.ok) return toast("無法自動分析");
  document.getElementById("pr-title").value = s.title;
  document.getElementById("pr-category").value = s.category;
  document.getElementById("pr-tags").value = (s.tags || []).join(", ");
  toast(`已自動建議：${s.title}`);
}

function openPromoteModal() {
  const name = document.getElementById("draft-filename").value.trim();
  if (!name) return toast("請先輸入或打開一份草稿");
  document.getElementById("pr-title").value = name.replace(/\.py$/, "").replace(/[_-]+/g, " ");
  document.getElementById("modal-promote").classList.remove("hidden");
  autoFillPromoteModal();
}

async function confirmPromote() {
  const payload = {
    name: document.getElementById("draft-filename").value.trim(),
    code: document.getElementById("draft-editor").value,
    title: document.getElementById("pr-title").value.trim(),
    category: document.getElementById("pr-category").value,
    description: document.getElementById("pr-desc").value.trim(),
    tags: document.getElementById("pr-tags").value.trim(),
    deps: document.getElementById("pr-deps").value.trim(),
  };
  const res = await fetch("/api/drafts/promote", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(payload),
  });
  const data = await res.json();
  if (!data.ok) return toast(data.error || "發佈失敗");
  closeModal("modal-promote");
  toast(`已發佈到 Store：${data.tool.title}`);
  loadOverview();
}

async function loadFiles() {
  const res = await fetch("/api/files");
  const data = await res.json();
  renderFileBucket("data-in-list", data.data_in, "data_in");
  renderFileBucket("data-out-list", data.data_out, "data_out");
}

function renderFileBucket(elId, items, bucket) {
  const el = document.getElementById(elId);
  if (!items.length) {
    el.innerHTML = `<div class="empty-msg" style="padding:6px;">（空）</div>`;
    return;
  }
  el.innerHTML = items
    .map(
      (f) => `
      <div class="file-item">
        <span class="file-name" title="${escapeHtml(f.name)}">${escapeHtml(f.name)}</span>
        <span class="file-act">
          ${pdfPreviewBtn(bucket, f.name)}
          <a class="icon-btn" href="/api/files/download/${bucket}/${encodeURIComponent(f.name)}" title="下載">⬇</a>
          <button class="icon-btn" data-name="${escapeHtml(f.name)}" onclick="deleteFile('${bucket}', this.dataset.name)" title="刪除">✕</button>
        </span>
      </div>`
    )
    .join("");
}

async function uploadFiles(fileList) {
  if (!fileList.length) return;
  const fd = new FormData();
  for (const f of fileList) fd.append("files", f);
  const res = await fetch("/api/files/upload", { method: "POST", body: fd });
  const data = await res.json();
  if (data.ok) {
    toast(`已上傳 ${data.saved.length} 個檔案到 data_in`);
    loadFiles();
    loadOverview();
  } else {
    toast(data.error || "上傳失敗");
  }
}

async function deleteFile(bucket, name) {
  if (!confirm(`刪除 ${bucket}/${name}？`)) return;
  await fetch(`/api/files/${bucket}/${encodeURIComponent(name)}`, { method: "DELETE" });
  loadFiles();
  loadOverview();
}

// ---------- Suggest ----------

const IDEA_STATUS = [
  ["done", "✅ Done"],
  ["todo", "💭 Thinking"],
  ["drafting", "🚧 WIP"],
];
const ideaFilter = { py: "all", vba: "all" };
let pyIdeas = [];

const ideaStatus = (i) => (IDEA_STATUS.some(([id]) => id === i.status) ? i.status : "todo");

function statusSelectHtml(kind, i) {
  const options = IDEA_STATUS.map(
    ([id, label]) => `<option value="${id}" ${ideaStatus(i) === id ? "selected" : ""}>${label}</option>`
  ).join("");
  return `<select class="status-select" aria-label="狀態" onchange="updateIdeaStatus('${kind}', '${escapeHtml(i.id)}', this.value)">${options}</select>`;
}

function refreshIdeas(kind) {
  if (kind === "py") renderIdeas();
  else renderVbaIdeas();
}

function setIdeaFilter(kind, status) {
  ideaFilter[kind] = status;
  refreshIdeas(kind);
}

// 主題：指定主題，或者 "UAT" 代表所有 UAT 主題
function applyTopicAndSearch(kind, items) {
  const select = document.getElementById(`${kind}-topic-filter`);
  const chosen = select.value;
  const topics = [...new Set(items.map((i) => i.topic).filter(Boolean))];
  const count = (t) => items.filter((i) => (i.topic || "").startsWith(t)).length;
  const options = [["", `全部主題 (${items.length})`]];
  if (count("UAT")) options.push(["UAT", `🧪 所有 UAT (${count("UAT")})`]);
  topics.forEach((t) => options.push([t, `${t} (${count(t)})`]));
  select.innerHTML = options.map(([v, label]) => `<option value="${escapeHtml(v)}">${escapeHtml(label)}</option>`).join("");
  select.value = options.some(([v]) => v === chosen) ? chosen : "";
  const words = document.getElementById(`${kind}-idea-search`).value.trim().toLowerCase().split(/\s+/).filter(Boolean);
  return items.filter((i) => {
    const hay = [i.id, i.title, i.description, i.topic, i.dependencies, i.app].join(" ").toLowerCase();
    return (i.topic || "").startsWith(select.value) && words.every((w) => hay.includes(w));
  });
}

// 畫篩選掣（連數量），並回傳符合目前篩選嘅建議
function applyIdeaFilter(kind, allItems) {
  const items = applyTopicAndSearch(kind, allItems);
  const active = ideaFilter[kind];
  document.getElementById(`${kind}-status-filter`).innerHTML = [["all", "全部"], ...IDEA_STATUS]
    .map(([id, label]) => {
      const n = id === "all" ? items.length : items.filter((i) => ideaStatus(i) === id).length;
      return `<button type="button" class="pill ${active === id ? "active" : ""}" aria-pressed="${active === id}" onclick="setIdeaFilter('${kind}', '${id}')">${label} (${n})</button>`;
    })
    .join("");
  return active === "all" ? items : items.filter((i) => ideaStatus(i) === active);
}

const NO_IDEAS_HTML = `<div class="empty-msg" style="grid-column:1/-1;">冇符合條件嘅建議，試下清除搜尋或者揀「全部」。</div>`;

async function loadIdeas() {
  const res = await fetch("/api/suggest/ideas");
  const data = await res.json();
  pyIdeas = data.ideas || [];
  renderIdeas();
}

function renderIdeas() {
  const grid = document.getElementById("ideas-grid");
  grid.innerHTML = applyIdeaFilter("py", pyIdeas)
    .map(
      (i) => `
      <div class="idea-card">
        <div class="idea-head">
          <h3 class="idea-title">${escapeHtml(i.title)}</h3>
          ${statusSelectHtml("py", i)}
        </div>
        <div class="idea-meta">${i.topic ? `<strong>${escapeHtml(i.topic)}</strong> · ` : ""}${CAT_LABELS[i.category] || escapeHtml(i.category)} · 難度：${escapeHtml(i.difficulty || "中")}${i.time_saved ? ` · 預計慳時：${escapeHtml(i.time_saved)}` : ""}</div>
        <p class="tool-desc">${escapeHtml(i.description)}</p>
        <div class="tag-row"><span class="tag">套件：${escapeHtml(i.dependencies || "標準庫")}</span></div>
        <div class="tool-actions">
          <button class="btn btn-sm btn-primary" onclick="scaffoldIdea('${escapeHtml(i.id)}')">🛠 建立草稿骨架</button>
          <button class="btn btn-sm btn-ghost" onclick="useIdeaInPrompt('${escapeHtml(i.title)}', '${escapeHtml(i.description)}')">🤖 轉成 Prompt</button>
          ${i.custom ? `<button class="btn btn-sm btn-danger" onclick="deleteIdea('${escapeHtml(i.id)}')" style="margin-left:auto;">刪</button>` : ""}
        </div>
      </div>`
    )
    .join("") || NO_IDEAS_HTML;
}

async function addIdea() {
  const title = document.getElementById("idea-title").value.trim();
  if (!title) return toast("請輸入建議標題");
  const payload = {
    title,
    category: document.getElementById("idea-category").value,
    dependencies: document.getElementById("idea-deps").value.trim() || "pandas, openpyxl",
    description: document.getElementById("idea-desc").value.trim(),
  };
  const res = await fetch("/api/suggest/ideas", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(payload),
  });
  const data = await res.json();
  if (data.ok) {
    document.getElementById("idea-title").value = "";
    document.getElementById("idea-desc").value = "";
    document.getElementById("idea-deps").value = "";
    toast("已加入建議清單");
    loadIdeas();
    loadOverview();
  }
}

async function updateIdeaStatus(kind, id, status) {
  const base = kind === "vba" ? "/api/suggest/vba" : "/api/suggest/ideas";
  const res = await fetch(`${base}/${encodeURIComponent(id)}`, {
    method: "PATCH",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ status }),
  });
  const data = await res.json();
  toast(data.ok ? "狀態已更新" : data.error || "更新失敗");
  if (kind === "vba") loadVbaIdeas();
  else loadIdeas();
  loadOverview();
}

async function deleteIdea(id) {
  if (!confirm("確定刪除此靈感？")) return;
  await fetch(`/api/suggest/ideas/${id}`, { method: "DELETE" });
  loadIdeas();
  loadOverview();
}

async function scaffoldIdea(id) {
  const res = await fetch(`/api/suggest/ideas/${id}/scaffold`, { method: "POST" });
  const data = await res.json();
  if (data.ok) {
    toast(`已建立草稿骨架：${data.filename}`);
    switchTab("workspace");
    await loadDrafts();
    openDraft(data.filename);
  }
}

function renderPromptList(filterText = "") {
  const ql = (filterText || "").trim().toLowerCase();
  const el = document.getElementById("prompt-template-list");
  const filtered = promptTemplates
    .map((p, idx) => ({ p, idx }))
    .filter(({ p }) => !ql || p.title.toLowerCase().includes(ql) || p.description.toLowerCase().includes(ql) || p.template.toLowerCase().includes(ql));
  if (!filtered.length) {
    el.innerHTML = `<div class="empty-msg">搵唔到符合關鍵字嘅 Prompt 範本。</div>`;
    return;
  }
  el.innerHTML = filtered
    .map(
      ({ p, idx }) => `
      <div class="template-item ${selectedPrompt && selectedPrompt.id === p.id ? "active" : ""}" data-idx="${idx}" onclick="selectPrompt(${idx})">
        <div class="template-title">${escapeHtml(p.title)}</div>
        <div class="template-desc">${escapeHtml(p.description)}</div>
      </div>`
    )
    .join("");
}

async function loadPrompts() {
  const res = await fetch("/api/suggest/prompts");
  const data = await res.json();
  promptTemplates = data.prompts || [];
  if (promptTemplates.length && !selectedPrompt) {
    selectedPrompt = promptTemplates[0];
    rebuildPrompt();
  }
  const sEl = document.getElementById("prompt-search");
  renderPromptList(sEl ? sEl.value : "");
}

function selectPrompt(idx) {
  selectedPrompt = promptTemplates[idx];
  document.querySelectorAll(".template-item").forEach((el) => {
    el.classList.toggle("active", Number(el.dataset.idx) === idx);
  });
  rebuildPrompt();
}

function rebuildPrompt() {
  if (!selectedPrompt) return;
  const fileInfo = document.getElementById("prompt-input-file").value.trim() || "（請填寫輸入檔案名及欄位名，勿貼真實機密數字）";
  const goalInfo = document.getElementById("prompt-input-goal").value.trim() || "（請填寫處理規則同預期輸出檔名）";
  const text = selectedPrompt.template
    .replace("{FILE_INFO}", fileInfo)
    .replace("{GOAL_INFO}", goalInfo);
  document.getElementById("prompt-output").value = text;
}

function useIdeaInPrompt(title, desc) {
  document.querySelectorAll(".suggest-tabs .pill").forEach((p) => {
    p.classList.toggle("active", p.dataset.sub === "prompts");
  });
  document.getElementById("sub-ideas").classList.remove("active");
  document.getElementById("sub-prompts").classList.add("active");
  document.getElementById("prompt-input-goal").value = `${title}：${desc}`;
  if (!promptTemplates.length) {
    loadPrompts().then(rebuildPrompt);
  } else {
    rebuildPrompt();
  }
}

function showMarkdownModal(title, sub, markdown, downloadHref = "") {
  document.getElementById("md-title").textContent = title;
  document.getElementById("md-sub").textContent = sub;
  document.getElementById("md-content").value = markdown;
  const dl = document.getElementById("btn-download-md");
  if (downloadHref) {
    dl.href = downloadHref;
    dl.classList.remove("hidden");
  } else {
    dl.classList.add("hidden");
  }
  document.getElementById("modal-doc").classList.remove("hidden");
}

async function generateStoreDocs() {
  toast("正在自動檢查 Store 內所有 Python 腳本…");
  const res = await fetch("/api/docs/generate", { method: "POST" });
  const data = await res.json();
  if (!data.ok) return toast(data.error || "產生失敗");
  toast(`已完成！共分析 ${data.count} 個腳本，已寫入 ${data.doc_path}`);
  showMarkdownModal(
    "📝 Store 中文說明文件（已自動儲存）",
    `已寫入 ${data.doc_path} · ${data.export_path} · store/docs/（${data.count} 份個別檔案）`,
    data.markdown,
    "/api/files/download/data_out/STORE_DOCS.md"
  );
  loadOverview();
}

async function analyzeCurrentTool() {
  if (!currentTool) return;
  const res = await fetch(`/api/docs/store/${currentTool.id}?save=1`);
  const data = await res.json();
  if (!data.ok) return toast(data.error || "分析失敗");
  const dlUrl = data.download_name ? `/api/files/download/data_out/${encodeURIComponent(data.download_name)}` : "";
  showMarkdownModal(
    `📝 腳本分析：${data.title}`,
    `${data.path} · 已匯出至 data_out/${data.download_name || ""}`,
    data.markdown,
    dlUrl
  );
  loadOverview();
}

async function analyzeCurrentDraft() {
  const name = document.getElementById("draft-filename").value.trim() || "draft.py";
  const code = document.getElementById("draft-editor").value;
  const res = await fetch("/api/docs/draft", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ name, code }),
  });
  const data = await res.json();
  if (!data.ok) return toast(data.error || "分析失敗");
  showMarkdownModal(`📝 草稿分析：${data.title}`, data.path, data.markdown);
  loadDrafts();
}

// ---------- VBA Store ----------

async function loadVbaStore() {
  const q = encodeURIComponent(document.getElementById("vba-search").value.trim());
  const sort = encodeURIComponent(document.getElementById("vba-sort")?.value || "default");
  const res = await fetch(`/api/vba?category=${currentVbaCategory}&q=${q}&sort=${sort}`);
  const data = await res.json();
  const grid = document.getElementById("vba-grid");
  if (!data.modules.length) {
    grid.innerHTML = `<div class="empty-msg" style="grid-column:1/-1;">搵唔到符合條件嘅 VBA 模組。</div>`;
    return;
  }
  grid.innerHTML = data.modules
    .map((m) => {
      const pinned = (_favorites.vba || []).includes(m.id);
      const usageTag = m.usage_count > 0 ? `<span class="tag" style="background:#fef3c7;color:#92400e;">🔥 ${m.usage_count}</span>` : "";
      return `
      <div class="tool-card">
        <div style="display:flex;justify-content:space-between;align-items:center;">
          <div class="tool-cat">${escapeHtml(m.category_label)} · 品質 ${escapeHtml(m.quality_score)} ${usageTag}</div>
          <button type="button" class="icon-btn" style="font-size:16px;" onclick="toggleFavorite('vba', '${escapeHtml(m.id)}', event)" title="${pinned ? "取消釘選" : "釘選至總覽常用列"}">${pinned ? "⭐" : "☆"}</button>
        </div>
        <h3 class="tool-title">${escapeHtml(m.title)}</h3>
        <p class="tool-desc">${escapeHtml(m.summary || m.filename)}</p>
        ${m.io_spec ? `<div class="spec-card">📥 ${escapeHtml(m.io_spec.input_summary)}</div>` : ""}
        <div class="tag-row">
          ${(m.tags || []).map((tag) => `<span class="tag">${escapeHtml(tag)}</span>`).join("")}
        </div>
        <div class="tool-actions">
          <button class="btn btn-sm btn-primary" onclick="openVbaModal('${escapeHtml(m.id)}')">👁 預覽 / 複製</button>
          <a class="btn btn-sm btn-success" href="/api/vba/${escapeHtml(m.id)}/download">⬇ .bas</a>
        </div>
      </div>`;
    })
    .join("");
}

async function openVbaModal(modId) {
  const res = await fetch(`/api/vba/${modId}`);
  const data = await res.json();
  if (data.error) return toast(data.error);
  const m = data.module;
  currentVbaModule = m;

  document.getElementById("mv-title").textContent = m.title;
  document.getElementById("mv-path").textContent = m.path;
  document.getElementById("mv-summary").textContent = m.summary || "";
  const mvMeta = document.getElementById("mv-meta-badges");
  if (mvMeta) {
    mvMeta.innerHTML = [
      m.app ? `<span class="badge-ok" style="background:#dbeafe;color:#1e40af;">用喺：${escapeHtml(m.app)}</span>` : "",
      m.macro ? `<span class="tag">巨集：<code>${escapeHtml(m.macro)}</code></span>` : "",
      m.covers ? `<span class="tag">ID：${escapeHtml(m.covers)}</span>` : "",
    ].join("");
  }
  const cDet = document.getElementById("mv-const-details");
  const cPre = document.getElementById("mv-consts");
  if (cDet && cPre) {
    if (m.private_consts && m.private_consts.length) {
      cPre.textContent = m.private_consts.join("\n");
      cDet.classList.remove("hidden");
    } else {
      cDet.classList.add("hidden");
    }
  }
  const dDet = document.getElementById("mv-doc-details");
  const dPre = document.getElementById("mv-comment-doc");
  if (dDet && dPre) {
    if (m.comment_doc) {
      dPre.textContent = m.comment_doc;
      dDet.classList.remove("hidden");
    } else {
      dDet.classList.add("hidden");
    }
  }
  document.getElementById("mv-category").value = m.category;
  const mvIoBox = document.getElementById("mv-io-box");
  if (mvIoBox && m.io_spec) {
    mvIoBox.innerHTML =
      sheetSpecHtml(m.io_spec) +
      (m.has_sample ? `<div class="btn-row js-online"><a class="btn btn-sm btn-ghost" style="text-decoration:none;" href="/api/samples/vba/${encodeURIComponent(m.id)}">⬇ 下載空白範本</a></div>` : "") +
      `<div><strong>📤 預期輸出：</strong>${escapeHtml(m.io_spec.output_summary)}</div>`;
  }
  document.getElementById("mv-code").textContent = m.code || "";
  document.getElementById("mv-download-btn").href = `/api/vba/${m.id}/download`;

  const qEl = document.getElementById("mv-quality");
  const checks = (m.quality && m.quality.checks) || [];
  qEl.innerHTML = checks
    .map(
      (ch) =>
        `<span class="${ch.ok ? "badge-ok" : "badge-err"}" title="${escapeHtml(ch.hint)}">${ch.ok ? "✓" : "✕"} ${escapeHtml(ch.name)}</span>`
    )
    .join("");

  const docBtn = document.getElementById("mv-doc-btn");
  docBtn.classList.toggle("hidden", !m.doc_md);
  document.getElementById("modal-vba").classList.remove("hidden");
}

let vbaSuggestions = [];

function copyVbaPrompt(id) {
  const item = vbaSuggestions.find((x) => x.id === id);
  if (item && item.prompt) copyText(item.prompt, "已複製 VBA AI Prompt！");
}

async function addVbaIdea() {
  const title = document.getElementById("vba-idea-title").value.trim();
  if (!title) return toast("請輸入 VBA 建議標題");
  const payload = {
    title,
    category: document.getElementById("vba-idea-category").value,
    app: document.getElementById("vba-idea-app").value,
    difficulty: document.getElementById("vba-idea-diff").value,
    summary: document.getElementById("vba-idea-desc").value.trim(),
  };
  const res = await fetch("/api/suggest/vba", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(payload),
  });
  const data = await res.json();
  if (data.ok) {
    document.getElementById("vba-idea-title").value = "";
    document.getElementById("vba-idea-desc").value = "";
    toast("已加入 VBA 建議清單（並自動產生標準 VBA Prompt）✓");
    loadVbaIdeas();
    loadOverview();
  } else {
    toast(data.error || "新增失敗");
  }
}

async function deleteVbaIdea(id) {
  if (!confirm("確定刪除此 VBA 建議？")) return;
  await fetch(`/api/suggest/vba/${encodeURIComponent(id)}`, { method: "DELETE" });
  loadVbaIdeas();
  loadOverview();
}

async function loadVbaIdeas() {
  const res = await fetch("/api/suggest/vba");
  const data = await res.json();
  vbaSuggestions = data.suggestions || [];
  renderVbaIdeas();
}

function renderVbaIdeas() {
  const grid = document.getElementById("vba-ideas-grid");
  grid.innerHTML = applyIdeaFilter("vba", vbaSuggestions)
    .map(
      (i) => `
      <div class="idea-card">
        <div class="idea-head">
          <h3 class="idea-title">${escapeHtml(i.title)}</h3>
          ${statusSelectHtml("vba", i)}
        </div>
        <div class="idea-meta">${i.topic ? `<strong>${escapeHtml(i.topic)}</strong> · ` : ""}${escapeHtml(i.category_label)} · 用喺：${escapeHtml(i.app || "Excel")} · 難度：${escapeHtml(i.difficulty)}${i.time_saved ? ` · 預計慳時：${escapeHtml(i.time_saved)}` : ""}</div>
        <p class="tool-desc">${escapeHtml(i.description)}</p>
        ${i.linked_path ? `<div class="history-sub">已對應：<code>${escapeHtml(i.linked_path)}</code></div>` : ""}
        <div class="tool-actions">
          <button class="btn btn-sm btn-primary" onclick="copyVbaPrompt('${escapeHtml(i.id)}')">📋 複製 VBA Prompt</button>
          ${i.custom ? `<button class="btn btn-sm btn-danger" onclick="deleteVbaIdea('${escapeHtml(i.id)}')" style="margin-left:auto;">刪</button>` : ""}
        </div>
      </div>`
    )
    .join("") || NO_IDEAS_HTML;
}

let batchItems = [];

const PY_CAT_OPTIONS = [
  ["excel", "📊 Excel / 對數"],
  ["invoice_pdf", "🧾 發票 / PDF"],
  ["tax_finance", "💰 稅務 / 財務"],
  ["word", "📝 Word / 文件"],
  ["web", "🌐 網頁 / 爬蟲"],
  ["database", "🗄️ 資料庫 / SQL"],
  ["automation", "⚙️ 自動歸檔 / 提醒"],
];

let VBA_CAT_OPTIONS = []; // 由 /api/vba-categories 載入（內置 + 自訂）
let vbaCats = [];

function setVbaCats(cats) {
  vbaCats = cats || [];
  VBA_CAT_OPTIONS = vbaCats.map((c) => [c.id, `${c.icon} ${c.label}`]);
  document.querySelectorAll("select.js-vba-cats").forEach((sel) => {
    const keep = sel.value;
    sel.innerHTML = VBA_CAT_OPTIONS.map(([v, l]) => `<option value="${escapeHtml(v)}">${escapeHtml(l)}</option>`).join("");
    if (vbaCats.some((c) => c.id === keep)) sel.value = keep;
  });
  const box = document.getElementById("vba-category-pills");
  box.querySelectorAll("[data-vcat]").forEach((p) => !["all", "word"].includes(p.dataset.vcat) && p.remove());
  box.querySelector('[data-vcat="word"]').insertAdjacentHTML(
    "beforebegin",
    VBA_CAT_OPTIONS.map(([v, l]) => `<button class="pill" data-vcat="${escapeHtml(v)}">${escapeHtml(l)}</button>`).join("")
  );
  if (!["all", "word"].includes(currentVbaCategory) && !vbaCats.some((c) => c.id === currentVbaCategory)) currentVbaCategory = "all";
  box.querySelectorAll("[data-vcat]").forEach((p) => p.classList.toggle("active", p.dataset.vcat === currentVbaCategory));
  const custom = vbaCats.filter((c) => c.custom);
  document.getElementById("vc-list").innerHTML = custom.length
    ? custom
        .map(
          (c) =>
            `<div class="cat-item"><span>${escapeHtml(c.icon)} ${escapeHtml(c.label)}</span><button type="button" class="btn btn-sm btn-ghost" onclick="deleteVbaCategory('${escapeHtml(c.id)}')">刪除</button></div>`
        )
        .join("")
    : `<div class="empty-msg">未有自訂分類。</div>`;
}

async function loadVbaCats() {
  setVbaCats((await (await fetch("/api/vba-categories")).json()).categories);
}

function openVbaCats() {
  document.getElementById("modal-vba-cats").classList.remove("hidden");
  document.getElementById("vc-label").focus();
}

async function addVbaCategory() {
  const label = document.getElementById("vc-label");
  const icon = document.getElementById("vc-icon");
  const res = await fetch("/api/vba-categories", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ label: label.value, icon: icon.value }),
  });
  const data = await res.json();
  if (!data.ok) return toast(data.error || "新增失敗");
  label.value = icon.value = "";
  setVbaCats(data.categories);
  toast(`已新增分類：${data.category.label}`);
}

async function deleteVbaCategory(id) {
  const data = await (await fetch(`/api/vba-categories/${encodeURIComponent(id)}`, { method: "DELETE" })).json();
  if (!data.ok) return toast(data.error || "刪除失敗");
  setVbaCats(data.categories);
  loadVbaStore();
}

async function changeVbaCategory(category) {
  const mod = currentVbaModule;
  const res = await fetch(`/api/vba/${encodeURIComponent(mod.id)}`, {
    method: "PATCH",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ category }),
  });
  const data = await res.json();
  if (!data.ok) {
    document.getElementById("mv-category").value = mod.category;
    return toast(data.error || "改分類失敗");
  }
  mod.category = category;
  mod.code = (mod.code || "").replace(/^([ \t]*'[ \t]*@Category[ \t]*:).*$/im, `$1 ${category}`);
  document.getElementById("mv-code").textContent = mod.code;
  toast("已改分類");
  loadVbaStore();
}

async function parseBatchImport() {
  const filesInput = document.getElementById("batch-files");
  const text = document.getElementById("batch-text").value;
  if (!filesInput.files.length && !text.trim()) {
    return toast("請先貼上 Markdown 內容或者揀選檔案！");
  }

  const statusEl = document.getElementById("batch-status");
  statusEl.textContent = "解析中…";

  const fd = new FormData();
  fd.append("text", text);
  for (const f of filesInput.files) fd.append("files", f);

  const res = await fetch("/api/batch-import/parse", { method: "POST", body: fd });
  const data = await res.json();
  if (!data.ok) return toast(data.error || "解析失敗");

  batchItems = data.items || [];
  const pyOpts = data.py_idea_options || [];
  const vbaOpts = data.vba_idea_options || [];
  const autoMatchedCount = batchItems.filter((it) => it.matched_idea_id).length;
  statusEl.textContent = batchItems.length
    ? `搵到 ${batchItems.length} 段程式碼（自動配對到 ${autoMatchedCount} 項建議）`
    : "搵唔到任何 Python 或 VBA 程式碼區塊";

  const previewEl = document.getElementById("batch-preview");
  const commitBtn = document.getElementById("btn-batch-commit");
  if (!batchItems.length) {
    previewEl.innerHTML = `<div class="empty-msg">未偵測到 \`\`\`python / \`\`\`vba 區塊或 .py / .bas 檔。</div>`;
    commitBtn.classList.add("hidden");
    return;
  }

  previewEl.innerHTML = batchItems
    .map((it, idx) => {
      const cats = it.kind === "vba" ? VBA_CAT_OPTIONS : PY_CAT_OPTIONS;
      const catOpts = cats
        .map(([val, lbl]) => `<option value="${val}" ${it.category === val ? "selected" : ""}>${lbl}</option>`)
        .join("");
      const badge = it.kind === "vba" ? `<span class="badge-ok">VBA</span>` : `<span class="badge-ok" style="background:#dbeafe;color:#1e40af;">PY</span>`;
      const targetHtml =
        it.kind === "py"
          ? `<select class="status-select batch-target" data-idx="${idx}">
               <option value="draft" ${it.target === "draft" ? "selected" : ""}>存至 Workspace 草稿</option>
               <option value="store" ${it.target === "store" ? "selected" : ""}>直接存至 Store</option>
             </select>`
          : `<span class="tag">存至 VBA 模組庫</span>`;
      const ideaPool = it.kind === "vba" ? vbaOpts : pyOpts;
      const ideaOptsHtml =
        `<option value="">（不對應建議）</option>` +
        ideaPool
          .map(
            (opt) =>
              `<option value="${escapeHtml(opt.id)}" ${it.matched_idea_id === opt.id ? "selected" : ""}>${opt.status === "done" ? "✓ " : ""}[${escapeHtml(opt.id)}] ${escapeHtml(opt.title)}</option>`
          )
          .join("");
      return `
        <div class="history-item" style="flex-direction:column; align-items:stretch; gap:6px;">
          <div style="display:flex; align-items:center; gap:8px; flex-wrap:wrap;">
            <input type="checkbox" class="batch-chk" data-idx="${idx}" checked />
            ${badge}
            <input type="text" class="input batch-fname" data-idx="${idx}" value="${escapeHtml(it.filename)}" style="max-width:210px; padding:4px 8px; font-family:Consolas,monospace;" />
            <input type="text" class="input batch-title" data-idx="${idx}" value="${escapeHtml(it.title)}" placeholder="中文標題" style="flex:1; min-width:160px; padding:4px 8px;" />
            <select class="status-select batch-cat" data-idx="${idx}">${catOpts}</select>
            ${targetHtml}
          </div>
          <div style="display:flex; align-items:center; gap:8px; flex-wrap:wrap;">
            <span class="history-sub" style="white-space:nowrap;">🎯 對應建議（匯入後自動標記已完成）：</span>
            <select class="status-select batch-idea" data-idx="${idx}" style="flex:1; min-width:220px;">${ideaOptsHtml}</select>
            <span class="history-sub">${it.line_count} 行 · 來源：${escapeHtml(it.source)}</span>
          </div>
        </div>`;
    })
    .join("");
  commitBtn.classList.remove("hidden");
}

async function commitBatchImport() {
  const selected = [];
  document.querySelectorAll(".batch-chk").forEach((chk) => {
    if (!chk.checked) return;
    const idx = Number(chk.dataset.idx);
    const it = { ...batchItems[idx] };
    it.filename = document.querySelector(`.batch-fname[data-idx="${idx}"]`).value.trim();
    it.title = document.querySelector(`.batch-title[data-idx="${idx}"]`).value.trim();
    it.category = document.querySelector(`.batch-cat[data-idx="${idx}"]`).value;
    const ideaEl = document.querySelector(`.batch-idea[data-idx="${idx}"]`);
    it.matched_idea_id = ideaEl ? ideaEl.value : "";
    const tgtEl = document.querySelector(`.batch-target[data-idx="${idx}"]`);
    if (tgtEl) it.target = tgtEl.value;
    selected.push(it);
  });

  if (!selected.length) return toast("請至少勾選一項程式碼！");

  const res = await fetch("/api/batch-import/commit", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ items: selected }),
  });
  const data = await res.json();
  if (!data.ok) return toast(data.error || "匯入失敗");

  const doneCount = data.marked_done_count || 0;
  // Reset input fields & pending list right after successful commit to prevent accidental re-upload
  document.getElementById("batch-files").value = "";
  document.getElementById("batch-text").value = "";
  batchItems = [];

  toast(`✅ 已匯入 ${data.count} 個腳本，並標記完成 ${doneCount} 項建議！`);
  document.getElementById("batch-status").textContent = `成功匯入 ${data.count} 個檔案！自動標記完成 ${doneCount} 項建議！`;
  const doneHtml = (data.marked_done || [])
    .map((m) => `<div class="history-item"><span class="badge-ok">✓ 已完成</span><div class="history-main"><div class="history-name">[${escapeHtml(m.id)}] ${escapeHtml(m.title)}</div><div class="history-sub">${m.kind.toUpperCase()} 建議已自動更新狀態</div></div></div>`)
    .join("");
  document.getElementById("batch-preview").innerHTML =
    data.saved
      .map((s) => `<div class="history-item"><span class="badge-ok">${s.kind.toUpperCase()}</span><div class="history-main"><div class="history-name">${escapeHtml(s.title)}</div><div class="history-sub">已儲存至 ${escapeHtml(s.path)}</div></div></div>`)
      .join("") + doneHtml;
  document.getElementById("btn-batch-commit").classList.add("hidden");
  loadOverview();
  loadStore();
  loadVbaStore();
  loadDrafts();
  loadIdeas();
  loadVbaIdeas();
}

// ---------- VBA Workspace ----------

async function loadVbaDrafts() {
  const res = await fetch("/api/vba-drafts");
  const data = await res.json();
  const el = document.getElementById("vba-draft-list");
  const drafts = data.drafts || [];
  if (!drafts.length) {
    el.innerHTML = `<div class="empty-msg">未有 VBA 草稿，撳「+ 新增」開始</div>`;
    return;
  }
  el.innerHTML = drafts
    .map(
      (d) => `
      <div class="file-item ${d.name === currentVbaDraft ? "active" : ""}" onclick="openVbaDraft('${escapeHtml(d.name)}')">
        <span class="file-name">🧩 ${escapeHtml(d.name)}</span>
        <span class="file-size">${fmtSize(d.size)}</span>
      </div>`
    )
    .join("");
}

function renderVbaQuality(q) {
  const scoreEl = document.getElementById("vba-quality-score");
  const resEl = document.getElementById("vba-quality-results");
  if (!q || !q.checks) return;
  scoreEl.textContent = `分數：${q.score} / ${q.total}`;
  resEl.innerHTML = q.checks
    .map(
      (ch) =>
        `<span class="${ch.ok ? "badge-ok" : "badge-err"}" title="${escapeHtml(ch.hint)}">${ch.ok ? "✓" : "✕"} ${escapeHtml(ch.name)}</span>`
    )
    .join("");
}

async function openVbaDraft(name) {
  const res = await fetch(`/api/vba-drafts/${encodeURIComponent(name)}`);
  const data = await res.json();
  if (data.error) return toast(data.error);
  currentVbaDraft = data.name;
  document.getElementById("vba-draft-filename").value = data.name;
  document.getElementById("vba-draft-editor").value = data.code;
  document.getElementById("vba-editor-status").textContent = `已開啟 ${data.name}`;
  renderVbaQuality(data.quality);
  loadVbaDrafts();
}

function newVbaDraftTemplate() {
  const ts = new Date().toISOString().slice(0, 10).replace(/-/g, "");
  currentVbaDraft = `mod_Draft_${ts}.bas`;
  document.getElementById("vba-draft-filename").value = currentVbaDraft;
  document.getElementById("vba-draft-editor").value = `Attribute VB_Name = "mod_Draft_${ts}"
' @Title: [新 VBA 工具名稱]
' @Category: cleaning
' @Summary: 簡述呢個 VBA 宏嘅用途
' @Tags: VBA, draft
' @Updated: ${new Date().toISOString().slice(0, 10)}
Option Explicit

Public Sub My_New_Macro()
    Dim ws As Worksheet
    Dim prevScreen As Boolean, prevEvents As Boolean, prevCalc As XlCalculation

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation

    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    Set ws = ActiveSheet
    ' TODO: 在此填寫你嘅邏輯

    MsgBox "完成！", vbInformation, "Office Toolbox"

CleanExit:
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "錯誤 (" & Err.Number & "): " & Err.Description, vbCritical, "VBA Error"
    Resume CleanExit
End Sub
`;
  document.getElementById("vba-editor-status").textContent = "新 VBA 草稿（未儲存）";
  checkVbaDraftQuality();
}

async function saveVbaDraft(silent = false) {
  const name = document.getElementById("vba-draft-filename").value.trim() || "mod_Draft.bas";
  const code = document.getElementById("vba-draft-editor").value;
  const res = await fetch("/api/vba-drafts", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ name, code }),
  });
  const data = await res.json();
  if (data.ok) {
    currentVbaDraft = data.name;
    document.getElementById("vba-draft-filename").value = data.name;
    document.getElementById("vba-editor-status").textContent = `已儲存：${data.name}`;
    renderVbaQuality(data.quality);
    if (!silent) toast(`已儲存 VBA 草稿 ${data.name}`);
    loadVbaDrafts();
    loadOverview();
  }
}

async function checkVbaDraftQuality() {
  const code = document.getElementById("vba-draft-editor").value;
  const res = await fetch("/api/vba/check", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ code }),
  });
  const q = await res.json();
  renderVbaQuality(q);
  document.getElementById("vba-editor-status").textContent = `品質檢查完成：${q.score} / ${q.total}`;
}

async function autoRenameVbaDraft() {
  const code = document.getElementById("vba-draft-editor").value;
  const name = document.getElementById("vba-draft-filename").value.trim();
  if (!code.trim()) return toast("請先輸入或貼上 VBA 程式碼");
  const res = await fetch("/api/suggest-name", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ name, code, kind: "vba" }),
  });
  const s = await res.json();
  if (!s.ok) return toast("無法自動命名");
  document.getElementById("vba-draft-filename").value = s.filename;
  document.getElementById("vba-editor-status").textContent = `已建議名稱：${s.filename}（${s.reason}）`;
  toast(`已建議 VBA 檔名：${s.filename}`);
}

async function deleteVbaDraft() {
  const name = document.getElementById("vba-draft-filename").value.trim();
  if (!name) return;
  if (!confirm(`確定刪除 VBA 草稿「${name}」？`)) return;
  const res = await fetch(`/api/vba-drafts/${encodeURIComponent(name)}`, { method: "DELETE" });
  const data = await res.json();
  if (data.ok) {
    toast("已刪除 VBA 草稿");
    currentVbaDraft = "";
    document.getElementById("vba-draft-filename").value = "";
    document.getElementById("vba-draft-editor").value = "";
    loadVbaDrafts();
    loadOverview();
  }
}

async function openVbaPromoteModal() {
  const name = document.getElementById("vba-draft-filename").value.trim();
  const code = document.getElementById("vba-draft-editor").value;
  if (!name || !code.trim()) return toast("請先輸入或開啟一份 VBA 草稿");
  const res = await fetch("/api/suggest-name", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ name, code, kind: "vba" }),
  });
  const s = await res.json();
  document.getElementById("vpr-title").value = s.title || name.replace(/\.bas$/i, "");
  if (s.category) document.getElementById("vpr-category").value = s.category;
  document.getElementById("vpr-summary").value = s.summary || "";
  document.getElementById("vpr-tags").value = (s.tags || []).join(", ");
  document.getElementById("modal-vba-promote").classList.remove("hidden");
}

async function confirmVbaPromote() {
  const payload = {
    name: document.getElementById("vba-draft-filename").value.trim(),
    code: document.getElementById("vba-draft-editor").value,
    title: document.getElementById("vpr-title").value.trim(),
    category: document.getElementById("vpr-category").value,
    summary: document.getElementById("vpr-summary").value.trim(),
    tags: document.getElementById("vpr-tags").value.trim(),
  };
  const res = await fetch("/api/vba-drafts/promote", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(payload),
  });
  const data = await res.json();
  if (!data.ok) return toast(data.error || "發佈失敗");
  closeModal("modal-vba-promote");
  toast(`已發佈至 VBA 模組庫：${data.filename}`);
  loadVbaStore();
  loadOverview();
}

// ---------- Excel Formula Analyzer & Suggester ----------

let formulaTemplatesCache = [];

function fillSampleFormula(f) {
  document.getElementById("formula-input").value = f;
  runAnalyzeFormula();
}

function copyFormulaTpl(idx) {
  const tpl = formulaTemplatesCache[idx];
  if (tpl) copyText(tpl.formula, `已複製公式：${tpl.title}`);
}

function analyzeFormulaTpl(idx) {
  const tpl = formulaTemplatesCache[idx];
  if (tpl) fillSampleFormula(tpl.formula);
}

async function runFormulaAutofix(action) {
  const inp = document.getElementById("formula-input");
  const formula = inp.value.trim();
  if (!formula) return toast("請先貼上一條公式！");
  const res = await fetch("/api/formula/autofix", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ formula, action }),
  });
  const data = await res.json();
  if (!data.ok) return toast(data.error || "無法自動修復");
  inp.value = data.formula;
  toast(data.message || "已優化公式！");
  runAnalyzeFormula();
}

function buildFormula() {
  const type = document.getElementById("fb-type")?.value || "sumifs";
  const shRaw = (document.getElementById("fb-sheet")?.value || "GL").trim();
  const sh = shRaw ? (shRaw.includes(" ") ? `'${shRaw}'!` : `${shRaw}!`) : "";
  const k = (document.getElementById("fb-key-col")?.value || "A").trim().toUpperCase();
  const v = (document.getElementById("fb-val-col")?.value || "D").trim().toUpperCase();
  const cell = (document.getElementById("fb-cell")?.value || "A2").trim().toUpperCase();

  let out = "";
  if (type === "sumifs") {
    out = `=SUMIFS(${sh}$${v}$2:$${v}$5000, ${sh}$${k}$2:$${k}$5000, ${cell})`;
  } else if (type === "xlookup") {
    out = `=XLOOKUP(${cell}, ${sh}$${k}$2:$${k}$5000, ${sh}$${v}$2:$${v}$5000, 0)`;
  } else if (type === "index_match") {
    out = `=IFERROR(INDEX(${sh}$${v}$2:$${v}$5000, MATCH(${cell}, ${sh}$${k}$2:$${k}$5000, 0)), 0)`;
  } else if (type === "aging") {
    out = `=IFS(${cell}<=0,"Current", ${cell}<=30,"1-30 Days", ${cell}<=60,"31-60 Days", ${cell}<=90,"61-90 Days", TRUE,"90+ Days")`;
  } else if (type === "dup") {
    out = `=IF(COUNTIF($${k}$2:$${k}$5000, ${cell})>1, "重複", "唯一")`;
  } else if (type === "yoy") {
    out = `=IFERROR((${v}2-${k}2)/ABS(${k}2), 0)`;
  } else if (type === "diff") {
    out = `=IF(ABS(ROUND(${k}2-${v}2, 2))=0, "OK", "DIFF: "&TEXT(${k}2-${v}2, "#,##0.00"))`;
  }
  const outEl = document.getElementById("fb-output");
  if (outEl) outEl.value = out;
}

async function copyFormulaAiPrompt() {
  const formula = document.getElementById("formula-input").value.trim();
  if (!formula) return toast("請先貼上一條公式！");
  const prompt =
    `請用繁體中文（zh-hk）幫我檢查、解釋並優化呢條 Excel 公式：\n` +
    `【公式】\n\`${formula}\`\n\n` +
    `【請回覆】\n1) 簡明中文用途（2-3句）\n2) 有冇隱藏風險（#N/A、浮點尾數、整欄參照、$ 鎖定）\n3) 優化版公式（同時提供 365 新版同舊版兼容）\n\n` +
    `【慳 Token 要求】直接重點回答，免客套開場白。`;
  copyText(prompt, "已複製公式 AI Prompt，可直接貼俾 Claude / Antigravity！");
}

let _savedFormulasCache = [];

async function loadSavedFormulas() {
  const res = await fetch("/api/formula/saved");
  const data = await res.json();
  _savedFormulasCache = data.saved || [];
  const grid = document.getElementById("saved-formulas-grid");
  if (!grid) return;
  if (!_savedFormulasCache.length) {
    grid.innerHTML = `<div class="empty-msg" style="grid-column:1/-1;">未有收藏公式 — 喺上面輸入公式後撳「⭐ 收藏」即可存入呢度！</div>`;
    return;
  }
  grid.innerHTML = _savedFormulasCache
    .map(
      (s, idx) => `
      <div class="idea-card">
        <div class="idea-head">
          <h3 class="idea-title">${escapeHtml(s.title)}</h3>
          <span class="tag">${escapeHtml(s.category || "自訂")}</span>
        </div>
        <pre class="code-preview" style="margin:4px 0; padding:8px; white-space:pre-wrap; word-break:break-all;">${escapeHtml(s.formula)}</pre>
        ${s.note ? `<p class="tool-desc">${escapeHtml(s.note)}</p>` : ""}
        <div class="tool-actions">
          <button class="btn btn-sm btn-primary" onclick="copyText(_savedFormulasCache[${idx}].formula, '已複製收藏公式！')">📋 複製</button>
          <button class="btn btn-sm btn-ghost" onclick="fillSampleFormula(_savedFormulasCache[${idx}].formula)">🔍 分析</button>
          <button class="btn btn-sm btn-danger" style="margin-left:auto;" onclick="deleteSavedFormula('${escapeHtml(s.id)}')">刪</button>
        </div>
      </div>`
    )
    .join("");
}

async function saveCurrentFormula() {
  const formula = document.getElementById("formula-input").value.trim();
  if (!formula) return toast("請先輸入要收藏嘅公式！");
  const title = prompt("幫呢條公式改個標題（例：公司A GL 對數公式）：");
  if (!title || !title.trim()) return;
  const note = prompt("簡短備註（可留空）：") || "";
  const res = await fetch("/api/formula/saved", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ title: title.trim(), formula, note: note.trim(), category: "個人收藏" }),
  });
  const data = await res.json();
  if (data.ok) {
    toast("⭐ 已收藏公式！");
    loadSavedFormulas();
  }
}

async function deleteSavedFormula(id) {
  if (!confirm("確定刪除呢條收藏公式？")) return;
  await fetch(`/api/formula/saved/${encodeURIComponent(id)}`, { method: "DELETE" });
  loadSavedFormulas();
}

async function runAnalyzeFormula() {
  const formula = document.getElementById("formula-input").value.trim();
  if (!formula) return toast("請先貼上一條 Excel 公式！");
  const res = await fetch("/api/formula/analyze", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ formula }),
  });
  const d = await res.json();
  if (!d.ok) return toast(d.error || "分析失敗");

  document.getElementById("formula-result").classList.remove("hidden");
  document.getElementById("formula-badges").innerHTML = [
    `<span class="${d.paren_ok ? "badge-ok" : "badge-err"}">${d.paren_ok ? "✓ 括號平衡" : "✕ 括號唔平衡"} (${d.open_parens} / ${d.close_parens})</span>`,
    `<span class="badge-ok" style="background:#dbeafe;color:#1e40af;">嵌套層數：${d.nesting_depth}</span>`,
    `<span class="tag">複雜度：${escapeHtml(d.complexity)}</span>`,
    d.cross_sheets.length ? `<span class="tag">跨工作表：${escapeHtml(d.cross_sheets.join(", "))}</span>` : "",
  ].join("");

  const fnEl = document.getElementById("formula-functions");
  fnEl.innerHTML = d.functions.length
    ? d.functions
        .map((fn) => `<div><code style="background:#e2e8f0;padding:1px 6px;border-radius:4px;font-weight:700;">${escapeHtml(fn.name)}</code> <strong>${escapeHtml(fn.label)}</strong> — ${escapeHtml(fn.desc)}</div>`)
        .join("")
    : `<div class="empty-msg">未偵測到內建函數（可能係純加減乘除公式）。</div>`;

  document.getElementById("formula-suggestions").innerHTML = d.suggestions
    .map((s) => `<li>${escapeHtml(s)}</li>`)
    .join("");

  document.getElementById("formula-refs").innerHTML = d.refs.length
    ? `<strong>偵測到參照範圍：</strong>${d.refs.map((r) => `<code>${escapeHtml(r)}</code>`).join("、")}`
    : "";
}

async function loadFormulaTemplates() {
  const q = encodeURIComponent(document.getElementById("formula-tpl-search").value.trim());
  const res = await fetch(`/api/formula/templates?q=${q}`);
  const data = await res.json();
  formulaTemplatesCache = data.templates || [];
  const grid = document.getElementById("formula-tpl-grid");
  if (!formulaTemplatesCache.length) {
    grid.innerHTML = `<div class="empty-msg" style="grid-column:1/-1;">搵唔到符合關鍵字嘅公式建議。</div>`;
    return;
  }
  grid.innerHTML = formulaTemplatesCache
    .map(
      (t, idx) => `
      <div class="idea-card">
        <div class="idea-head">
          <h3 class="idea-title">${escapeHtml(t.title)}</h3>
          <span class="tag">${escapeHtml(t.category)}</span>
        </div>
        <pre class="code-preview" style="margin:4px 0; padding:8px; white-space:pre-wrap; word-break:break-all;">${escapeHtml(t.formula)}</pre>
        <p class="tool-desc">${escapeHtml(t.desc)}</p>
        <div class="tool-actions">
          <button class="btn btn-sm btn-primary" onclick="copyFormulaTpl(${idx})">📋 複製公式</button>
          <button class="btn btn-sm btn-ghost" onclick="analyzeFormulaTpl(${idx})">🔍 套入分析</button>
        </div>
      </div>`
    )
    .join("");
}

async function generateBatchExportIdeas() {
  const kind = document.getElementById("exp-kind").value;
  const status = document.getElementById("exp-status").value;
  const limit = document.getElementById("exp-limit").value;
  const res = await fetch(`/api/suggest/export-batch?kind=${kind}&status=${status}&limit=${limit}`);
  const data = await res.json();
  if (!data.ok) return toast("匯出失敗");
  document.getElementById("exp-md-out").value = data.markdown;
  document.getElementById("exp-meta").textContent = `共 ${data.total} 項（Python ${data.py_count} + VBA ${data.vba_count}）`;
}

function downloadBatchExportMd() {
  const content = document.getElementById("exp-md-out").value;
  if (!content.trim()) return toast("請先產生內容");
  const blob = new Blob([content], { type: "text/markdown;charset=utf-8" });
  const a = document.createElement("a");
  a.href = URL.createObjectURL(blob);
  a.download = `PY_VBA_Suggestions_${new Date().toISOString().slice(0, 10)}.md`;
  a.click();
  URL.revokeObjectURL(a.href);
  toast("已下載建議 Markdown 檔案！");
}

// ---------- Backup / Restore ----------

async function restoreBackup() {
  const input = document.getElementById("backup-file");
  if (!input.files.length) return toast("請先選擇備份 ZIP");
  if (!confirm("還原會覆寫同名嘅工具、VBA、草稿同建議；只存在於呢部電腦嘅項目會保留。\n\n還原前會自動備份現有版本。只好還原你自己匯出嘅備份。繼續？")) return;
  const body = new FormData();
  body.append("file", input.files[0]);
  const res = await fetch("/api/backup/restore", { method: "POST", body });
  const data = await res.json();
  if (!data.ok) return toast(data.error || "還原失敗");
  input.value = "";
  document.getElementById("backup-result").textContent =
    `✅ 已還原 ${data.restored} 個檔案。還原前嘅版本：${data.safety_backup}。請重新整理頁面。`;
  toast("還原完成！");
}

// ---------- Settings ----------

async function loadSettings() {
  const res = await fetch("/api/settings");
  const data = await res.json();
  if (!data.ok) return;
  const s = data.settings;
  document.getElementById("set-data-in").value = s.data_in_dir;
  document.getElementById("set-data-out").value = s.data_out_dir;
  document.getElementById("set-in-resolved").textContent = `目前實際路徑：${s.resolved_data_in}`;
  document.getElementById("set-out-resolved").textContent = `目前實際路徑：${s.resolved_data_out}`;
  document.getElementById("set-timeout").value = s.timeout_seconds;
  document.getElementById("set-project-note").textContent = s.project
    ? `而家用緊項目「${s.project}」自己嘅資料夾；以下資料夾只係俾「預設」項目用。` : "";
  document.getElementById("set-auto-reload").checked = !!s.auto_reload;
  document.getElementById("set-status").textContent = "";
}

async function pickSettingsFolder(which) {
  toast("正在開啟本機資料夾選擇視窗…");
  const res = await fetch("/api/pick-folder", { method: "POST" });
  const data = await res.json();
  if (data.cancelled) return;
  if (!data.ok) return toast(data.error || "無法選擇資料夾");
  const inputId = which === "in" ? "set-data-in" : "set-data-out";
  document.getElementById(inputId).value = data.path;
  toast(`已選擇：${data.path}（記得撳「儲存設定」）`);
}

async function saveSettings() {
  const payload = {
    data_in_dir: document.getElementById("set-data-in").value.trim() || "workspace/data_in",
    data_out_dir: document.getElementById("set-data-out").value.trim() || "workspace/data_out",
    timeout_seconds: Number(document.getElementById("set-timeout").value) || 60,
    auto_reload: document.getElementById("set-auto-reload").checked,
  };
  const res = await fetch("/api/settings", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(payload),
  });
  const data = await res.json();
  if (!data.ok) return toast(data.error || "儲存失敗");
  const s = data.settings;
  document.getElementById("set-in-resolved").textContent = `目前實際路徑：${s.resolved_data_in}`;
  document.getElementById("set-out-resolved").textContent = `目前實際路徑：${s.resolved_data_out}`;
  document.getElementById("set-status").textContent = "✅ 設定已儲存並即時生效！";
  toast("✅ 已儲存設定並即時更新輸入/輸出夾！");
  loadOverview();
  loadFiles();
}

let _cbCategory = "all";
let _cbCache = [];

async function loadFormulaCheckbook() {
  const q = encodeURIComponent((document.getElementById("cb-search")?.value || "").trim());
  const res = await fetch(`/api/formula/checkbook?category=${_cbCategory}&q=${q}`);
  const data = await res.json();
  _cbCache = data.items || [];
  const tbody = document.getElementById("cb-tbody");
  if (!tbody) return;
  if (!_cbCache.length) {
    tbody.innerHTML = `<tr><td colspan="5" style="padding:18px;text-align:center;color:#64748b;">搵唔到符合關鍵字嘅函數或錯誤碼。</td></tr>`;
    return;
  }
  tbody.innerHTML = _cbCache
    .map(
      (x, idx) => `
      <tr style="border-bottom:1px solid #e2e8f0; background:${idx % 2 === 0 ? "#ffffff" : "#f8fafc"}; vertical-align:top;">
        <td style="padding:8px 10px; font-family:Consolas,monospace; font-weight:700; color:#1e40af; white-space:nowrap;">${escapeHtml(x.name)}</td>
        <td style="padding:8px 10px; white-space:nowrap; font-weight:600;">${escapeHtml(x.zh_name)}</td>
        <td style="padding:8px 10px; font-family:Consolas,monospace; font-size:11.5px; color:#334155;">${escapeHtml(x.syntax)}</td>
        <td style="padding:8px 10px;">
          <div>${escapeHtml(x.zh_desc)}</div>
          <div style="color:#64748b; font-size:11.5px; margin-top:2px;">${escapeHtml(x.en_desc)}</div>
        </td>
        <td style="padding:8px 10px;">
          <code style="display:block; background:#f1f5f9; padding:3px 6px; border-radius:5px; font-size:11.5px; word-break:break-all; margin-bottom:4px;">${escapeHtml(x.example)}</code>
          <div class="btn-row">
            <button type="button" class="btn btn-sm btn-ghost" style="padding:2px 7px; font-size:11px;" onclick="copyText(_cbCache[${idx}].example, '已複製範例！')">複製</button>
            ${x.example.startsWith("=") ? `<button type="button" class="btn btn-sm btn-primary" style="padding:2px 7px; font-size:11px;" onclick="fillSampleFormula(_cbCache[${idx}].example)">分析</button>` : ""}
          </div>
        </td>
      </tr>`
    )
    .join("");
}

// ---------- Excel Mini Tools (Amount to Words / Column Converter / CF / Shortcuts) ----------

function _numToEnWords(n) {
  const ones = ["", "ONE", "TWO", "THREE", "FOUR", "FIVE", "SIX", "SEVEN", "EIGHT", "NINE",
    "TEN", "ELEVEN", "TWELVE", "THIRTEEN", "FOURTEEN", "FIFTEEN", "SIXTEEN", "SEVENTEEN", "EIGHTEEN", "NINETEEN"];
  const tens = ["", "", "TWENTY", "THIRTY", "FORTY", "FIFTY", "SIXTY", "SEVENTY", "EIGHTY", "NINETY"];
  const scales = ["", "THOUSAND", "MILLION", "BILLION", "TRILLION"];
  if (n === 0) return "ZERO";
  function chunk(num) {
    let s = "";
    if (num >= 100) { s += ones[Math.floor(num / 100)] + " HUNDRED"; num %= 100; if (num) s += " AND "; }
    if (num >= 20) { s += tens[Math.floor(num / 10)]; num %= 10; if (num) s += "-" + ones[num]; }
    else if (num > 0) s += ones[num];
    return s;
  }
  const parts = [];
  let scaleIdx = 0;
  while (n > 0) {
    const c = n % 1000;
    if (c > 0) parts.unshift(chunk(c) + (scales[scaleIdx] ? " " + scales[scaleIdx] : ""));
    n = Math.floor(n / 1000);
    scaleIdx++;
  }
  return parts.join(" ");
}

function _numToZhUpper(amount) {
  const digits = ["零", "壹", "貳", "參", "肆", "伍", "陸", "柒", "捌", "玖"];
  const radices = ["", "拾", "佰", "仟"];
  const big = ["", "萬", "億", "兆"];
  const fixed = amount.toFixed(2);
  const [intStr, decStr] = fixed.split(".");
  let res = "";
  if (Number(intStr) === 0) {
    res = "零元";
  } else {
    const len = intStr.length;
    let zeroCount = 0;
    for (let i = 0; i < len; i++) {
      const n = Number(intStr[i]);
      const p = len - i - 1;
      const q = Math.floor(p / 4);
      const m = p % 4;
      if (n === 0) { zeroCount++; }
      else {
        if (zeroCount > 0) res += "零";
        zeroCount = 0;
        res += digits[n] + radices[m];
      }
      if (m === 0 && zeroCount < 4) res += big[q];
    }
    res += "元";
  }
  const jiao = Number(decStr[0]);
  const fen = Number(decStr[1]);
  if (jiao === 0 && fen === 0) res += "整";
  else {
    if (jiao > 0) res += digits[jiao] + "角";
    else if (fen > 0 && Number(intStr) > 0) res += "零";
    if (fen > 0) res += digits[fen] + "分";
  }
  return res;
}

function convertAmountToWords() {
  const raw = (document.getElementById("amt-words-input")?.value || "").replace(/[,$\s]/g, "");
  const ccy = document.getElementById("amt-words-ccy")?.value || "HKD";
  const enEl = document.getElementById("amt-words-en");
  const zhEl = document.getElementById("amt-words-zh");
  if (!raw || isNaN(Number(raw))) {
    if (enEl) enEl.value = "";
    if (zhEl) zhEl.value = "";
    return;
  }
  const val = Math.abs(Number(raw));
  const ccyNames = { HKD: "HONG KONG DOLLARS", USD: "US DOLLARS", CNY: "RENMINBI YUAN" };
  const intPart = Math.floor(val + 1e-9);
  const cents = Math.round((val - intPart) * 100);
  const en = `${ccyNames[ccy] || ccy} ${_numToEnWords(intPart)}` + (cents > 0 ? ` AND CENTS ${_numToEnWords(cents)}` : "") + " ONLY";
  const zhPrefix = { HKD: "港幣", USD: "美元", CNY: "人民幣" }[ccy] || "";
  if (enEl) enEl.value = en;
  if (zhEl) zhEl.value = zhPrefix + _numToZhUpper(val);
}

function convertColLetter() {
  const raw = (document.getElementById("col-conv-letter")?.value || "").toUpperCase().replace(/[^A-Z]/g, "");
  if (!raw) return;
  let num = 0;
  for (const ch of raw) num = num * 26 + (ch.charCodeAt(0) - 64);
  document.getElementById("col-conv-num").value = num;
  document.getElementById("col-conv-vba").value = `Private Const COL_AMT As Long = ${num}  ' ${raw}`;
}

function convertColNum() {
  let num = parseInt(document.getElementById("col-conv-num")?.value || "", 10);
  if (!num || num < 1) return;
  if (num > 16384) num = 16384;
  let n = num, letter = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    letter = String.fromCharCode(65 + rem) + letter;
    n = Math.floor((n - 1) / 26);
  }
  document.getElementById("col-conv-letter").value = letter;
  document.getElementById("col-conv-vba").value = `Private Const COL_AMT As Long = ${num}  ' ${letter}`;
}

const CF_RECIPES = [
  { title: "逾期未付整行標紅", apply: "選 $A$2:$G$500（D=到期日, E=狀態）", formula: '=AND($D2<TODAY(),$E2<>"Paid")' },
  { title: "重複發票整行高亮", apply: "選 $A$2:$G$500（B=Invoice No.）", formula: '=AND($B2<>"",COUNTIF($B$2:$B$1000,$B2)>1)' },
  { title: "週末入帳交易抽查", apply: "選 $A$2:$G$500（A=過賬日期）", formula: '=WEEKDAY($A2,2)>5' },
  { title: "大額異動抽樣 (>10萬)", apply: "選 $A$2:$G$500（D=金額）", formula: '=ABS($D2)>=100000' },
  { title: "必填欄漏填標色", apply: "選 $A$2:$D$500", formula: '=AND($A2<>"",B2="")' },
  { title: "優雅隔行淺灰底色", apply: "選整張資料表範圍", formula: '=MOD(ROW(),2)=0' },
];

const EXCEL_SHORTCUTS = [
  ["F4", "鎖定 / 切換 $ 絕對參照"],
  ["Alt + =", "一鍵自動加總 (SUM)"],
  ["Ctrl + Shift + L", "開 / 關篩選 (AutoFilter)"],
  ["Ctrl + ;", "快速輸入今日日期"],
  ["Ctrl + Shift + 4", "套用貨幣格式 ($)"],
  ["Ctrl + Shift + 5", "套用百分比格式 (%)"],
  ["Ctrl + [", "追蹤公式參照來源格"],
  ["Ctrl + G → Alt+S", "Go To Special（選空格/常數）"],
  ["Alt + H + O + I", "自動調整欄寬 (AutoFit)"],
  ["Ctrl + Shift + ↑/↓", "秒選成欄連續資料"],
  ["Ctrl + D / R", "向下 / 向右快速填滿"],
  ["Ctrl + `", "顯示 / 隱藏全部公式"],
  ["Alt + Enter", "同一儲存格內換行"],
  ["Ctrl + PgUp/PgDn", "切換工作表分頁"],
  ["Ctrl + Alt + V", "選擇性貼上（貼純值 V）"],
];

const NUM_FMT_RECIPES = [
  // 會計金額
  { cat: "會計金額", title: "會計標準（千分位 + 負數紅括號 + 零顯示 -）", sample: "-1234.5 → (1,234.50)", code: '#,##0.00;[Red](#,##0.00);"-"' },
  { cat: "會計金額", title: "會計對齊（正數右邊預留括號位，列齊數字）", sample: "1234.5 / (1234.5)", code: '#,##0.00_);[Red](#,##0.00);"-"_)' },
  { cat: "會計金額", title: "會計整數（無小數 + 負數紅括號 + 零顯示 -）", sample: "-1234 → (1,234)", code: '#,##0;[Red](#,##0);"-"' },
  { cat: "會計金額", title: "會計零值留空（整張表更清爽）", sample: "0 → （空白）", code: '#,##0.00;[Red](#,##0.00);""' },
  { cat: "會計金額", title: "港幣金額（HK$ + 負數紅括號 + 零顯示 -）", sample: "HK$1,234.50", code: '"HK$"#,##0.00;[Red]"HK$"(#,##0.00);"-"' },
  { cat: "會計金額", title: "美元金額（US$ + 負數紅括號）", sample: "US$1,234.50", code: '"US$"#,##0.00;[Red]"US$"(#,##0.00);"-"' },
  { cat: "會計金額", title: "人民幣金額（RMB + 負數紅括號）", sample: "RMB1,234.50", code: '"RMB"#,##0.00;[Red]"RMB"(#,##0.00);"-"' },
  { cat: "會計金額", title: "英鎊金額（£ + 負數紅括號）", sample: "£1,234.50", code: '"£"#,##0.00;[Red]"£"(#,##0.00);"-"' },
  { cat: "會計金額", title: "歐元金額（€ + 負數紅括號）", sample: "€1,234.50", code: '"€"#,##0.00;[Red]"€"(#,##0.00);"-"' },
  { cat: "會計金額", title: "借貸記號（正數 Dr / 負數 Cr）", sample: "100 Dr / 100 Cr", code: '#,##0.00" Dr";#,##0.00" Cr";"-"' },
  // 大數縮寫
  { cat: "大數縮寫", title: "千元整數縮寫 (K)", sample: "1250000 → 1,250K", code: '#,##0,"K";[Red](#,##0,"K");"-"' },
  { cat: "大數縮寫", title: "千元 1 位小數 (K)", sample: "123450 → 123.5K", code: '#,##0.0,"K";[Red](#,##0.0,"K");"-"' },
  { cat: "大數縮寫", title: "百萬整數縮寫 (M)", sample: "5200000 → 5M", code: '#,##0,,"M";[Red](#,##0,,"M");"-"' },
  { cat: "大數縮寫", title: "百萬 1 位小數 (M)", sample: "5240000 → 5.2M", code: '#,##0.0,,"M";[Red](#,##0.0,,"M");"-"' },
  { cat: "大數縮寫", title: "十億 2 位小數 (B)", sample: "1250000000 → 1.25B", code: '#,##0.00,,,"B";[Red](#,##0.00,,,"B");"-"' },
  // 比率百分比
  { cat: "比率百分比", title: "百分比（升綠跌紅括號）", sample: "12.3% / (4.5%)", code: '[Color10]0.0%;[Red](0.0%);"0.0%"' },
  { cat: "比率百分比", title: "變動箭頭（▲ 升綠 / ▼ 跌紅）", sample: "▲ 12.3% / ▼ 4.5%", code: '[Color10]"▲ "0.0%;[Red]"▼ "0.0%;"-"' },
  { cat: "比率百分比", title: "帶正負號百分比（+12.3% / -4.5%）", sample: "+12.3% / -4.5%", code: '+0.0%;-0.0%;"0.0%"' },
  { cat: "比率百分比", title: "財務比率倍數（如流動比率 2.15x）", sample: "2.15x", code: '0.00"x";[Red](0.00"x");"-"' },
  { cat: "比率百分比", title: "天數顯示（如 AR Days：45 days）", sample: "45 days", code: '0" days";[Red]-0" days";"0 days"' },
  // 日期時間
  { cat: "日期時間", title: "標準 ISO 日期（推薦跨系統用）", sample: "2026-12-31", code: "yyyy-mm-dd" },
  { cat: "日期時間", title: "香港常用日期（DD/MM/YYYY）", sample: "31/12/2026", code: "dd/mm/yyyy" },
  { cat: "日期時間", title: "會計期間英文（Dec-26）", sample: "Dec-26", code: "mmm-yy" },
  { cat: "日期時間", title: "完整英文月份日期（31 Dec 2026）", sample: "31 Dec 2026", code: "dd mmm yyyy" },
  { cat: "日期時間", title: "繁體中文年月日", sample: "2026年12月31日", code: 'yyyy"年"mm"月"dd"日"' },
  { cat: "日期時間", title: "日期 + 星期（稽核週末好用）", sample: "2026-12-31 (Thu)", code: "yyyy-mm-dd (ddd)" },
  { cat: "日期時間", title: "完整日期時間戳記", sample: "2026-12-31 14:30", code: "yyyy-mm-dd hh:mm" },
  // 編碼文字
  { cat: "編碼文字", title: "科目/單據 6 位強制補零", sample: "123 → 000123", code: "000000" },
  { cat: "編碼文字", title: "發票編號自動前綴（INV-0001）", sample: "12 → INV-0012", code: '"INV-"0000' },
  { cat: "編碼文字", title: "文字自動加上冒號提示（@）", sample: "Total → Total:", code: '@":"' },
  { cat: "編碼文字", title: "隱藏儲存格顯示（保留值供公式計算）", sample: "（全部隱藏）", code: ";;;" },
  { cat: "編碼文字", title: "香港電話 8 位分隔格式", sample: "23456789 → 2345 6789", code: "0000 0000" },
];

function renderNumFmtList() {
  const nfEl = document.getElementById("num-fmt-list");
  if (!nfEl) return;
  const q = (document.getElementById("num-fmt-search")?.value || "").trim().toLowerCase();
  const list = NUM_FMT_RECIPES
    .map((r, idx) => ({ r, idx }))
    .filter(({ r }) => !q || r.title.toLowerCase().includes(q) || r.cat.toLowerCase().includes(q) || r.code.toLowerCase().includes(q) || (r.sample || "").toLowerCase().includes(q));
  if (!list.length) {
    nfEl.innerHTML = `<div class="empty-msg">搵唔到符合關鍵字嘅格式代碼。</div>`;
    return;
  }
  nfEl.innerHTML = list
    .map(
      ({ r, idx }) =>
        `<div style="background:#f8fafc;border:1px solid #e2e8f0;border-radius:8px;padding:6px 10px;display:flex;justify-content:space-between;align-items:center;gap:8px;">` +
        `<div style="min-width:0;">` +
        `<div style="display:flex;align-items:center;gap:6px;flex-wrap:wrap;"><span class="tag" style="font-size:10.5px;">${escapeHtml(r.cat)}</span><strong>${escapeHtml(r.title)}</strong></div>` +
        `<div style="margin-top:2px;"><code style="font-size:11.5px;color:#1e40af;">${escapeHtml(r.code)}</code> <span style="font-size:11px;color:#64748b;">例：${escapeHtml(r.sample || "")}</span></div>` +
        `</div>` +
        `<button type="button" class="btn btn-sm btn-ghost" style="padding:2px 7px;font-size:11px;flex-shrink:0;" onclick="copyText(NUM_FMT_RECIPES[${idx}].code,'已複製數字格式代碼！')">複製</button>` +
        `</div>`
    )
    .join("");
}

function convertSerialToDate() {
  const num = Number(document.getElementById("xl-serial-in")?.value);
  if (!num || num < 1) return;
  // Excel 1900 epoch (with Lotus 1-2-3 leap-year offset: 25569 = 1970-01-01)
  const ms = Math.round((num - 25569) * 86400 * 1000);
  const d = new Date(ms);
  const iso = d.toISOString().slice(0, 10);
  document.getElementById("xl-date-in").value = iso;
  document.getElementById("xl-date-status").textContent = `${num} = ${iso}（Windows 1900 日期系統）`;
}

function convertDateToSerial() {
  const iso = document.getElementById("xl-date-in")?.value;
  if (!iso) return;
  const [y, m, d] = iso.split("-").map(Number);
  const utc = Date.UTC(y, m - 1, d);
  const serial = Math.round(utc / 86400000 + 25569);
  document.getElementById("xl-serial-in").value = serial;
  document.getElementById("xl-date-status").textContent = `${iso} = ${serial}（Windows 1900 日期系統）`;
}

function sanitizeSheetNameTool() {
  const raw = document.getElementById("sh-clean-in")?.value || "";
  let cleaned = raw.replace(/[:\\/?*\[\]]/g, "_").replace(/\s+/g, " ").trim();
  const truncated = cleaned.length > 31;
  cleaned = cleaned.slice(0, 31).trim();
  document.getElementById("sh-clean-out").value = cleaned;
  document.getElementById("sh-clean-status").textContent =
    `長度：${cleaned.length} / 31 字元` + (truncated ? "（已自動截短至 Excel 上限）" : "（安全可用）");
}

function convertListText(mode) {
  const raw = document.getElementById("list-conv-in")?.value || "";
  const lines = raw.split(/\r?\n/).map((s) => s.trim()).filter(Boolean);
  if (!lines.length) return toast("請先貼入一欄清單文字");
  let out = "";
  if (mode === "comma") out = lines.join(", ");
  else if (mode === "sql") out = "IN (" + lines.map((s) => `'${s.replace(/'/g, "''")}'`).join(", ") + ")";
  else if (mode === "vba") out = "Array(" + lines.map((s) => `"${s.replace(/"/g, '""')}"`).join(", ") + ")";
  else if (mode === "dedup") out = Array.from(new Set(lines)).sort().join(", ");
  document.getElementById("list-conv-out").value = out;
  toast("已轉換清單！");
}

function renderExcelMiniTools() {
  renderNumFmtList();
  const cfEl = document.getElementById("cf-recipes-list");
  if (cfEl && !cfEl.dataset.ready) {
    cfEl.dataset.ready = "1";
    cfEl.innerHTML = CF_RECIPES.map(
      (r, idx) =>
        `<div style="background:#f8fafc;border:1px solid #e2e8f0;border-radius:8px;padding:7px 10px;">` +
        `<div style="display:flex;justify-content:space-between;align-items:center;gap:6px;">` +
        `<strong>${escapeHtml(r.title)}</strong>` +
        `<button type="button" class="btn btn-sm btn-ghost" style="padding:2px 7px;font-size:11px;" onclick="copyText(CF_RECIPES[${idx}].formula,'已複製條件格式公式！')">複製</button>` +
        `</div>` +
        `<div style="color:#64748b;font-size:11.5px;">${escapeHtml(r.apply)}</div>` +
        `<code style="font-size:11.5px;color:#1e40af;">${escapeHtml(r.formula)}</code>` +
        `</div>`
    ).join("");
  }
  const scEl = document.getElementById("excel-shortcuts-list");
  if (scEl && !scEl.dataset.ready) {
    scEl.dataset.ready = "1";
    scEl.innerHTML = EXCEL_SHORTCUTS.map(
      ([k, d]) =>
        `<div style="background:#f8fafc;border:1px solid #e2e8f0;border-radius:7px;padding:6px 8px;">` +
        `<code style="font-weight:700;color:#0f172a;background:#e2e8f0;padding:1px 5px;border-radius:4px;">${escapeHtml(k)}</code>` +
        `<div style="color:#475569;margin-top:2px;">${escapeHtml(d)}</div></div>`
    ).join("");
  }
}

// ---------- Word Tools ----------

let wordTools = null;
let wordToolLinks = { vba: [], py: [] };

async function loadWordTools() {
  const res = await fetch("/api/word-tools");
  if (res.status === 404) {
    // 頁面係新版，但 server 仲係更新前開嘅
    document.getElementById("word-fields").innerHTML =
      `<div class="empty-msg">程式已更新，但 server 未重開。請關閉黑色視窗，再開 start.bat，然後撳 Ctrl+F5。</div>`;
    return toast("請重開 start.bat，先可以載入 Word 小工具");
  }
  const get = (url) => fetch(url).then((r) => r.json());
  const [data, vba, py] = await Promise.all([res.json(), get("/api/vba?category=word"), get("/api/store?category=word")]);
  if (!data.ok) return;
  wordTools = data;
  wordToolLinks = { vba: vba.modules || [], py: py.tools || [] };
  renderWordTools();
}

function copyWordTool(list, idx, key, msg) {
  copyText(wordTools[list][idx][key], msg);
}

function renderWordTools() {
  if (!wordTools) return;
  const q = document.getElementById("word-tools-search").value.trim().toLowerCase();
  const fill = (id, items, html) => {
    const shown = items.map((x, idx) => ({ x, idx })).filter(({ x }) => !q || JSON.stringify(Object.values(x)).toLowerCase().includes(q));
    document.getElementById(id).innerHTML = shown.map(({ x, idx }) => html(x, idx)).join("") || `<div class="empty-msg">搵唔到符合嘅項目。</div>`;
  };
  const copyBtn = (list, idx, key, label, msg) =>
    `<button type="button" class="btn btn-sm btn-ghost" onclick="copyWordTool('${list}',${idx},'${key}','${msg}')">${label}</button>`;
  const note = (text) => (text ? `<div class="word-note">${escapeHtml(text)}</div>` : "");

  fill("word-fields", wordTools.fields, (f, i) => `
    <div class="word-item">
      <div class="word-item-head"><strong>${escapeHtml(f.title)}</strong>${copyBtn("fields", i, "code", "複製", "已複製功能變數代碼！")}</div>
      <code>${escapeHtml(f.code)}</code>${note(f.note)}
    </div>`);
  fill("word-replaces", wordTools.replaces, (r, i) => `
    <div class="word-item">
      <div class="word-item-head"><strong>${escapeHtml(r.title)}</strong><span>${copyBtn("replaces", i, "find", "複製尋找", "已複製「尋找目標」！")}${
        r.replace.trim() ? copyBtn("replaces", i, "replace", "複製取代", "已複製「取代為」！") : ""
      }</span></div>
      <div>尋找 <code>${escapeHtml(r.find.replace(/ /g, "␣"))}</code></div>
      <div>取代為 ${r.replace ? `<code>${escapeHtml(r.replace.replace(/ /g, "␣"))}</code>` : "（留空）"}</div>
      <div class="word-note">${escapeHtml(r.before)} → ${escapeHtml(r.after)}</div>${note(r.note)}
    </div>`);
  fill("word-functions", wordTools.functions, (f, i) => `
    <div class="word-item">
      <div class="word-item-head"><strong>${escapeHtml(f.title)}</strong>${copyBtn("functions", i, "code", "複製程式碼", "已複製 VBA 程式碼！")}</div>
      <div><span class="tag">${f.kind === "Sub" ? "巨集" : "函式"}</span> <code>${escapeHtml(f.name)}</code></div>${note(f.note)}
      <details><summary>睇程式碼</summary><pre class="code-preview">${escapeHtml(f.code)}</pre></details>
    </div>`);
  fill("word-shortcuts", wordTools.shortcuts, ([key, text]) => `
    <div class="word-item"><code>${escapeHtml(key)}</code><div class="word-note">${escapeHtml(text)}</div></div>`);

  const link = (icon, fn) => (t) => `<button type="button" class="pill" onclick="${fn}('${escapeHtml(t.id)}')">${icon} ${escapeHtml(t.title)}</button>`;
  fill("word-links-vba", wordToolLinks.vba, link("🧩", "openVbaModal"));
  fill("word-links-py", wordToolLinks.py, link("🐍", "openToolModal"));
  document.getElementById("btn-word-module").classList.toggle("hidden", !wordTools.module_id);
}

// ---------- PDF Tools ----------

const PDF_GROUPS = [
  ["📑 整理頁面", ["pdf_merge", "pdf_extract_pages", "pdf_rotate"]],
  ["🔄 轉換", ["images_to_pdf", "pdf_to_images", "pdf_to_excel"]],
  ["✉️ 寄出前處理", ["pdf_stamp", "pdf_password", "pdf_compress"]],
  ["🔍 檢查", ["pdf_compare", "pdf_info"]],
];
let pdfTools = [];

// ---------- PDF 預覽（用瀏覽器內置閱讀器） ----------

let _pdfFiles = [];
let _pdfDir = "";
let _pdfIdx = -1;

function pdfPreviewBtn(bucket, name, dir = "") {
  if (!/\.pdf$/i.test(name)) return "";
  return `<button type="button" class="icon-btn js-pdf-preview" data-bucket="${bucket}" data-name="${escapeHtml(name)}" data-dir="${escapeHtml(dir)}" title="預覽 PDF" aria-label="預覽 ${escapeHtml(name)}">👁</button>`;
}

const pdfUrl = (f, dir) =>
  `/api/files/preview/${f.bucket}/${f.name.split("/").map(encodeURIComponent).join("/")}${f.bucket === "custom" ? `?dir=${encodeURIComponent(dir)}` : ""}`;

function showPdf(f, dir = "") {
  _pdfIdx = _pdfFiles.findIndex((x) => x.bucket === f.bucket && x.name === f.name && dir === _pdfDir);
  const url = pdfUrl(f, dir);
  document.getElementById("mp-title").textContent = f.name;
  document.getElementById("mp-sub").textContent =
    { data_in: "輸入夾", data_out: "輸出夾" }[f.bucket] || dir;
  document.getElementById("mp-open").href = url;
  document.getElementById("mp-prev").disabled = _pdfIdx <= 0;
  document.getElementById("mp-next").disabled = _pdfIdx < 0 || _pdfIdx >= _pdfFiles.length - 1;
  // 換走成個 iframe，唔會將每份 PDF 加入瀏覽器「上一頁」紀錄
  const frame = document.createElement("iframe");
  frame.title = f.name;
  frame.src = url;
  document.getElementById("mp-frame").replaceChildren(frame);
  document.getElementById("modal-pdf").classList.remove("hidden");
}

function stepPdf(d) {
  const f = _pdfFiles[_pdfIdx + d];
  if (f) showPdf(f, _pdfDir);
}

function closePdf() {
  document.getElementById("mp-frame").replaceChildren(); // 放開檔案，方便之後覆寫或刪除
  closeModal("modal-pdf");
}

document.addEventListener("click", (e) => {
  const b = e.target.closest(".js-pdf-preview");
  if (b) showPdf({ bucket: b.dataset.bucket, name: b.dataset.name }, b.dataset.dir);
});

async function loadPdfFiles() {
  const el = document.getElementById("pdf-reader-list");
  const res = await fetch("/api/pdf-files", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ dir: _pdfDir }),
  });
  const data = await res.json();
  _pdfFiles = data.files || [];
  document.getElementById("pdf-reader-dir").textContent = _pdfDir || "輸入夾 + 輸出夾";
  document.getElementById("pdf-reader-reset").classList.toggle("hidden", !_pdfDir);
  el.innerHTML = _pdfFiles.length
    ? _pdfFiles
        .map(
          (f) =>
            `<button type="button" class="pdf-row js-pdf-preview" data-bucket="${f.bucket}" data-name="${escapeHtml(f.name)}" data-dir="${escapeHtml(_pdfDir)}">` +
            `<span class="pdf-row-name">📄 ${escapeHtml(f.name)}</span>` +
            `<span class="pdf-row-meta">${{ data_in: "輸入夾 · ", data_out: "輸出夾 · " }[f.bucket] || ""}${fmtSize(f.size)}</span></button>`
        )
        .join("") + (data.total > _pdfFiles.length ? `<div class="empty-msg">只顯示最新 ${_pdfFiles.length} 份，共 ${data.total} 份。</div>` : "")
    : `<div class="empty-msg">${escapeHtml(data.error || "呢度未有 PDF。可以上傳，或者揀另一個資料夾。")}</div>`;
}

async function uploadPdfToRead(fileList) {
  const picked = [...fileList].filter((f) => /\.pdf$/i.test(f.name));
  if (!picked.length) return toast("請揀 PDF 檔");
  const fd = new FormData();
  picked.forEach((f) => fd.append("files", f));
  const res = await fetch("/api/files/upload", { method: "POST", body: fd });
  const data = await res.json().catch(() => ({ error: "上傳失敗（上限 50 MB）" }));
  if (!data.ok) return toast(data.error || "上傳失敗");
  _pdfDir = "";
  await loadPdfFiles();
  showPdf({ bucket: "data_in", name: data.saved[0] });
}

async function pickPdfFolder() {
  toast("正在開啟資料夾選擇視窗（請留意工具列）…");
  const data = await (await fetch("/api/pick-folder", { method: "POST" })).json();
  if (data.cancelled) return;
  if (!data.ok) return toast(data.error || "無法選擇資料夾");
  _pdfDir = data.path;
  loadPdfFiles();
}

async function loadPdfTools() {
  loadPdfFiles();
  const data = await fetch("/api/store?category=all&q=pdf").then((r) => r.json());
  pdfTools = data.tools || [];
  renderPdfTools();
}

function renderPdfTools() {
  const q = document.getElementById("pdf-tools-search").value.trim().toLowerCase();
  const known = PDF_GROUPS.flatMap(([, names]) => names.map((n) => `tool_${n}`));
  const groups = PDF_GROUPS.map(([title, names]) => [title, names.map((n) => pdfTools.find((t) => t.id === `tool_${n}`)).filter(Boolean)]);
  groups.push(["🗂️ 其他 PDF 相關工具", pdfTools.filter((t) => !known.includes(t.id))]);
  document.getElementById("pdf-tools-groups").innerHTML = groups
    .map(([title, tools]) => [title, tools.filter((t) => !q || [t.title, t.description, ...(t.tags || [])].join(" ").toLowerCase().includes(q))])
    .filter(([, tools]) => tools.length)
    .map(([title, tools]) => `<h2 class="pdf-group-title">${title}</h2><div class="store-grid">${tools.map(storeCard).join("")}</div>`)
    .join("") || `<div class="empty-msg">搵唔到符合嘅工具。</div>`;
}

// ---------- Global Quick Search (Ctrl+K) ----------

let _gsResults = [];
let _gsActiveIdx = 0;

function openGlobalSearch() {
  const modal = document.getElementById("modal-global-search");
  if (!modal) return;
  modal.classList.remove("hidden");
  const inp = document.getElementById("gs-input");
  inp.value = "";
  _gsActiveIdx = 0;
  setTimeout(() => inp.focus(), 40);
  runGlobalSearch("");
}

async function runGlobalSearch(q) {
  const res = await fetch(`/api/global-search?q=${encodeURIComponent(q || "")}`);
  const data = await res.json();
  _gsResults = data.results || [];
  _gsActiveIdx = 0;
  renderGlobalSearchResults();
}

function renderGlobalSearchResults() {
  const el = document.getElementById("gs-results");
  if (!el) return;
  if (!_gsResults.length) {
    el.innerHTML = `<div class="empty-msg">搵唔到相關結果，試下其他中英文關鍵字。</div>`;
    return;
  }
  el.innerHTML = _gsResults
    .map((r, idx) => {
      const badgeColor =
        r.kind === "py" ? "background:#dbeafe;color:#1e40af;" :
        r.kind === "vba" ? "background:#d1fae5;color:#065f46;" :
        r.kind === "formula" ? "background:#fef3c7;color:#92400e;" :
        "background:#eef2ff;color:#3730a3;";
      return `
        <div class="history-item is-link" style="${idx === _gsActiveIdx ? "background:#eff6ff;border-color:#93c5fd;" : ""}" onclick="pickGlobalResult(${idx})">
          <span class="badge-ok" style="${badgeColor}">${escapeHtml(r.badge)}</span>
          <div class="history-main">
            <div class="history-name">${escapeHtml(r.title)} ${r.usage_count > 0 ? `<span style="color:#b45309;font-size:11px;">🔥${r.usage_count}</span>` : ""}</div>
            <div class="history-sub">${escapeHtml(r.sub)}</div>
          </div>
          <span style="color:#64748b;font-size:12px;">↵</span>
        </div>`;
    })
    .join("");
}

function pickGlobalResult(idx) {
  const r = _gsResults[idx];
  if (!r) return;
  closeModal("modal-global-search");
  if (r.kind === "py") {
    switchTab("store");
    openToolModal(r.id);
  } else if (r.kind === "vba") {
    switchTab("vba");
    openVbaModal(r.id);
  } else if (r.kind === "formula") {
    switchTab("formula");
    if (String(r.id).startsWith("=")) fillSampleFormula(r.id);
  } else if (r.kind === "prompt") {
    switchTab("suggest");
    document.querySelectorAll(".suggest-tabs .pill").forEach((p) => p.classList.toggle("active", p.dataset.sub === "prompts"));
    document.getElementById("sub-ideas").classList.remove("active");
    document.getElementById("sub-vba-ideas").classList.remove("active");
    document.getElementById("sub-prompts").classList.add("active");
    loadPrompts().then(() => {
      const pi = promptTemplates.findIndex((p) => p.id === r.id);
      if (pi >= 0) selectPrompt(pi);
    });
  }
}

// ---------- Combined PY + VBA Library & Pipeline Runner ----------

let _combinedKind = "all";
let _workflowsCache = [];
let _wfNewSteps = [];
let _allPyPicker = [];
let _allVbaPicker = [];

async function loadCombined() {
  const q = encodeURIComponent((document.getElementById("combined-search")?.value || "").trim());
  const sort = encodeURIComponent(document.getElementById("combined-sort")?.value || "default");
  const res = await fetch(`/api/combined?kind=${_combinedKind}&q=${q}&sort=${sort}`);
  const data = await res.json();
  const meta = document.getElementById("combined-meta");
  if (meta) meta.textContent = `總計 ${data.total} 個工具（Python ${data.py_total} + VBA ${data.vba_total}）· 顯示 ${data.items.length} 個`;
  const grid = document.getElementById("combined-grid");
  if (!grid) return;
  if (!data.items.length) {
    grid.innerHTML = `<div class="empty-msg" style="grid-column:1/-1;">搵唔到符合條件嘅工具。</div>`;
    return;
  }
  grid.innerHTML = data.items
    .map((it) => {
      const isPy = it.kind === "py";
      const badgeStyle = isPy ? "background:#dbeafe;color:#1e40af;" : "background:#d1fae5;color:#065f46;";
      const usageTag = it.usage_count > 0 ? `<span class="tag" style="background:#fef3c7;color:#92400e;">🔥 ${it.usage_count}</span>` : "";
      const actionBtn = isPy
        ? `<button class="btn btn-sm btn-success" onclick="openToolModal('${escapeHtml(it.id)}')">▶ 開啟 / 執行</button>`
        : `<button class="btn btn-sm btn-primary" onclick="openVbaModal('${escapeHtml(it.id)}')">👁 預覽 / 複製</button>`;
      return `
        <div class="tool-card">
          <div style="display:flex;justify-content:space-between;align-items:center;gap:6px;">
            <span class="badge-ok" style="${badgeStyle}">${isPy ? "🐍 Python" : "🧩 VBA"}</span>
            ${usageTag}
          </div>
          <h3 class="tool-title">${escapeHtml(it.title)}</h3>
          <p class="tool-desc">${escapeHtml(it.desc)}</p>
          <div class="history-sub">${escapeHtml(it.sub)}</div>
          <div class="tool-actions">${actionBtn}</div>
        </div>`;
    })
    .join("");
}

async function loadWorkflows() {
  const res = await fetch("/api/workflows");
  const data = await res.json();
  _workflowsCache = data.workflows || [];
  renderWorkflowCards("workflows-list", _workflowsCache, data.active_run, true);
}

function renderWorkflowCards(elId, list, activeRun, canDelete) {
  const el = document.getElementById(elId);
  if (!list.length) {
    el.innerHTML = `<div class="empty-msg">未有批次流程，撳右上角「+ 新增自訂流程」建立。</div>`;
    return;
  }
  el.innerHTML = list
    .map(
      (wf) => `
      <div class="wf-card">
        <div class="wf-card-head">
          <div style="flex:1;min-width:220px;">
            <strong style="font-size:15px;">${escapeHtml(wf.title)}</strong>
            <div class="editor-status">${escapeHtml(wf.desc || "")}</div>
          </div>
          <div class="btn-row">
            <button type="button" class="btn btn-sm btn-success" onclick="openWorkflow('${escapeHtml(wf.id)}')">▶ 開啟</button>
            ${canDelete ? `<button type="button" class="btn btn-sm btn-danger" onclick="deleteWorkflow('${escapeHtml(wf.id)}')">刪除</button>` : ""}
          </div>
        </div>
        <div class="wf-chain">${(wf.steps || [])
          .map((st, i) => `<span class="wf-chip ${st.kind === "vba" ? "vba" : ""} ${st.exists ? "" : "gone"}">${i + 1}. ${escapeHtml(st.label || st.title)}${st.kind === "vba" ? "（VBA）" : ""}${st.exists ? "" : "（搵唔到）"}</span>`)
          .join(`<span class="wf-arrow">→</span>`)}</div>
      </div>`
    )
    .join("");
  if (activeRun) el.insertAdjacentHTML("afterbegin", `<div class="check-box">⏳ 有流程執行緊。<button type="button" class="btn btn-sm btn-ghost" onclick="resumeWorkflow('${escapeHtml(activeRun)}')">睇進度</button></div>`);
}

// ---- 流程執行視窗
let _wfForm = null;
let _wfRunId = "";
const WF_STATUS = {
  pending: "等緊", running: "執行中", ok: "✓ 成功", error: "✕ 失敗", skipped: "略過", manual: "喺 Excel 做", blocked: "冇執行",
};

function describeRef(value) {
  const m = String(value || "").trim().match(/^\{\{\s*([^{}]+?)\s*\}\}$/);
  if (!m) return "";
  const one = (x) => {
    const [name, pattern] = x.trim().split(":");
    const step = name.match(/^step(\d+)$/);
    const input = _wfForm.inputs.find((i) => i.key === name);
    if (step) return `第 ${step[1]} 步嘅輸出${pattern ? `（${pattern}）` : ""}`;
    if (input) return `上面填嘅「${input.label.split("（")[0]}」`;
    return { prev: "上一步嘅輸出", data_out: "輸出夾", data_in: "輸入夾", project: "項目名稱" }[name] || x;
  };
  const [first, ...rest] = m[1].split("|").map(one);
  return `🔗 ${first}${rest.length ? `；略過嗰步就用${rest.join("，再用")}` : ""}`;
}

function wfParamHtml(step, p) {
  const id = `wfp-${step.no}-${p.name}`;
  const attrs = `id="${escapeHtml(id)}" class="input js-wf-param" data-step="${step.no}" data-name="${escapeHtml(p.name)}"`;
  const label = `${escapeHtml(p.label)}${p.required ? ` <span style="color:#dc2626;">*</span>` : ""}`;
  if (p.is_bool) {
    const on = ["1", "true", "yes", "y", "on"].includes(String(p.value).toLowerCase());
    return `<div class="form-group"><label><input type="checkbox" class="js-wf-param" data-step="${step.no}" data-name="${escapeHtml(p.name)}" ${on ? "checked" : ""} /> ${label}</label></div>`;
  }
  const earlier = _wfForm.steps.filter((s) => s.no < step.no && s.kind === "py");
  const link = p.file && earlier.length
    ? `<select class="input" aria-label="用之前步驟嘅輸出" onchange="linkWorkflowParam(this)"><option value="">🔗 用步驟輸出…</option>${earlier.map((s) => `<option value="{{step${s.no}}}">第 ${s.no} 步嘅輸出</option>`).join("")}</select>`
    : "";
  return (
    `<div class="form-group"><label for="${escapeHtml(id)}">${label}</label><div class="wfr-field">` +
    `<input type="${p.secret ? "password" : "text"}" autocomplete="${p.secret ? "new-password" : "off"}" ${attrs} ${p.file ? `list="${p.name === "folder" ? "wfr-folders" : "wfr-files"}"` : ""} value="${escapeHtml(p.value)}" oninput="showWorkflowRef(this)" />${link}</div>` +
    `<div class="wfr-ref">${escapeHtml(describeRef(p.value))}</div></div>`
  );
}

function showWorkflowRef(input) {
  input.closest(".form-group").querySelector(".wfr-ref").textContent = describeRef(input.value);
}

function linkWorkflowParam(sel) {
  if (!sel.value) return;
  const input = sel.closest(".wfr-field").querySelector("input");
  input.value = sel.value;
  sel.value = "";
  showWorkflowRef(input);
}

async function openWorkflow(id) {
  const res = await fetch(`/api/workflows/${encodeURIComponent(id)}/form`);
  const f = await res.json();
  if (!f.ok) return toast(f.error || "開唔到流程");
  _wfForm = f;
  _wfRunId = "";
  document.getElementById("wfr-title").textContent = f.title;
  document.getElementById("wfr-sub").textContent = `項目：${f.project}`;
  document.getElementById("wfr-desc").textContent = f.desc;
  document.getElementById("wfr-message").innerHTML = "";
  document.getElementById("wfr-stop-on-error").checked = f.stop_on_error;
  fillWorkflowFiles(f.files, f.folders);
  document.getElementById("wfr-inputs").innerHTML = f.inputs
    .map(
      (i) => `<div class="form-group"><label for="wfi-${i.key}">${escapeHtml(i.label)}${i.required ? ` <span style="color:#dc2626;">*</span>` : ""}</label>
        <input type="text" id="wfi-${i.key}" class="input js-wf-input" data-key="${i.key}" autocomplete="off" ${i.type === "text" ? "" : `list="${i.type === "folder" ? "wfr-folders" : "wfr-files"}"`} value="${escapeHtml(i.value)}" placeholder="${i.type === "text" ? "" : i.type === "folder" ? "輸入夾入面嘅資料夾名" : "輸入夾入面嘅檔名"}" /></div>`
    )
    .join("");
  document.getElementById("wfr-steps").innerHTML = f.steps
    .map((s) => {
      const isRef = (p) => /^\{\{/.test(String(p.value));
      const main = s.params.filter((p) => p.required || (p.file && !isRef(p)) || p.secret);
      const more = s.params.filter((p) => !main.includes(p) && p.name !== "out");
      const needs = main.some((p) => p.required && !p.value);
      const body = s.kind === "vba"
        ? `<p class="tool-desc">呢步係 VBA，要自己喺 Excel 執行。${s.resolved_id ? `<button type="button" class="btn btn-sm btn-ghost" onclick="openVbaModal('${escapeHtml(s.resolved_id)}')">預覽 / 複製 VBA</button>` : ""}</p>`
        : main.map((p) => wfParamHtml(s, p)).join("") +
          (more.length ? `<details><summary style="cursor:pointer;font-size:12.5px;color:#475569;">更多設定（${more.length}）</summary>${more.map((p) => wfParamHtml(s, p)).join("")}</details>` : "");
      return `
        <details class="wfr-step" id="wfr-step-${s.no}" ${needs ? "open" : ""}>
          <summary>
            ${s.kind === "py" ? `<input type="checkbox" class="js-wf-enabled" data-step="${s.no}" aria-label="執行第 ${s.no} 步" ${s.enabled ? "checked" : ""} onclick="event.stopPropagation()" />` : `<span style="width:13px;"></span>`}
            <span class="wfr-name">${s.no}. ${escapeHtml(s.title)}</span>
            <span class="wfr-status ${s.kind === "vba" ? "manual" : ""}" id="wfr-status-${s.no}">${s.kind === "vba" ? WF_STATUS.manual : s.optional ? "冇填檔案就略過" : "未執行"}</span>
          </summary>
          <div class="wfr-body">${body}
            <pre class="console-out hidden" id="wfr-out-${s.no}"></pre>
          </div>
        </details>
        <div class="wfr-note hidden" id="wfr-note-${s.no}"></div>`;
    })
    .join("");
  setWorkflowRunning(false);
  document.getElementById("modal-wf-run").classList.remove("hidden");
}

function fillWorkflowFiles(files, folders) {
  const opts = (list) => list.map((n) => `<option value="${escapeHtml(n)}"></option>`).join("");
  document.getElementById("wfr-files").innerHTML = opts(files);
  document.getElementById("wfr-folders").innerHTML = opts(folders);
}

async function uploadWorkflowFiles(list) {
  if (!(await uploadToInput(list))) return;
  const f = await (await fetch(`/api/workflows/${encodeURIComponent(_wfForm.id)}/form`)).json();
  if (f.ok) fillWorkflowFiles(f.files, f.folders);
}

async function uploadToInput(list) {
  if (!list || !list.length) return false;
  const fd = new FormData();
  for (const f of list) fd.append("files", f);
  const data = await (await fetch("/api/files/upload", { method: "POST", body: fd })).json();
  toast(data.ok ? `已放入輸入夾：${data.saved.join("、")}` : data.error || "上傳失敗");
  return !!data.ok;
}

function setWorkflowRunning(on) {
  const run = document.getElementById("wfr-run");
  run.disabled = on;
  run.textContent = on ? "⏳ 執行中…" : "▶ 檢查並執行";
  document.getElementById("wfr-cancel").classList.toggle("hidden", !on);
}

async function startWorkflow(force) {
  const steps = {};
  document.querySelectorAll(".js-wf-enabled").forEach((c) => (steps[c.dataset.step] = { enabled: c.checked, params: {} }));
  document.querySelectorAll(".js-wf-param").forEach((el) => {
    const s = steps[el.dataset.step];
    if (s) s.params[el.dataset.name] = el.type === "checkbox" ? (el.checked ? "1" : "") : el.value;
  });
  const inputs = {};
  document.querySelectorAll(".js-wf-input").forEach((el) => (inputs[el.dataset.key] = el.value));
  const msg = document.getElementById("wfr-message");
  msg.innerHTML = "";
  setWorkflowRunning(true);
  let r;
  try {
    const res = await fetch(`/api/workflows/${encodeURIComponent(_wfForm.id)}/run`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ inputs, steps, stop_on_error: document.getElementById("wfr-stop-on-error").checked, force }),
    });
    r = await res.json();
  } catch {
    r = { error: "連接中斷，請檢查 start.bat 嘅黑色視窗係咪仲開緊。" };
  }
  if (!r.ok) {
    setWorkflowRunning(false);
    msg.innerHTML = r.problems
      ? `<div class="check-box bad"><strong>未開始執行，請先處理以下問題</strong>${r.problems.map((p) => `<div class="check-row">❌ <strong>${escapeHtml(p.where)}</strong>：${escapeHtml(p.message)}</div>`).join("")}
         <div class="btn-row" style="margin-top:8px;"><button type="button" class="btn btn-sm btn-ghost" onclick="startWorkflow(true)">照樣執行</button></div></div>`
      : `<div class="check-box bad">❌ ${escapeHtml(r.error || "執行唔到")}</div>`;
    msg.scrollIntoView({ block: "nearest" });
    return;
  }
  followWorkflow(r.run.id);
}

async function resumeWorkflow(runId) {
  const r = await (await fetch(`/api/workflow-runs/${runId}`)).json();
  if (!r.ok) return toast(r.error);
  await openWorkflow(r.run.workflow);
  setWorkflowRunning(true);
  followWorkflow(runId);
}

async function followWorkflow(runId) {
  _wfRunId = runId;
  while (_wfRunId === runId) {
    const res = await nativeFetch(`/api/workflow-runs/${runId}`).catch(() => null);
    const r = res ? await res.json().catch(() => null) : null;
    if (_wfRunId !== runId) return;
    if (!r || !r.ok) {
      setWorkflowRunning(false);
      document.getElementById("wfr-message").innerHTML = `<div class="check-box bad">❌ ${escapeHtml((r && r.error) || "連接中斷，請檢查 start.bat 嘅黑色視窗。")}</div>`;
      return;
    }
    r.run.steps.forEach(renderWorkflowStep);
    if (r.run.status !== "running") {
      setWorkflowRunning(false);
      const good = r.run.status === "done";
      document.getElementById("wfr-message").innerHTML = `<div class="check-box ${good ? "good" : "bad"}">${good ? "✅ 流程完成" : r.run.status === "cancelled" ? "■ 流程已停止" : "❌ 流程有步驟失敗"}：${escapeHtml(r.run.message)}</div>`;
      document.getElementById("wfr-message").scrollIntoView({ block: "nearest" });
      toast(`${r.run.title}：${r.run.message}`);
      loadOverview();
      if (document.getElementById("tab-uat").classList.contains("active")) loadUatStatus();
      return;
    }
    await new Promise((ok) => setTimeout(ok, 700));
  }
}

function renderWorkflowStep(s) {
  const status = document.getElementById(`wfr-status-${s.no}`);
  if (!status) return;
  status.className = `wfr-status ${s.status}`;
  status.textContent = WF_STATUS[s.status] + (s.duration ? ` · ${Math.round(s.duration * 10) / 10}s` : "");
  const last = s.stdout.trim().split("\n").filter((x) => x.trim())[0] || "";
  const links = s.outputs
    .map((f) => `<a class="out-chip" href="/api/files/download/data_out/${encodeURIComponent(f)}" target="_blank">⬇ ${escapeHtml(f)}</a>${pdfPreviewBtn("data_out", f)}`)
    .join("");
  const note = document.getElementById(`wfr-note-${s.no}`);
  note.innerHTML =
    [s.note, s.status === "ok" || s.status === "error" ? last : ""].filter(Boolean).map((x) => `<div>${escapeHtml(x)}</div>`).join("") +
    (links ? `<div class="new-outputs">${links}</div>` : "");
  note.classList.toggle("hidden", !note.innerHTML);
  const out = document.getElementById(`wfr-out-${s.no}`);
  if (s.stdout) {
    scrollIfAtBottom(out, () => (out.textContent = `▶ ${s.command}\n${s.stdout}`));
    out.classList.toggle("is-error", s.status === "error");
    out.classList.remove("hidden");
  }
  if (s.status === "error" && !status.dataset.opened) {
    status.dataset.opened = "1";
    document.getElementById(`wfr-step-${s.no}`).open = true;
  }
}

async function cancelWorkflow() {
  if (!_wfRunId) return;
  await fetch(`/api/workflow-runs/${_wfRunId}/cancel`, { method: "POST" });
  toast("做完目前呢步就會停");
}

async function openNewWorkflowModal() {
  _wfNewSteps = [];
  document.getElementById("wf-new-title").value = "";
  document.getElementById("wf-new-desc").value = "";
  const [pyRes, vbaRes] = await Promise.all([fetch("/api/store"), fetch("/api/vba")]);
  _allPyPicker = (await pyRes.json()).tools || [];
  _allVbaPicker = (await vbaRes.json()).modules || [];
  refreshWorkflowToolPicker();
  renderNewWorkflowSteps();
  document.getElementById("modal-new-workflow").classList.remove("hidden");
}

function refreshWorkflowToolPicker() {
  const kind = document.getElementById("wf-pick-kind").value;
  const sel = document.getElementById("wf-pick-tool");
  const list = kind === "vba" ? _allVbaPicker : _allPyPicker;
  sel.innerHTML = list
    .map((x) => `<option value="${escapeHtml(x.id)}">${escapeHtml(x.title)} (${escapeHtml(kind === "vba" ? x.filename : (x.path || "").split("/").pop())})</option>`)
    .join("");
}

function addStepToNewWorkflow() {
  const kind = document.getElementById("wf-pick-kind").value;
  const id = document.getElementById("wf-pick-tool").value;
  const list = kind === "vba" ? _allVbaPicker : _allPyPicker;
  const hit = list.find((x) => x.id === id);
  if (!hit) return;
  _wfNewSteps.push({
    kind,
    id: hit.id,
    filename: kind === "vba" ? hit.filename : (hit.path || "").split("/").pop(),
    label: hit.title,
  });
  renderNewWorkflowSteps();
}

function renderNewWorkflowSteps() {
  const el = document.getElementById("wf-new-steps");
  if (!_wfNewSteps.length) {
    el.innerHTML = `<div class="empty-msg" style="padding:8px;">尚未加入任何步驟。</div>`;
    return;
  }
  el.innerHTML = _wfNewSteps
    .map(
      (st, i) => `
      <div class="history-item">
        <strong>${i + 1}.</strong>
        <span class="badge-ok" style="${st.kind === "py" ? "background:#dbeafe;color:#1e40af;" : "background:#d1fae5;color:#065f46;"}">${st.kind.toUpperCase()}</span>
        <div class="history-main">${escapeHtml(st.label)}</div>
        <button type="button" class="icon-btn" onclick="_wfNewSteps.splice(${i},1);renderNewWorkflowSteps();">✕</button>
      </div>`
    )
    .join("");
}

async function saveNewWorkflow() {
  const title = document.getElementById("wf-new-title").value.trim();
  const desc = document.getElementById("wf-new-desc").value.trim();
  if (!title || !_wfNewSteps.length) return toast("請填流程名稱並加入至少一個步驟");
  const res = await fetch("/api/workflows", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ title, desc, steps: _wfNewSteps }),
  });
  const data = await res.json();
  if (!data.ok) return toast(data.error || "儲存失敗");
  closeModal("modal-new-workflow");
  toast("已儲存自訂流程！");
  loadWorkflows();
}

async function deleteWorkflow(wfId) {
  if (!confirm("確定刪除此流程？")) return;
  await fetch(`/api/workflows/${encodeURIComponent(wfId)}`, { method: "DELETE" });
  loadWorkflows();
}

// ---------- 項目 / 期間 ----------

let _projects = { active: "default", projects: [], types: [] };

function activeProjectName() {
  const p = _projects.projects.find((x) => x.id === _projects.active);
  return p ? p.name : "預設";
}

function applyProjects(data) {
  if (!data || !data.ok) return;
  _projects = data;
  const warn = document.getElementById("project-warning");
  warn.textContent = data.warning ? `⚠ 項目清單讀唔到，暫時用「預設」資料夾。${data.warning}` : "";
  warn.classList.toggle("hidden", !data.warning);
  const icon = (t) => (data.types.find((x) => x.id === t) || { label: "📁" }).label.split(" ")[0];
  document.getElementById("project-select").innerHTML = data.projects
    .map((p) => `<option value="${escapeHtml(p.id)}" ${p.id === data.active ? "selected" : ""}>${icon(p.type)} ${escapeHtml(p.name)}</option>`)
    .join("");
  document.getElementById("project-type").innerHTML = data.types.map((t) => `<option value="${t.id}">${escapeHtml(t.label)}</option>`).join("");
  document.getElementById("project-list").innerHTML =
    data.projects
      .filter((p) => p.id !== "default")
      .map(
        (p) => `<div class="file-item ${p.id === data.active ? "active" : ""}"><span class="file-name">${icon(p.type)} ${escapeHtml(p.name)}</span>
          <span class="file-size">${escapeHtml(p.created || "")}</span>
          <button type="button" class="btn btn-sm btn-ghost" data-id="${escapeHtml(p.id)}" onclick="removeProject(this.dataset.id)">移除</button></div>`
      )
      .join("") || `<div class="empty-msg">未有項目，喺上面開第一個。</div>`;
}

async function loadProjects() {
  const res = await fetch("/api/projects");
  applyProjects(await res.json());
}

async function projectAction(url, body) {
  const res = await fetch(url, { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify(body) });
  const data = await res.json();
  if (!data.ok) {
    toast(data.error || "操作失敗");
    applyProjects(_projects); // 下拉選單還原做原本項目
    return null;
  }
  applyProjects(data);
  // 轉咗資料夾，之前揀嘅自選資料夾同畫面上嘅檔案都唔再適用
  _customDataInDir = "";
  closeModal("modal-wf-run");
  _wfRunId = "";
  const tab = document.querySelector(".nav-btn.active");
  switchTab(tab ? tab.dataset.tab : "overview");
  return data;
}

async function switchProject(id) {
  if (await projectAction("/api/projects/active", { id })) toast(`已轉到：${activeProjectName()}`);
}

function openProjectModal() {
  loadProjects();
  document.getElementById("modal-project").classList.remove("hidden");
  document.getElementById("project-name").focus();
}

async function createProject() {
  const el = document.getElementById("project-name");
  const type = document.getElementById("project-type").value;
  const data = await projectAction("/api/projects", { name: el.value, type });
  if (!data) return;
  el.value = "";
  closeModal("modal-project");
  toast(data.created.reused ? `已接返「${data.created.name}」之前保留嘅檔案` : `已建立並轉到：${data.created.name}`);
  if (type === "uat") switchTab("uat");
}

async function removeProject(id) {
  const p = _projects.projects.find((x) => x.id === id);
  if (!confirm(`由清單移除「${p.name}」？\n檔案唔會刪除，日後開同一個名就會接返。`)) return;
  const data = await projectAction("/api/projects/remove", { id });
  if (data) toast(`已移除；檔案仲喺 ${data.kept_folder}`);
}

// ---------- UAT Toolbox ----------

let _uatBox = null;
let _uatStage = "";
let _uatKind = "all";

async function loadUatTab() {
  loadUatStatus();
  fetch("/api/workflows?group=uat").then((r) => r.json()).then((d) => renderWorkflowCards("uat-workflows", d.workflows || [], d.active_run, false));
  const box = await (await fetch("/api/uat/toolbox")).json();
  if (!box.ok) return;
  _uatBox = box;
  _uatStage = _uatStage || box.stages[0].id;
  document.getElementById("badge-uat").textContent = box.items.length;
  renderUatTools();
}

function setUatKind(kind) {
  _uatKind = kind;
  document.querySelectorAll("#uat-kind-pills .pill").forEach((p) => p.classList.toggle("active", p.dataset.k === kind));
  renderUatTools();
}

function setUatStage(i) {
  _uatStage = _uatBox.stages[i].id;
  document.getElementById("uat-search").value = "";
  renderUatTools();
}

function renderUatTools() {
  if (!_uatBox) return;
  const words = document.getElementById("uat-search").value.trim().toLowerCase().split(/\s+/).filter(Boolean);
  document.getElementById("uat-stages").innerHTML = _uatBox.stages
    .map((s, i) => `<button type="button" class="uat-stage ${!words.length && s.id === _uatStage ? "active" : ""}" onclick="setUatStage(${i})">${s.icon} ${i < 8 ? i + 1 + ". " : ""}${escapeHtml(s.id)}<small>Python ${s.py} · VBA ${s.vba}</small></button>`)
    .join("");
  // 有搜尋字就搵晒 8 個階段
  const items = _uatBox.items.filter(
    (x) =>
      (_uatKind === "all" || x.kind === _uatKind) &&
      (words.length ? words.every((w) => `${x.title} ${x.desc} ${x.stage}`.toLowerCase().includes(w)) : x.stage === _uatStage)
  );
  document.getElementById("uat-tools-meta").textContent = `顯示 ${items.length} / ${_uatBox.items.length} 個`;
  document.getElementById("uat-grid").innerHTML =
    items
      .map((x) => {
        const py = x.kind === "py";
        return `<div class="tool-card">
          <div class="tool-cat">${py ? "🐍 Python" : "🧩 VBA"}${words.length ? ` · ${escapeHtml(x.stage)}` : ""}</div>
          <h3 class="tool-title">${escapeHtml(x.title)}</h3>
          <p class="tool-desc">${escapeHtml(x.desc)}</p>
          <div class="tool-actions"><button class="btn btn-sm ${py ? "btn-success" : "btn-primary"}" onclick="${py ? "openToolModal" : "openVbaModal"}('${escapeHtml(x.id)}')">${py ? "▶ 開啟 / 執行" : "👁 預覽 / 複製"}</button></div>
        </div>`;
      })
      .join("") || `<div class="empty-msg" style="grid-column:1/-1;">搵唔到符合條件嘅 UAT 工具。</div>`;
}

function toggleUatConfig(show) {
  document.getElementById("uat-config").classList.toggle("hidden", show === undefined ? undefined : !show);
}

function uatConfigValues() {
  const get = (id) => document.getElementById(id).value.trim();
  return {
    cases: get("uat-cases"), defects: get("uat-defects"), evidence: get("uat-evidence"), map: get("uat-map"),
    round: document.getElementById("uat-round")?.value || "",
  };
}

async function uploadUatFiles(list) {
  if (!(await uploadToInput(list))) return;
  const d = await (await fetch("/api/uat/status")).json();
  fillUatFiles(d);
}

function fillUatFiles(d) {
  const opts = (names) => names.map((n) => `<option value="${escapeHtml(n)}"></option>`).join("");
  document.getElementById("uat-files").innerHTML = opts(d.files) + d.outputs.map((n) => `<option value="${escapeHtml(n)}">輸出夾</option>`).join("");
  document.getElementById("uat-folders").innerHTML = opts(d.folders);
}

async function saveUatConfig() {
  await loadUatStatus(uatConfigValues());
}

async function loadUatStatus(config) {
  const el = document.getElementById("uat-status");
  const res = await fetch("/api/uat/status", config ? { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify(config) } : {});
  const d = await res.json();
  if (!d.ok) return;
  document.getElementById("uat-project").textContent = d.project;
  document.getElementById("uat-hint").innerHTML = _projects.active === "default"
    ? `<div class="check-box">而家用緊共用資料夾。建議為每個 UAT 開一個項目，檔案同進度就唔會混埋。<button type="button" class="btn btn-sm btn-primary" onclick="openProjectModal(); document.getElementById('project-type').value='uat';">＋ 開 UAT 項目</button></div>` : "";
  const c = d.config || {};
  for (const k of ["cases", "defects", "evidence", "map"]) document.getElementById(`uat-${k}`).value = c[k] || "";
  fillUatFiles(d);
  const s = d.status;
  toggleUatConfig(!(s.cases || s.defects) || s.errors.length > 0);
  el.innerHTML = uatStatusHtml(s, c);
}

function uatStatusHtml(s, c) {
  const errors = s.errors.length ? `<div class="check-box bad">${s.errors.map((e) => `<div class="check-row">❌ ${escapeHtml(e)}</div>`).join("")}</div>` : "";
  if (!s.cases && !s.defects) return errors || `<div class="empty-msg">填好執行表同缺陷清單，就會喺度顯示通過率、未關閉缺陷同欠缺證據。</div>`;
  const pct = (v) => (v === null || v === undefined ? "—" : `${v}%`);
  const kpi = (label, value, sub, bad) => `<div class="kpi"><div class="stat-label">${label}</div><div class="kpi-value ${bad ? "bad" : ""}">${value}</div><div class="kpi-sub">${sub}</div></div>`;
  const cards = [];
  if (s.cases) {
    const n = s.cases.counts;
    cards.push(kpi("執行率", pct(s.cases.exec_rate), `${s.cases.executed} / ${s.cases.total} 個個案`));
    cards.push(kpi("通過率（已執行）", pct(s.cases.pass_rate), `通過 ${n["通過"]} · 失敗 ${n["失敗"]} · 阻塞 ${n["阻塞"]}`));
  }
  if (s.defects) {
    const v = s.defects.severity;
    cards.push(kpi("未關閉缺陷", s.defects.open, `Critical ${v.Critical} · High ${v.High} · Medium ${v.Medium} · Low ${v.Low}${v["未分級"] ? ` · 未分級 ${v["未分級"]}` : ""}`, v.Critical + v.High > 0));
  }
  if (s.evidence) cards.push(kpi("欠缺證據", s.evidence.missing, `${s.evidence.needed} 個已通過 / 失敗個案要有證據`, s.evidence.missing > 0));
  const round = s.rounds.length
    ? `<div class="cat-row"><label for="uat-round">輪次</label><select id="uat-round" class="input" onchange="saveUatConfig()"><option value="">每個個案最新一輪</option>${s.rounds.map((r) => `<option value="${escapeHtml(r)}" ${r === c.round ? "selected" : ""}>${escapeHtml(r)}</option>`).join("")}</select></div>` : "";
  const table = (heads, rows) => `<div class="spec-scroll uat-list"><table class="spec-table"><thead><tr>${heads.map((h) => `<th>${h}</th>`).join("")}</tr></thead><tbody>${rows}</tbody></table></div>`;
  const td = (v, num) => `<td${num ? ` class="num"` : ""}>${escapeHtml(v)}</td>`;
  const parts = [];
  if (s.cases && s.cases.modules.length)
    parts.push(`<div><h3>各模組進度</h3>${table(["模組", "個案", "通過", "失敗", "阻塞", "未執行", "通過率"], s.cases.modules.map((m) => `<tr>${td(m.module)}${[m.total, m["通過"], m["失敗"], m["阻塞"], m["未執行"], pct(m.pass_rate)].map((x) => td(x, true)).join("")}</tr>`).join(""))}</div>`);
  if (s.cases && s.cases.attention.length)
    parts.push(`<div><h3>失敗 / 阻塞個案（${s.cases.attention_total}）</h3>${table(["個案", "標題", "模組", "測試員", "結果"], s.cases.attention.map((a) => `<tr>${["Case ID", "Title", "Module", "Tester", "v"].map((k) => td(a[k])).join("")}</tr>`).join(""))}</div>`);
  if (s.defects && s.defects.attention.length)
    parts.push(`<div><h3>未關閉缺陷（${s.defects.open}）</h3>${table(["缺陷", "標題", "嚴重程度", "狀態", "負責人"], s.defects.attention.map((a) => `<tr>${["Defect ID", "Title", "s", "Status", "Owner"].map((k) => td(a[k])).join("")}</tr>`).join(""))}</div>`);
  if (s.evidence && s.evidence.missing)
    parts.push(`<div><h3>欠缺證據（${s.evidence.missing}）</h3><p class="tool-desc">${s.evidence.list.map(escapeHtml).join("、")}${s.evidence.missing > s.evidence.list.length ? "…" : ""}</p></div>`);
  return `${errors}${round}<div class="kpi-grid">${cards.join("")}</div><div class="uat-cols">${parts.join("")}</div>`;
}

// ---------- Wire up Events ----------

document.addEventListener("DOMContentLoaded", () => {
  // Nav
  document.querySelectorAll(".nav-btn").forEach((btn) => {
    btn.addEventListener("click", () => switchTab(btn.dataset.tab));
  });

  // Topbar quick draft, pip & batch import modals
  document.getElementById("btn-quick-draft").addEventListener("click", () => {
    switchTab("workspace");
    newDraftTemplate();
  });
  document.getElementById("btn-open-batch").addEventListener("click", () => {
    document.getElementById("modal-batch").classList.remove("hidden");
  });
  document.getElementById("btn-batch-parse").addEventListener("click", parseBatchImport);
  document.getElementById("btn-batch-commit").addEventListener("click", commitBatchImport);
  document.getElementById("btn-batch-clear").addEventListener("click", () => {
    document.getElementById("batch-text").value = "";
    document.getElementById("batch-files").value = "";
    document.getElementById("batch-preview").innerHTML = "";
    document.getElementById("batch-status").textContent = "";
    document.getElementById("btn-batch-commit").classList.add("hidden");
    batchItems = [];
  });
  document.getElementById("btn-open-pip").addEventListener("click", () => {
    document.getElementById("modal-pip").classList.remove("hidden");
  });
  document.getElementById("btn-pip-install").addEventListener("click", () => {
    installPipPackage(document.getElementById("pip-pkg-input").value);
  });
  document.getElementById("btn-scan-store-pip").addEventListener("click", scanStoreMissingPackages);
  document.getElementById("btn-install-all-missing-pip").addEventListener("click", () => {
    installBatchPip(_lastMissingStorePkgs);
  });

  // Handoff copy
  document.getElementById("btn-copy-handoff").addEventListener("click", async () => {
    const res = await fetch("/api/handoff");
    const data = await res.json();
    copyText(data.markdown, "已複製 AI 交接摘要，可直接貼俾 Claude / Antigravity！");
  });

  // Store filter
  document.getElementById("store-search").addEventListener("input", () => loadStore());
  document.querySelectorAll("#store-category-pills .pill").forEach((pill) => {
    pill.addEventListener("click", () => {
      currentCategory = pill.dataset.cat;
      document.querySelectorAll("#store-category-pills .pill").forEach((p) => p.classList.toggle("active", p === pill));
      loadStore();
    });
  });

  // Tool modal buttons
  document.getElementById("mt-run-btn").addEventListener("click", () => runCurrentTool());
  document.getElementById("mt-doc-btn").addEventListener("click", analyzeCurrentTool);
  document.getElementById("mt-edit-btn").addEventListener("click", () => currentTool && sendToolToDraft(currentTool.id));
  document.getElementById("mt-toggle-code-btn").addEventListener("click", () => {
    document.getElementById("mt-code").classList.toggle("hidden");
  });
  document.getElementById("mt-delete-btn").addEventListener("click", deleteCurrentTool);

  // Doc generator buttons
  document.getElementById("btn-gen-store-docs").addEventListener("click", generateStoreDocs);
  document.getElementById("btn-analyze-draft").addEventListener("click", analyzeCurrentDraft);
  document.getElementById("btn-copy-md").addEventListener("click", () => {
    copyText(document.getElementById("md-content").value, "已複製中文 Markdown！");
  });

  // Workspace buttons
  document.getElementById("btn-new-draft").addEventListener("click", newDraftTemplate);
  document.getElementById("btn-auto-rename").addEventListener("click", autoRenameDraft);
  document.getElementById("btn-save-draft").addEventListener("click", () => saveDraft(false));
  document.getElementById("btn-check-syntax").addEventListener("click", checkDraftSyntax);
  document.getElementById("btn-run-draft").addEventListener("click", runDraft);
  document.getElementById("btn-delete-draft").addEventListener("click", deleteDraft);
  document.getElementById("btn-open-promote").addEventListener("click", openPromoteModal);
  document.getElementById("btn-pr-auto-fill").addEventListener("click", autoFillPromoteModal);
  document.getElementById("btn-confirm-promote").addEventListener("click", confirmPromote);
  document.getElementById("file-upload").addEventListener("change", (e) => {
    uploadFiles(e.target.files);
    e.target.value = "";
  });

  // Editor keyboard helpers (Ctrl+S save, Tab indent)
  const editor = document.getElementById("draft-editor");
  editor.addEventListener("keydown", (e) => {
    if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "s") {
      e.preventDefault();
      saveDraft(false);
    }
    if (e.key === "Tab") {
      e.preventDefault();
      const start = editor.selectionStart;
      const end = editor.selectionEnd;
      editor.value = editor.value.substring(0, start) + "    " + editor.value.substring(end);
      editor.selectionStart = editor.selectionEnd = start + 4;
    }
  });

  // Suggest sub-tabs
  document.querySelectorAll(".suggest-tabs .pill").forEach((pill) => {
    pill.addEventListener("click", () => {
      const sub = pill.dataset.sub;
      document.querySelectorAll(".suggest-tabs .pill").forEach((p) => p.classList.toggle("active", p === pill));
      document.getElementById("sub-ideas").classList.toggle("active", sub === "ideas");
      document.getElementById("sub-vba-ideas").classList.toggle("active", sub === "vba-ideas");
      document.getElementById("sub-prompts").classList.toggle("active", sub === "prompts");
    });
  });

  document.getElementById("word-tools-search").addEventListener("input", renderWordTools);
  // ?. ：server 未重開時頁面仲係舊版，未有呢個搜尋框
  document.getElementById("pdf-tools-search")?.addEventListener("input", renderPdfTools);
  document.getElementById("btn-word-module").addEventListener("click", () => openVbaModal(wordTools.module_id));

  // VBA store filter & modal
  document.getElementById("vba-search").addEventListener("input", () => loadVbaStore());
  loadVbaCats();
  document.getElementById("vba-category-pills").addEventListener("click", (e) => {
    const pill = e.target.closest("[data-vcat]");
    if (!pill) return;
    currentVbaCategory = pill.dataset.vcat;
    document.querySelectorAll("#vba-category-pills [data-vcat]").forEach((p) => p.classList.toggle("active", p === pill));
    loadVbaStore();
  });
  document.getElementById("btn-vba-index-md").addEventListener("click", async () => {
    const res = await fetch("/api/vba/index-md");
    const data = await res.json();
    if (data.ok) showMarkdownModal("📝 VBA 模組庫索引（Markdown）", "來源：vba_store/store/", data.markdown);
  });
  document.getElementById("mv-copy-btn").addEventListener("click", () => {
    if (currentVbaModule) {
      copyText(currentVbaModule.code, "已複製 VBA 程式碼！");
      fetch("/api/usage/bump", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ kind: "vba", id: currentVbaModule.id }),
      });
    }
  });
  document.getElementById("mv-doc-btn").addEventListener("click", () => {
    if (currentVbaModule && currentVbaModule.doc_md) {
      showMarkdownModal(`📝 VBA 中文說明：${currentVbaModule.title}`, currentVbaModule.path, currentVbaModule.doc_md);
    }
  });
  document.getElementById("mv-gen-doc-btn").addEventListener("click", async () => {
    if (!currentVbaModule) return;
    const res = await fetch(`/api/docs/vba/${currentVbaModule.id}`, { method: "POST" });
    const data = await res.json();
    if (!data.ok) return toast(data.error || "產生失敗");
    showMarkdownModal(
      `📝 VBA 說明文件已產生：${data.title}`,
      `已寫入 vba_store/docs/${data.download_name} 及 data_out/${data.download_name}`,
      data.markdown,
      `/api/files/download/data_out/${encodeURIComponent(data.download_name)}`
    );
    loadOverview();
  });
  document.getElementById("mv-delete-btn").addEventListener("click", deleteCurrentVbaModule);
  document.getElementById("btn-add-idea").addEventListener("click", addIdea);
  document.getElementById("btn-add-vba-idea").addEventListener("click", addVbaIdea);
  const promptSearchEl = document.getElementById("prompt-search");
  if (promptSearchEl) {
    promptSearchEl.addEventListener("input", () => renderPromptList(promptSearchEl.value));
  }
  document.getElementById("btn-open-export-ideas").addEventListener("click", () => {
    document.getElementById("modal-export-ideas").classList.remove("hidden");
    generateBatchExportIdeas();
  });
  document.getElementById("btn-exp-generate").addEventListener("click", generateBatchExportIdeas);
  document.getElementById("btn-exp-copy").addEventListener("click", () => {
    copyText(document.getElementById("exp-md-out").value, "已複製 Batch Prompt，可直接貼俾 Claude！");
  });
  document.getElementById("btn-exp-download").addEventListener("click", downloadBatchExportMd);
  document.getElementById("prompt-input-file").addEventListener("input", rebuildPrompt);
  document.getElementById("prompt-input-goal").addEventListener("input", rebuildPrompt);
  document.getElementById("btn-copy-prompt").addEventListener("click", () => {
    copyText(document.getElementById("prompt-output").value, "已複製 Prompt！");
  });
  document.getElementById("btn-copy-prompt-handoff").addEventListener("click", async () => {
    const res = await fetch("/api/handoff");
    const data = await res.json();
    const combined = `${data.markdown}\n\n---\n\n${document.getElementById("prompt-output").value}`;
    copyText(combined, "已複製「交接摘要 + Prompt」！");
  });

  // VBA Workspace buttons
  document.getElementById("btn-new-vba-draft").addEventListener("click", newVbaDraftTemplate);
  document.getElementById("btn-vba-auto-rename").addEventListener("click", autoRenameVbaDraft);
  document.getElementById("btn-vba-check-quality").addEventListener("click", checkVbaDraftQuality);
  document.getElementById("btn-vba-save-draft").addEventListener("click", () => saveVbaDraft(false));
  document.getElementById("btn-vba-copy-draft").addEventListener("click", () => {
    copyText(document.getElementById("vba-draft-editor").value, "已複製 VBA 草稿程式碼！");
  });
  document.getElementById("btn-vba-download-draft").addEventListener("click", async () => {
    await saveVbaDraft(true);
    const name = document.getElementById("vba-draft-filename").value.trim();
    if (name) window.open(`/api/vba-drafts/download/${encodeURIComponent(name)}`, "_blank");
  });
  document.getElementById("btn-vba-open-promote").addEventListener("click", openVbaPromoteModal);
  document.getElementById("btn-confirm-vba-promote").addEventListener("click", confirmVbaPromote);
  document.getElementById("btn-vba-delete-draft").addEventListener("click", deleteVbaDraft);

  const vbaEditor = document.getElementById("vba-draft-editor");
  vbaEditor.addEventListener("keydown", (e) => {
    if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "s") {
      e.preventDefault();
      saveVbaDraft(false);
    }
    if (e.key === "Tab") {
      e.preventDefault();
      const start = vbaEditor.selectionStart;
      const end = vbaEditor.selectionEnd;
      vbaEditor.value = vbaEditor.value.substring(0, start) + "    " + vbaEditor.value.substring(end);
      vbaEditor.selectionStart = vbaEditor.selectionEnd = start + 4;
    }
  });

  // Excel Formula Analyzer events
  document.getElementById("btn-analyze-formula").addEventListener("click", runAnalyzeFormula);
  document.getElementById("btn-copy-formula").addEventListener("click", () => {
    const val = document.getElementById("formula-input").value.trim();
    if (val) copyText(val, "已複製 Excel 公式！");
  });
  document.getElementById("formula-tpl-search").addEventListener("input", () => loadFormulaTemplates());
  document.getElementById("store-sort")?.addEventListener("change", () => loadStore());
  document.getElementById("vba-sort")?.addEventListener("change", () => loadVbaStore());
  document.getElementById("combined-search")?.addEventListener("input", () => loadCombined());
  document.getElementById("combined-sort")?.addEventListener("change", () => loadCombined());
  document.querySelectorAll("#combined-kind-pills .pill").forEach((pill) => {
    pill.addEventListener("click", () => {
      _combinedKind = pill.dataset.ckind;
      document.querySelectorAll("#combined-kind-pills .pill").forEach((p) => p.classList.toggle("active", p === pill));
      loadCombined();
    });
  });
  document.getElementById("btn-new-workflow")?.addEventListener("click", openNewWorkflowModal);

  // Global Quick Search (Ctrl+K)
  document.getElementById("btn-global-search")?.addEventListener("click", openGlobalSearch);
  const gsInput = document.getElementById("gs-input");
  if (gsInput) {
    gsInput.addEventListener("input", () => runGlobalSearch(gsInput.value));
    gsInput.addEventListener("keydown", (e) => {
      if (e.key === "ArrowDown") {
        e.preventDefault();
        _gsActiveIdx = Math.min(_gsActiveIdx + 1, Math.max(0, _gsResults.length - 1));
        renderGlobalSearchResults();
      } else if (e.key === "ArrowUp") {
        e.preventDefault();
        _gsActiveIdx = Math.max(0, _gsActiveIdx - 1);
        renderGlobalSearchResults();
      } else if (e.key === "Enter" && _gsResults[_gsActiveIdx]) {
        e.preventDefault();
        pickGlobalResult(_gsActiveIdx);
      } else if (e.key === "Escape") {
        closeModal("modal-global-search");
      }
    });
  }
  document.addEventListener("keydown", (e) => {
    if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "k") {
      e.preventDefault();
      openGlobalSearch();
    }
  });
  document.getElementById("cb-search")?.addEventListener("input", () => loadFormulaCheckbook());
  document.querySelectorAll("#cb-category-pills .pill").forEach((pill) => {
    pill.addEventListener("click", () => {
      _cbCategory = pill.dataset.cbcat;
      document.querySelectorAll("#cb-category-pills .pill").forEach((p) => p.classList.toggle("active", p === pill));
      loadFormulaCheckbook();
    });
  });
  document.getElementById("btn-save-settings").addEventListener("click", saveSettings);

  document.getElementById("project-name").addEventListener("keydown", (e) => {
    if (e.key === "Enter") createProject();
  });

  // Initial load
  loadProjects();
  loadOverview();
});
