"""
產生離線版：將 Python / PDF 工具、VBA 模組庫、Excel 公式、Excel / Word 小工具同 AI Prompt 包成一個 HTML 檔。

    .venv\\Scripts\\python.exe build_offline.py

輸出 workspace/data_out/Office_Toolbox_Offline.html，用瀏覽器打開就得，唔使上網。
Python 工具喺離線版只可以睇、複製同下載，再用自動砌好嘅指令喺有 Python 嘅電腦執行。
畫面直接取自 templates/index.html、static/app.js 同 style.css，所以同主程式一致。
唔會包括：data_in / data_out 檔案、執行紀錄、上次參數、收藏公式。
"""
import json
import re
import sys
from datetime import datetime
from pathlib import Path

import app as hub

BASE_DIR = Path(__file__).resolve().parent
OUT = BASE_DIR / "workspace" / "data_out" / "Office_Toolbox_Offline.html"

# 內嵌資料代替 server 回應；公式分析係 formula_analyzer.py 嘅 JavaScript 版，兩邊規則要一致
SHIM_JS = r"""
(() => {
  const D = window.OFFLINE;
  const memory = {};
  const load = (key, fallback) => {
    try { return JSON.parse(localStorage.getItem("office_toolbox_" + key)) ?? fallback; }
    catch { return memory[key] ?? fallback; }
  };
  const save = (key, value) => {
    memory[key] = value;
    try { localStorage.setItem("office_toolbox_" + key, JSON.stringify(value)); } catch { /* 瀏覽器唔准儲存 */ }
  };
  const has = (q, ...texts) => !q || texts.some((t) => String(t ?? "").toLowerCase().includes(q));

  // ---- 公式分析（對應 formula_analyzer.py）
  const stripStrings = (f) => f.replace(/"(?:""|[^"])*"/g, '""');
  const count = (s, x) => s.split(x).length - 1;
  const normal = (raw) => { const f = (raw || "").trim(); return f && !f.startsWith("=") ? "=" + f : f; };

  function analyze(raw) {
    const f = normal(raw);
    if (!f) return { ok: false, error: "請輸入一條 Excel 公式（例如 =IFERROR(VLOOKUP(A2,B:C,2,FALSE),0)）" };
    const clean = stripStrings(f);
    const open = count(clean, "("), close = count(clean, ")"), diff = open - close;
    let depth = 0, max = 0;
    for (const ch of clean) {
      if (ch === "(") max = Math.max(max, ++depth);
      else if (ch === ")") depth = Math.max(0, depth - 1);
    }
    const seen = new Set(), functions = [];
    for (const m of clean.matchAll(/(?<![\p{L}\p{N}_])([A-Z][A-Z0-9_.]+)\s*\(/giu)) {
      const name = m[1].toUpperCase();
      if (seen.has(name)) continue;
      seen.add(name);
      const [label, desc] = D.functionDocs[name] || ["Excel 函數", "標準或自訂 Excel 函數。"];
      functions.push({ name, label, desc });
    }
    const sheets = [...new Set(clean.match(/(?:'[^']+'|[A-Za-z0-9_\u4e00-\u9fff]+)!/g) || [])].sort();
    const refs = [...new Set(clean.match(/(?:(?:'[^']+'|[A-Za-z0-9_\u4e00-\u9fff]+)!)?\$?[A-Z]{1,3}\$?[0-9]+(?::\$?[A-Z]{1,3}\$?[0-9]+)?|\$?[A-Z]{1,3}:\$?[A-Z]{1,3}/g) || [])];
    const s = [];
    if (diff > 0) s.push(`括號唔平衡：少咗 ${diff} 個右括號 \`)\`。`);
    if (diff < 0) s.push(`括號唔平衡：多咗 ${-diff} 個右括號 \`)\`。`);
    if (seen.has("VLOOKUP")) {
      if (!clean.toUpperCase().includes("FALSE") && !clean.replaceAll(" ", "").includes(",0)"))
        s.push("VLOOKUP 未見明確 `FALSE` / `0` 精確配對參數，會計對數好容易查錯數！");
      s.push("建議考慮升級為 `XLOOKUP`（防插欄錯位），或舊版用 `INDEX / MATCH` 取代 `VLOOKUP`。");
    }
    if ((seen.has("VLOOKUP") || seen.has("MATCH") || clean.includes("/")) && !seen.has("IFERROR") && !seen.has("IFNA"))
      s.push("公式包含查詢或除法，建議外層加上 `IFERROR(..., 0)` 防止出現 `#N/A` 或 `#DIV/0!`。");
    if (seen.has("INDIRECT") || seen.has("OFFSET"))
      s.push("偵測到易失性函數 (`INDIRECT` / `OFFSET`)，每次改任何格都會重算，大表容易拖慢 Excel。");
    if (/(?<![\p{L}\p{N}_])[A-Z]{1,3}:[A-Z]{1,3}(?![\p{L}\p{N}_])/u.test(clean))
      s.push("偵測到整欄參照（如 `A:A`），如果表格行數好多，建議改成固定範圍（如 `$A$2:$A$5000`）提升速度。");
    if (count(clean.toUpperCase(), "IF(") >= 3 && !seen.has("IFS"))
      s.push("偵測到 3 層或以上巢狀 `IF()`，建議改用 `IFS()` 或獨立 Mapping 表更易維護。");
    if (["SUM", "SUMIF", "SUMIFS"].some((x) => seen.has(x)) && !seen.has("ROUND") && /[/*]/.test(clean))
      s.push("涉及乘除後加總嘅財務金額，建議留意浮點尾數誤差，需要時包一層 `ROUND(..., 2)`。");
    if (!s.length) s.push("公式結構乾淨清晰，未發現明顯風險！");
    return {
      ok: true, formula: f, paren_ok: diff === 0, open_parens: open, close_parens: close, nesting_depth: max,
      complexity: max <= 2 ? "簡單" : max <= 4 ? "中等" : "偏複雜（建議拆開輔助欄）",
      functions, refs: refs.slice(0, 20), cross_sheets: sheets.map((x) => x.replace(/!+$/, "")), suggestions: s,
    };
  }

  const colIndex = (c) => [...c.toUpperCase()].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
  const colLetter = (n) => { let r = ""; while (n > 0) { n--; r = String.fromCharCode(65 + (n % 26)) + r; n = Math.floor(n / 26); } return r; };

  function autofix(raw, action = "fix_parens") {
    const f = normal(raw);
    if (!f) return { ok: false, error: "請先輸入一條公式" };
    if (action === "fix_parens") {
      const clean = stripStrings(f), diff = count(clean, "(") - count(clean, ")");
      if (diff > 0) return { ok: true, formula: f + ")".repeat(diff), message: `已自動喺結尾補返 ${diff} 個右括號 \`)\`。` };
      if (!diff) return { ok: true, formula: f, message: "括號本身已經平衡，無需修改。" };
      let fixed = f, removed = 0;
      while (removed < -diff && fixed.endsWith(")")) { fixed = fixed.slice(0, -1); removed++; }
      return { ok: true, formula: fixed, message: `已移除尾端多餘嘅 ${removed} 個右括號 \`)\`。` };
    }
    if (action === "wrap_iferror") {
      if (/^=IFERROR\(/i.test(f)) return { ok: true, formula: f, message: "公式外層已經包咗 IFERROR。" };
      return { ok: true, formula: `=IFERROR(${f.slice(1)}, 0)`, message: "已於外層自動包上 `IFERROR(..., 0)` 防止 #N/A / #DIV/0!。" };
    }
    if (action === "vlookup_to_xlookup" || action === "vlookup_to_index_match") {
      const m = f.match(/^(?:=IFERROR\()?\s*=?\s*VLOOKUP\(\s*([^,]+)\s*,\s*((?:'[^']+'!|[A-Za-z0-9_\u4e00-\u9fff]+!)?\$?([A-Z]+)(\$?\d*):\$?([A-Z]+)(\$?\d*))\s*,\s*(\d+)\s*(?:,\s*[^)]+)?\)/i);
      if (!m) return { ok: false, error: "未能自動拆解呢條 VLOOKUP 結構（請確認格式係 =VLOOKUP(值, 範圍, 欄號, FALSE)）。" };
      const value = m[1].trim(), range = m[2].trim(), start = m[3].toUpperCase();
      const sheet = range.includes("!") ? range.split("!")[0] + "!" : "";
      const d = range.split("!").pop().split(":")[0].includes("$") ? "$" : "";
      const target = colLetter(colIndex(start) + Number(m[7]) - 1);
      const span = (c) => `${sheet}${d}${c}${m[4]}:${d}${c}${m[6]}`;
      return action === "vlookup_to_xlookup"
        ? { ok: true, formula: `=XLOOKUP(${value}, ${span(start)}, ${span(target)}, 0)`, message: "已轉換為新版 `XLOOKUP`（防插欄錯位 + 預設找不到顯示 0）。" }
        : { ok: true, formula: `=IFERROR(INDEX(${span(target)}, MATCH(${value}, ${span(start)}, 0)), 0)`, message: "已轉換為舊版兼容嘅 `INDEX / MATCH` 並包上 `IFERROR`。" };
    }
    return { ok: false, error: `不支援嘅修復動作：${action}` };
  }
  window.offlineFormula = { analyze, autofix };

  // ---- 代替 /api/...
  function respond(url, method, body) {
    const u = new URL(url, "http://offline");
    const path = decodeURIComponent(u.pathname);
    const cat = u.searchParams.get("category") || "all";
    const q = (u.searchParams.get("q") || "").trim().toLowerCase();
    const favs = load("favorites", { py: [], vba: [] });
    if (path === "/api/vba") {
      const modules = D.vbaList.filter((m) =>
        (cat === "all" || (cat === "word" ? m.app.toLowerCase() === "word" : m.category === cat)) &&
        has(q, [m.title, m.summary, m.filename, m.tags.join(" "), m.category].join(" ")));
      const pinned = (m) => favs.vba.includes(m.id);
      return { modules: [...modules.filter(pinned), ...modules.filter((m) => !pinned(m))] };
    }
    if (path === "/api/vba/index-md") return { ok: true, markdown: D.vbaIndexMd };
    if (path.startsWith("/api/vba/") && D.vba[path.slice(9)]) {
      // Attribute 行只供匯入 .bas 用，貼入 VBA 編輯器會出錯；下載時仍然保留
      const m = D.vba[path.slice(9)];
      return { module: { ...m, code: m.code.replace(/^Attribute VB_.*\r?\n/gm, "") } };
    }
    if (path === "/api/word-tools") return D.wordTools;
    if (path === "/api/store") {
      const tools = D.pyList.filter((x) => (cat === "all" || x.category === cat) && has(q, x.title, x.description, (x.tags || []).join(" "), x.path));
      const pinned = (x) => favs.py.includes(x.id);
      return { tools: [...tools.filter(pinned), ...tools.filter((x) => !pinned(x))] };
    }
    if (path.startsWith("/api/store/") && D.py[path.slice(11)]) return D.py[path.slice(11)];
    if (path === "/api/suggest/ideas") return { ideas: [] };
    if (path === "/api/suggest/vba") return { suggestions: [] };
    if (path === "/api/suggest/prompts") return { prompts: D.prompts };
    if (path === "/api/formula/templates")
      return { ok: true, templates: D.templates.filter((t) => has(q, t.title, t.desc, t.formula, t.category, ...t.tags)) };
    if (path === "/api/formula/checkbook") {
      const items = D.checkbook.filter((x) => (cat === "all" || x.category === cat) && has(q, x.name, x.zh_name, x.syntax, x.zh_desc, x.en_desc, x.example));
      return { ok: true, count: items.length, items };
    }
    if (path === "/api/formula/analyze") return analyze(body.formula);
    if (path === "/api/formula/autofix") return autofix(body.formula, body.action);
    if (path.startsWith("/api/formula/saved")) {
      let saved = load("saved_formulas", []);
      if (method === "POST") save("saved_formulas", (saved = [{ id: "fm_" + Date.now().toString(36), ...body }, ...saved]));
      if (method === "DELETE") save("saved_formulas", (saved = saved.filter((x) => x.id !== path.split("/").pop())));
      return { ok: true, saved };
    }
    if (path === "/api/favorites") return { ok: true, favorites: favs };
    if (path === "/api/favorites/toggle") {
      const list = favs[body.kind] || (favs[body.kind] = []);
      const at = list.indexOf(body.id);
      if (at >= 0) list.splice(at, 1); else list.push(body.id);
      save("favorites", favs);
      return { ok: true, pinned: at < 0, favorites: favs };
    }
    return null;
  }
  window.fetch = async (url, opt = {}) => {
    const data = respond(String(url), (opt.method || "GET").toUpperCase(), opt.body ? JSON.parse(opt.body) : {});
    return new Response(JSON.stringify(data || { ok: false, error: "離線版冇呢個功能" }), { status: data ? 200 : 404 });
  };

  // ---- 下載連結改為由檔案內產生
  window.offlineDownload = (name, text) => {
    const link = document.createElement("a");
    link.href = URL.createObjectURL(new Blob([text], { type: "application/octet-stream" }));
    link.download = name;
    link.click();
    setTimeout(() => URL.revokeObjectURL(link.href), 10000);
  };
  document.addEventListener("click", (e) => {
    const a = e.target.closest("a[href^='/api/']");
    if (!a) return;
    e.preventDefault();
    const href = decodeURIComponent(a.getAttribute("href"));
    const mod = D.vba[(href.match(/^\/api\/vba\/(.+)\/download$/) || [])[1]];
    const [name, text] = mod ? [mod.filename, mod.code.replace(/\r?\n/g, "\r\n")]
      : href === "/api/formula/checkbook/download" ? ["EXCEL_FORMULA_CHECKBOOK.md", D.checkbookMd] : [];
    if (!name) return toast("離線版冇呢個功能");
    offlineDownload(name, text);
  }, true);
})();
"""

START_JS = r"""
TAB_META.suggest = { title: "🤖 AI Prompt 產生器", sub: "揀範本、填需求，再複製俾 AI。切勿貼上真實機密資料" };
TAB_META.store = { title: "Python 工具庫", sub: "睇說明、下載 .py，再複製自動砌好嘅指令執行" };
TAB_META["pdf-tools"].sub = "合併、拆分、轉換、加密、壓縮與比較 PDF（下載 .py 後執行）";
loadOverview = async () => {};

// ---- Python 工具：離線版唔可以直接執行，改為下載 + 執行指令
const onlineStoreCard = storeCard;
storeCard = (t) => onlineStoreCard(t).replace("▶ 開啟 / 執行", "👁 預覽 / 下載");

renderPipBar = (elId, info) => {
  const names = [...(info?.installed || []), ...(info?.missing || [])];
  document.getElementById(elId).innerHTML = names.length
    ? `<span>需要套件：</span>${names.map((n) => `<span class="tag">${escapeHtml(n)}</span>`).join("")}
       <button type="button" class="btn btn-sm btn-ghost" onclick="copyText('python -m pip install ${names.map(escapeHtml).join(" ")}', '已複製安裝指令！')">📋 複製安裝指令</button>`
    : `<span class="tag">純標準庫（免額外安裝）</span>`;
};

const toolFile = () => currentTool.path.split("/").pop();

function offlineCommand() {
  const quote = (v) => (/^[\w.\-\/\\:]+$/.test(v) ? v : `"${v.replace(/"/g, '\\"')}"`);
  const parts = ["python", quote(toolFile())];
  document.querySelectorAll(".mt-param-input").forEach((input) => {
    const p = currentTool.params.find((x) => x.name === input.dataset.name);
    const value = input.value.trim();
    if (!p || !p.flag || !value) return;
    if (p.is_bool) {
      if (["1", "true", "yes", "y", "on"].includes(value.toLowerCase())) parts.push(p.flag);
    } else if (isSecretParam(p.name)) parts.push(p.flag, '"你嘅密碼"');
    else parts.push(p.flag, p.flag === "--folder" && value === "data_in" ? "." : quote(value));
  });
  document.querySelectorAll(".mt-extra-row").forEach((row) => {
    const flag = row.querySelector(".mt-extra-flag").value.trim();
    const value = row.querySelector(".mt-extra-val").value.trim();
    if (flag) parts.push(flag, ...(value ? [quote(value)] : []));
  });
  return parts.join(" ");
}

const onlineOpenTool = openToolModal;
openToolModal = async (id) => {
  currentTool = null;
  await onlineOpenTool(id);
  if (!currentTool) return;
  let box = document.getElementById("offline-run");
  if (!box) {
    box = document.createElement("div");
    box.id = "offline-run";
    document.getElementById("mt-params").after(box);
    document.getElementById("mt-params").addEventListener("input", () => {
      document.getElementById("offline-cmd").textContent = offlineCommand();
    });
  }
  const code = OFFLINE.py[id].code;
  const folders = /"workspace\/data_(in|out)"/.test(code)
    ? "呢個工具會用子資料夾：輸入檔放 <code>workspace\\data_in</code>，結果喺 <code>workspace\\data_out</code>（要自己先開好呢兩個資料夾）。"
    : "輸入檔同 <code>.py</code> 放喺同一個資料夾，結果亦會喺嗰度。";
  box.innerHTML = `
    <div class="card" style="box-shadow:none; background:#f8fafc; margin:12px 0;">
      <strong>▶ 點樣執行</strong>
      <ol style="margin:6px 0 10px; padding-left:20px; font-size:13px;">
        <li>下載 <code>${escapeHtml(toolFile())}</code>。${folders}</li>
        <li>喺嗰個資料夾嘅地址欄輸入 <code>cmd</code> 再撳 Enter。</li>
        <li>喺上面填好參數，複製以下指令貼入去執行。</li>
      </ol>
      <pre id="offline-cmd" class="code-preview" style="white-space:pre-wrap; word-break:break-all;"></pre>
      <div class="btn-row" style="margin-top:8px;">
        <button type="button" class="btn btn-sm btn-success" onclick="offlineDownload(toolFile(), OFFLINE.py[currentTool.id].code)">⬇ 下載 .py</button>
        <button type="button" class="btn btn-sm btn-primary" onclick="copyText(offlineCommand(), '已複製執行指令！')">📋 複製執行指令</button>
        <button type="button" class="btn btn-sm btn-ghost" onclick="copyText(OFFLINE.py[currentTool.id].code, '已複製 Python 程式碼！')">📋 複製程式碼</button>
      </div>
    </div>`;
  document.getElementById("offline-cmd").textContent = offlineCommand();
};

document.addEventListener("DOMContentLoaded", async () => {
  document.getElementById("badge-vba").textContent = window.OFFLINE.vbaList.length;
  document.getElementById("badge-tools").textContent = window.OFFLINE.pyList.length;
  document.querySelector('.suggest-tabs [data-sub="prompts"]').click();
  await loadFavorites();
  switchTab("vba");
});
"""

# 呢個工具要讀成個專案，單獨下載行唔到
SKIP_TOOLS = {"auto_doc_generator.py"}

# 呢啲部分要 server 先行到，離線版隱藏
HIDE_CSS = """
.nav-btn[data-tab="overview"], .nav-btn[data-tab="workspace"],
.nav-btn[data-tab="vba-workspace"], .nav-btn[data-tab="settings"],
.topbar-actions, #btn-copy-handoff, .suggest-tabs, #btn-copy-prompt-handoff,
#mv-gen-doc-btn, #mv-delete-btn, #btn-gen-store-docs, [onclick^="sendToolToDraft"],
#mt-run-btn, #mt-doc-btn, #mt-edit-btn, #mt-delete-btn, #modal-tool .console-card,
#mt-io-box .btn-row, #mt-data-in-chips, #mt-active-in-dir { display: none !important; }
"""


def replace_once(text: str, old: str, new: str) -> str:
    if text.count(old) != 1:
        sys.exit(f"❌ 主頁格式有變，搵唔到（或多過一個）：{old[:60]}")
    return text.replace(old, new)


def collect() -> dict:
    client = hub.app.test_client()

    def get(url):
        res = client.get(url)
        if res.status_code != 200:
            sys.exit(f"❌ 讀取 {url} 失敗（{res.status_code}）")
        return res.get_json()

    modules = get("/api/vba")["modules"]
    tools = [t for t in get("/api/store")["tools"] if Path(t["path"]).name not in SKIP_TOOLS]
    details = {t["id"]: get(f"/api/store/{t['id']}") for t in tools}
    for d in details.values():
        d["tool"]["last_params"] = {}  # 上次參數可能有真實檔名，唔可以帶出去
    return {
        "pyList": tools,
        "py": details,
        "vbaList": modules,
        "vba": {m["id"]: get(f"/api/vba/{m['id']}")["module"] for m in modules},
        "vbaIndexMd": get("/api/vba/index-md")["markdown"],
        "wordTools": get("/api/word-tools"),
        "prompts": get("/api/suggest/prompts")["prompts"],
        "templates": get("/api/formula/templates")["templates"],
        "checkbook": get("/api/formula/checkbook")["items"],
        "checkbookMd": hub.CHECKBOOK_MD_PATH.read_text(encoding="utf-8"),
        "functionDocs": hub.analyze_formula.__globals__["FUNCTION_DOCS"],
    }


def build() -> tuple[str, dict]:
    data = collect()
    today = datetime.now().strftime("%Y-%m-%d")
    html = hub.app.test_client().get("/").get_data(as_text=True)
    css = (BASE_DIR / "static" / "style.css").read_text(encoding="utf-8")
    js = (BASE_DIR / "static" / "app.js").read_text(encoding="utf-8")
    if "</script" in js.lower() or "</style" in css.lower():
        sys.exit("❌ app.js / style.css 含有結束標籤，唔可以直接內嵌")
    payload = json.dumps(data, ensure_ascii=False).replace("<", "\\u003c")

    html = replace_once(html, '<link rel="stylesheet" href="/static/style.css" />', f"<style>\n{css}\n{HIDE_CSS}</style>")
    html = replace_once(html, '<script src="/static/app.js"></script>',
                        f"<script>window.OFFLINE = {payload};</script>\n<script>{SHIM_JS}</script>\n"
                        f"<script>\n{js}\n</script>\n<script>{START_JS}</script>")
    html = replace_once(html, '<meta charset="UTF-8" />', '<meta charset="UTF-8" />\n  <meta http-equiv="Content-Security-Policy" '
                        "content=\"default-src 'none'; style-src 'unsafe-inline'; script-src 'unsafe-inline'; img-src data:\" />")
    html = replace_once(html, "撳「開啟 / 執行」→ 上傳 PDF → 執行。結果存去輸出夾，原檔唔會改動。", "撳「預覽 / 下載」→ 下載 .py → 複製指令執行。原檔唔會改動。")
    html = replace_once(html, "<span>建議與 Prompt</span>", "<span>AI Prompt</span>")
    html = replace_once(html, '<span class="nav-badge" id="badge-ideas">0</span>', '<span id="badge-ideas" hidden></span>')
    html = re.sub(r'(<div class="brand-sub">).*?(</div>)', r"\g<1>Excel・Word・PDF 離線版\2", html, count=1)
    html = re.sub(r'(id="py-version">).*?(</div>)', rf"\g<1>離線版 {today}\2", html, count=1)
    html = re.sub(r"<title>.*?</title>", "<title>Office Toolbox 離線版</title>", html, count=1)
    html = replace_once(html, "本地離線運作 · 免 API 費", "唔會連線上網")
    return html, data


def main():
    html, data = build()
    private = str(Path.home())
    if private in html or private.replace("\\", "\\\\") in html or private.replace("\\", "/") in html:
        sys.exit("❌ 內容包含你部電腦嘅個人資料夾路徑，已停止。請先清理有關 VBA / 說明檔。")
    OUT.parent.mkdir(parents=True, exist_ok=True)
    OUT.write_text(html, encoding="utf-8")
    print(f"✅ 已產生離線版：{OUT}（{OUT.stat().st_size / 1024 / 1024:.1f} MB）")
    print(f"   Python 工具 {len(data['pyList'])}、VBA 模組 {len(data['vbaList'])}、公式範本 {len(data['templates'])}、函數手冊 {len(data['checkbook'])}、AI Prompt {len(data['prompts'])}")


if __name__ == "__main__":
    main()
