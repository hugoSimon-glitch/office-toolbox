"""工作流：每步可以有自己嘅參數、用上一步嘅輸出做輸入，出錯就停。

參數值可以寫：
    {{step1}}          第 1 步產生嘅檔案（有多個就優先揀 Excel / CSV）
    {{step1:*.xlsx}}   第 1 步輸出之中符合呢個名嘅檔案
    {{prev}}           最近一個成功 Python 步驟嘅輸出
    {{cases}}          流程開頭填嘅共用檔案（inputs 嘅 key）
    {{step1|cases}}    第 1 步冇執行（略過）就用共用檔案
    {{data_out}} / {{data_in}} / {{project}}   輸出夾 / 輸入夾 / 項目名
    {{map}} / {{round}}   UAT 頁儲存咗嘅欄名對照 / 輪次
用戶填過嘅值存喺 workspace/workflow_values.json（可能有客戶檔名，唔會上傳 GitHub），密碼唔會儲存。
"""
import fnmatch
import re
import threading
import uuid
from pathlib import Path

from json_store import read_json, write_json

BASE_DIR = Path(__file__).resolve().parent
VALUES_PATH = BASE_DIR / "workspace" / "workflow_values.json"
REF = re.compile(r"^\{\{\s*([^{}]+?)\s*\}\}$")
STEP = re.compile(r"^step(\d+)$")
TABLE_EXT = (".xlsx", ".xlsm", ".csv")
KEEP_RUNS = 5


def _py(filename: str, label: str, params: dict | None = None, optional: bool = False) -> dict:
    return {"kind": "py", "id": filename[:-3], "filename": filename, "label": label, "params": params or {}, "optional": optional}


def _vba(name: str, label: str) -> dict:
    return {"kind": "vba", "id": name, "filename": f"{name}.bas", "label": label}


def _in(key: str, label: str, kind: str = "file", required: bool = True, uat: str = "") -> dict:
    return {"key": key, "label": label, "type": kind, "required": required, "uat": uat}


DEFAULT_WORKFLOWS = [
    {
        "id": "wf_month_end",
        "title": "月底結帳標準流程（PY + VBA）",
        "desc": "清理資料 → 核對借貸 → 套用會計排版 → 掃描公式錯誤，再用 VBA 統一列印設定。",
        "inputs": [_in("journal", "JE 分錄檔（Journal No、Debit、Credit）")],
        "steps": [
            _py("clean_text_numbers.py", "清理空格與文字數字", {"input": "{{journal}}"}),
            _py("je_balance_check.py", "JE 借貸平衡檢查", {"input": "{{step1}}"}),
            _py("format_accounting.py", "會計專業排版", {"input": "{{step1}}"}),
            _py("scan_formula_errors.py", "公式錯誤掃描", {"folder": "{{data_out}}"}),
            _vba("mod_Print_Setup", "VBA 統一列印邊界"),
        ],
    },
    {
        "id": "wf_bank_rec",
        "title": "銀行對數一條龍（PY + VBA）",
        "desc": "PDF 月結單轉 Excel → 直接用嗰份 Excel 做 Bank Rec → 如用 Excel 手動調數可用 VBA 修復日期。",
        "inputs": [
            _in("pdf", "銀行月結單 PDF（文字版）"),
            _in("book", "銀行存款帳 Excel（Date、Description、Amount）"),
            _in("book_balance", "帳面結餘", "text"),
            _in("bank_balance", "月結單結餘", "text"),
        ],
        "steps": [
            _py("bank_statement_pdf_to_excel.py", "月結單 PDF 轉 Excel", {"pdf": "{{pdf}}"}),
            _py("bank_reconciliation.py", "銀行存款餘額調節表", {
                "book": "{{book}}", "bank": "{{step1}}", "book_balance": "{{book_balance}}", "bank_balance": "{{bank_balance}}",
                "in_col": "Deposit", "out_col": "Withdrawal",
            }),
            _vba("mod_Fix_BankDates", "VBA 修復銀行日期格式"),
        ],
    },
    {
        "id": "wf_audit_prep",
        "title": "審計覆核準備（PY + VBA）",
        "desc": "檢查重複發票、生成 AR/AP 帳齡表，再用 VBA 標記大額抽樣同批量搜尋截圖做 Audit Evidence。",
        "inputs": [
            _in("invoices", "發票清單（Vendor、Invoice、Date、Amount）"),
            _in("open_items", "未清 AR / AP 清單（Party、Invoice、Date、Amount）"),
        ],
        "steps": [
            _py("duplicate_invoices.py", "重複發票偵測", {"input": "{{invoices}}"}),
            _py("aging_report.py", "AR / AP 帳齡分析表", {"input": "{{open_items}}"}),
            _vba("mod_Materiality_Flag", "VBA 大額異動抽樣"),
            _vba("mod_AutoSearch_CapScreen", "VBA 多關鍵字搜尋截圖"),
        ],
    },
]

UAT_WORKFLOWS = [
    {
        "id": "uat_start",
        "title": "🚦 開工前檢查",
        "desc": "環境、帳戶、測試資料、培訓、開始準則。冇填檔案嘅步驟會自動略過。",
        "group": "uat",
        "inputs": [
            _in("checklist", "準備清單（Area、Item、Status）", required=False),
            _in("cases", "測試個案表（Case ID、Role）", required=False, uat="cases"),
            _in("accounts", "測試帳戶表（User、Role、Status）", required=False),
            _in("data_refs", "個案引用資料表（Case ID、Data Type、Data ID）", required=False),
            _in("master", "主檔 Excel（每種資料一張工作表）", required=False),
            _in("training", "培訓出席表（Name、Course、Attended）", required=False),
            _in("testers", "測試員分派表（Name、Case ID）", required=False),
            _in("urls", "UAT 網址表（Name、URL）", required=False),
        ],
        "steps": [
            _py("uat_env_health.py", "環境健康檢查", {"urls": "{{urls}}"}, True),
            _py("uat_account_ready.py", "帳戶準備檢查", {"cases": "{{cases}}", "accounts": "{{accounts}}", "map": "{{map}}"}, True),
            _py("uat_data_precheck.py", "測試資料預檢", {"cases": "{{data_refs}}", "master": "{{master}}"}, True),
            _py("training_check.py", "培訓資格核對", {"training": "{{training}}", "testers": "{{testers}}"}, True),
            _py("uat_entry_criteria.py", "開始準則檢查", {"checklist": "{{checklist}}"}, True),
        ],
    },
    {
        "id": "uat_daily",
        "title": "🌙 每日收工",
        "desc": "合併測試員結果 → 失敗未開單檢查 → 缺陷帳齡 → 證據缺漏 → 日報。日報直接用合併後嘅結果。",
        "group": "uat",
        "inputs": [
            _in("cases", "執行主表（Case ID、Round、Result）", uat="cases"),
            _in("results", "測試員結果檔資料夾（留空就用主表現有結果）", "folder", False),
            _in("defects", "缺陷清單（Defect ID、Severity、Status、Created）", uat="defects"),
            _in("evidence", "證據資料夾（留空就略過證據檢查）", "folder", False, "evidence"),
        ],
        "steps": [
            _py("uat_merge_results.py", "合併測試員結果", {"master": "{{cases}}", "folder": "{{results}}", "map": "{{map}}"}, True),
            _py("defect_missing_for_fails.py", "失敗個案未開缺陷檢查", {"cases": "{{step1|cases}}", "defects": "{{defects}}", "map": "{{map}}"}),
            _py("defect_aging_sla.py", "缺陷帳齡與 SLA", {"defects": "{{defects}}", "map": "{{map}}"}),
            _py("uat_evidence_gaps.py", "證據缺漏檢查", {"cases": "{{step1|cases}}", "folder": "{{evidence}}", "map": "{{map}}"}, True),
            _py("uat_daily_report.py", "UAT 日報 (Word)", {
                "cases": "{{step1|cases}}", "defects": "{{defects}}", "project": "{{project}}", "round": "{{round}}", "map": "{{map}}",
            }),
        ],
    },
    {
        "id": "uat_signoff",
        "title": "✍️ 簽收",
        "desc": "完成準則 → 已知問題清單 → Go / No-Go 資料包（直接用第 1 步嘅準則結果）。最終決定由業務負責人作出。",
        "group": "uat",
        "inputs": [
            _in("cases", "執行主表（Case ID、Result）", uat="cases"),
            _in("defects", "缺陷清單（Defect ID、Title、Severity、Status）", uat="defects"),
            _in("risks", "風險表（Risk、Impact、Likelihood）", required=False),
            _in("migration", "遷移核對結果（資料表、結果）", required=False),
        ],
        "steps": [
            _py("uat_exit_criteria.py", "完成準則評估", {"cases": "{{cases}}", "defects": "{{defects}}", "round": "{{round}}", "map": "{{map}}"}),
            _py("defect_known_issues.py", "已知問題清單 (Word)", {"defects": "{{defects}}", "map": "{{map}}"}),
            _py("go_nogo_pack.py", "Go / No-Go 資料包 (Word)", {
                "criteria": "{{step1}}", "defects": "{{defects}}", "risks": "{{risks}}", "migration": "{{migration}}", "project": "{{project}}",
                "map": "{{map}}",
            }),
        ],
    },
]


def upgrade_saved(workflows: list[dict]) -> list[dict]:
    """舊版預載流程冇參數設定：步驟冇改過就換上新版，用戶自訂嘅照舊。"""
    fresh = {w["id"]: w for w in DEFAULT_WORKFLOWS}
    out = []
    for w in workflows:
        new = fresh.get(w.get("id"))
        same = new and "inputs" not in w and [s.get("filename") for s in w.get("steps", [])] == [s["filename"] for s in new["steps"]]
        out.append(new if same else w)
    return out


# ---------- 記住用戶填過嘅值 ----------

def load_values(wf_id: str, project: str) -> dict:
    """只攞呢個項目自己填過嘅值；唔可以用其他項目嘅（例如上個月嘅銀行結餘）。"""
    return read_json(VALUES_PATH, {}).get(wf_id, {}).get("projects", {}).get(project) or {}


def save_values(wf_id: str, project: str, values: dict) -> None:
    data = read_json(VALUES_PATH, {})
    rec = data.setdefault(wf_id, {})
    rec.setdefault("projects", {})[project] = values
    rec.pop("last", None)  # 舊版會跨項目帶值，已停用
    write_json(VALUES_PATH, data)


def forget_values(wf_id: str) -> None:
    data = read_json(VALUES_PATH, {})
    if data.pop(wf_id, None) is not None:
        write_json(VALUES_PATH, data)


# ---------- 參數引用 ----------

class RefError(ValueError):
    pass


def is_ref(value) -> bool:
    return bool(REF.match(str(value or "").strip()))


def _pick(files: list[Path], pattern: str, want_folder: bool, no: int) -> tuple[str, str]:
    hits = [f for f in files if not pattern or fnmatch.fnmatch(f.name.casefold(), pattern.casefold())]
    if not hits:
        raise RefError(f"第 {no} 步冇產生" + (f"符合 {pattern} 嘅檔案" if pattern else "任何檔案"))
    if want_folder:
        return str(hits[0].parent), ""
    hits.sort(key=lambda f: f.suffix.lower() not in TABLE_EXT)
    note = f"用咗第 {no} 步嘅 {hits[0].name}" + (f"（仲有 {len(hits) - 1} 個輸出）" if len(hits) > 1 else "")
    return str(hits[0]), note


def resolve_ref(value: str, inputs: dict, steps: list[dict], at: int, want_folder: bool = False) -> tuple[str, str]:
    """將 {{...}} 換做實際值。steps 係執行狀態；at 係目前步驟（由 1 開始）。回傳（值, 備註）。"""
    m = REF.match(str(value or "").strip())
    if not m:
        return value, ""
    options = [x.strip() for x in m.group(1).split("|")]
    for i, opt in enumerate(options):
        name, _, pattern = opt.partition(":")
        name, pattern = name.strip(), pattern.strip()
        if name == "prev":
            done = [s for s in steps[: at - 1] if s["status"] == "ok" and s["files"]]
            if done:
                return _pick(done[-1]["files"], pattern, want_folder, done[-1]["no"])
            raise RefError("之前未有步驟產生檔案")
        step = STEP.match(name)
        if step:
            no = int(step.group(1))
            if not 1 <= no < at:
                raise RefError(f"第 {at} 步唔可以用第 {no} 步嘅輸出")
            s = steps[no - 1]
            if s["status"] == "ok":
                return _pick(s["files"], pattern, want_folder, no)
            if s["status"] == "skipped" and i + 1 < len(options):
                continue  # 用戶略過嗰步，先可以用後備；出錯就唔可以靜靜雞換檔
            raise RefError(f"要用第 {no} 步嘅輸出，但嗰步" + ("冇執行" if s["status"] == "skipped" else "係 VBA，要自己喺 Excel 做" if s["status"] == "manual" else "未成功"))
        if name in inputs:
            return inputs[name], ""
        raise RefError(f"唔識得 {{{{{name}}}}}")
    raise RefError("冇可以用嘅檔案")


def preview_ref(value: str, inputs: dict) -> tuple[str, bool]:
    """執行前檢查用：回傳（值, 係咪要等上一步先有）。有後備共用檔就用佢代替檢查。"""
    m = REF.match(str(value or "").strip())
    if not m:
        return value, False
    for opt in m.group(1).split("|"):
        name = opt.partition(":")[0].strip()
        if name in inputs:
            return inputs[name], False
    return "", True


def empty_inputs(params: dict, inputs: dict) -> list[str]:
    """呢步用到、但冇填嘅共用檔案。"""
    out = []
    for v in params.values():
        m = REF.match(str(v or "").strip())
        if m:
            names = [x.partition(":")[0].strip() for x in m.group(1).split("|")]
            if all(n in inputs for n in names) and not any(inputs[n] for n in names):
                out += names
    return out


# ---------- 執行 ----------

_LOCK = threading.Lock()
RUNS: dict[str, dict] = {}


def active_run():
    return next((r for r in RUNS.values() if r["status"] == "running"), None)


def public_state(run: dict) -> dict:
    steps = [{k: v for k, v in s.items() if k not in ("files", "tool", "params")} for s in run["steps"]]
    return {k: v for k, v in run.items() if k not in ("steps", "inputs")} | {"steps": steps}


def start(wf: dict, steps: list[dict], inputs: dict, stop_on_error: bool, execute, on_done=None) -> dict:
    """steps：[{no, title, kind, enabled, note, tool, params}]。execute(tool, params, run_id) 回傳 run_python_file 嘅結果。"""
    run = {
        "id": uuid.uuid4().hex, "workflow": wf["id"], "title": wf["title"], "status": "running", "cancel": False,
        "stop_on_error": stop_on_error, "message": "", "inputs": inputs,
        "steps": [{
            "no": s["no"], "title": s["title"], "kind": s["kind"], "tool": s.get("tool"), "params": s.get("params", {}),
            "status": "manual" if s["kind"] == "vba" else "pending" if s["enabled"] else "skipped",
            "note": s.get("note", ""), "run_id": "", "duration": 0, "stdout": "", "command": "", "outputs": [], "files": [],
        } for s in steps],
    }
    with _LOCK:
        if active_run():
            raise RuntimeError("已經有流程執行緊，請等佢完成")
        RUNS[run["id"]] = run
        for old in list(RUNS)[:-KEEP_RUNS]:
            RUNS.pop(old, None)
    threading.Thread(target=_run, args=(run, execute, on_done), daemon=True).start()
    return run


def _run(run: dict, execute, on_done) -> None:
    try:
        for s in run["steps"]:
            if s["status"] != "pending":
                continue
            failed = any(x["status"] == "error" for x in run["steps"])
            if run["cancel"] or (failed and run["stop_on_error"]):
                s.update(status="blocked", note="已停止，冇執行")
                continue
            try:
                _run_step(run, s, execute)
            except Exception as e:  # 一步出事唔可以令成個流程永遠「執行中」
                s.update(status="error", note=f"執行唔到：{e}")
    finally:
        done = [s for s in run["steps"] if s["status"] == "ok"]
        bad = [s for s in run["steps"] if s["status"] == "error"]
        manual = sum(s["status"] == "manual" for s in run["steps"])
        msg = f"成功 {len(done)} 步"
        if bad:
            msg += f"，失敗 {len(bad)} 步（第 {'、'.join(str(s['no']) for s in bad)} 步）"
        if run["cancel"]:
            msg += "，已手動停止"
        if manual:
            msg += f"；另有 {manual} 個 VBA 步驟要喺 Excel 執行"
        run["message"] = msg
        run["status"] = "failed" if bad else "cancelled" if run["cancel"] else "done"
        if on_done:
            on_done(run)


def _run_step(run: dict, s: dict, execute) -> None:
    params, notes = {}, []
    for name, value in s["params"].items():
        try:
            params[name], note = resolve_ref(value, run["inputs"], run["steps"], s["no"], want_folder=name == "folder")
        except RefError as e:
            s.update(status="error", note=str(e))
            return
        if note:
            notes.append(note)
    s.update(status="running", run_id=uuid.uuid4().hex, note="；".join(notes))
    r = execute(s["tool"], params, s["run_id"])
    text = "\n".join(x for x in (r["stdout"].strip(), r["stderr"].strip()) if x)
    s.update(
        status="ok" if r["ok"] else "error", duration=r["duration"], stdout=text[-20000:],
        command=r["command"], outputs=r["new_outputs"], files=r["new_paths"], missing_module=r["missing_module"],
    )
