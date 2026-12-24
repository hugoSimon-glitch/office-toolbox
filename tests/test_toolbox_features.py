#!/usr/bin/env python3
"""測試項目資料夾、執行前檢查、範本、時限、工作流同 UAT 主頁（唔會改到你嘅資料）。

    python tests/test_toolbox_features.py

會將程式抄去暫存資料夾再測試，完咗自動刪除；唔會連外網。
"""
import io
import os
import shutil
import subprocess
import sys
import tempfile
import time
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SKIP = shutil.ignore_patterns(".git", ".venv", "portable", "__pycache__", "data_in", "data_out", "backups", "projects", "Output_PDFs",
                              "workflow_values.json", "param_presets.json", "run_history.json", "usage_stats.json", "config.json")
failures = []


def check(name, good, detail=""):
    print(f"{'PASS' if good else 'FAIL'}  {name}{'' if good else f'  -> {detail}'}")
    if not good:
        failures.append(name)


def main():
    if hasattr(sys.stdout, "reconfigure"):  # 繁中 Windows 用 cp950，印唔到「嘅」
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    tmp = Path(tempfile.mkdtemp(prefix="toolbox_test_"))
    try:
        shutil.copytree(ROOT, tmp / "app", ignore=SKIP)
        os.chdir(tmp / "app")
        sys.path.insert(0, str(tmp / "app"))
        run_tests(tmp / "app")
    finally:
        os.chdir(ROOT)
        shutil.rmtree(tmp, ignore_errors=True)
    print(f"\n{'全部通過' if not failures else f'{len(failures)} 項失敗：' + '、'.join(failures)}")
    sys.exit(1 if failures else 0)


def run_tests(base: Path):
    import pandas as pd
    from openpyxl import load_workbook

    import app as hub

    assert hub.BASE_DIR == base, "測試必須喺暫存副本執行"
    c = hub.app.test_client()
    get = lambda u: c.get(u).get_json()
    post = lambda u, j=None: c.post(u, json=j or {}).get_json()
    tool = {Path(t["path"]).stem: t["id"] for t in get("/api/store")["tools"]}
    frame = lambda d, name, where=None: pd.DataFrame(d).to_excel((where or hub.DATA_IN_DIR) / name, index=False)

    # ---- 項目資料夾
    r = post("/api/projects", {"name": "ERP UAT: 第 2 輪?", "type": "uat"})
    check("開新項目會自動轉過去", r["ok"] and r["active"] == "ERP UAT_ 第 2 輪_", r)
    check("項目有自己嘅資料夾", "projects" in r["data_in"] and Path(r["data_in"]).is_dir(), r["data_in"])
    check("唔可以開同名項目", not post("/api/projects", {"name": "erp uat: 第 2 輪?"})["ok"])
    check("唔接受走出資料夾嘅名", ".." not in hub.projects.folder_name("../../x") and "/" not in hub.projects.folder_name("a/b"))
    check("Windows 保留字會改名", hub.projects.folder_name("CON") == "_CON")
    c.post("/api/files/upload", data={"files": (io.BytesIO(b"x"), "only_uat.csv")})
    check("上傳去咗項目資料夾", (Path(r["data_in"]) / "only_uat.csv").exists())
    r = post("/api/projects/active", {"id": "default"})
    check("轉返預設就見唔到項目檔案", "only_uat.csv" not in [f["name"] for f in get("/api/files")["data_in"]])

    # ---- 範本
    r = c.get(f"/api/samples/py/{tool['uat_exit_criteria']}")
    zf = zipfile.ZipFile(io.BytesIO(r.data))
    check("兩個輸入檔嘅範本包成 ZIP", sorted(zf.namelist()) == ["uat_exit_criteria_cases_範本.xlsx", "uat_exit_criteria_defects_範本.xlsx"], zf.namelist())
    ws = load_workbook(io.BytesIO(zf.read("uat_exit_criteria_cases_範本.xlsx"))).active
    check("範本有齊欄名", [x.value for x in ws[1]] == ["Case ID", "Result", "Priority", "Module", "Evidence", "Round"], [x.value for x in ws[1]])
    bad = []
    for stem, tid in tool.items():
        for s in hub._samples_for("py", tid)[1]:
            if s["filename"].endswith(".xlsx"):
                load_workbook(io.BytesIO(s["data"]))
        info = get(f"/api/store/{tid}")["tool"]
        if info["has_sample"] != (c.get(f"/api/samples/py/{tid}").status_code == 200):
            bad.append(stem)
    check("全部 Python 工具嘅範本都開到", not bad, bad[:5])
    bad = [m["id"] for m in get("/api/vba")["modules"] if hub.has_sample(hub.get_spec("vba", Path(m["filename"]).stem)) and c.get(f"/api/samples/vba/{m['id']}").status_code != 200]
    check("全部 VBA 模組嘅範本都開到", not bad, bad[:5])

    # ---- 執行前檢查
    chk = lambda stem, **p: post(f"/api/store/{tool[stem]}/check", {"params": p})
    r = chk("uat_exit_criteria")
    check("未揀檔案會提示", not r["ok"] and len(r["items"]) == 2, r)
    frame({"個案編號": ["T1", "T2"], "判定": ["Pass", "Fail"]}, "cases_zh.xlsx")
    frame({"Defect ID": ["D1"], "Severity": ["High"], "Status": ["Open"]}, "defects.xlsx")
    r = chk("uat_exit_criteria", cases="cases_zh.xlsx", defects="defects.xlsx")
    item = r["items"][0]
    check("認得中文別名，只報欠 Result", [m["name"] for m in item["missing"]] == ["Result"] and r["map_param"] == "map", r)
    check("對應欄名後通過", chk("uat_exit_criteria", cases="cases_zh.xlsx", defects="defects.xlsx", map="Result=判定")["ok"])
    r = post(f"/api/store/{tool['uat_exit_criteria']}/run", {"params": {"cases": "cases_zh.xlsx", "defects": "defects.xlsx", "map": "Result=判定"}})
    check("檢查通過後真係行得到", r["ok"], r["stderr"] + r["stdout"])
    frame({"Doc": ["J1", "J1"], "Debit": [5, 0], "Credit": [0, 5]}, "je_doc.xlsx")
    r = chk("je_balance_check", input="je_doc.xlsx")
    check("用欄名參數嘅工具會指明改邊個參數", r["items"][0]["missing"][0]["fix"] == {"mode": "option", "param": "journal_col"}, r)
    check("改咗參數就通過", chk("je_balance_check", input="je_doc.xlsx", journal_col="Doc")["ok"])
    frame({"Journal No": ["J1"], "Net": [0]}, "je_net.xlsx")
    check("填 --amount-col 就唔再要 Debit / Credit", chk("je_balance_check", input="je_net.xlsx", amount_col="Net")["ok"])
    pd.DataFrame([["報表", None], ["", None], ["Case ID", "Result"], ["T1", "Pass"]]).to_excel(hub.DATA_IN_DIR / "title.xlsx", index=False, header=False)
    r = chk("uat_exit_criteria", cases="title.xlsx", defects="defects.xlsx")
    check("標題唔喺第 1 列會指出", "第 3 列" in r["items"][0]["message"], r)
    (hub.DATA_IN_DIR / "broken.xlsx").write_bytes(b"not excel")
    check("壞檔有清楚訊息", "開唔到" in chk("uat_exit_criteria", cases="broken.xlsx", defects="defects.xlsx")["items"][0]["message"])
    check("搵唔到檔案有清楚訊息", "搵唔到" in chk("uat_exit_criteria", cases="nope.xlsx", defects="defects.xlsx")["items"][0]["message"])

    # ---- 範本放入輸入夾之後，欄名檢查要通過（全部有範本嘅工具）
    bad = []
    for stem, tid in tool.items():
        saved = post(f"/api/samples/py/{tid}/save")
        if not saved["ok"]:
            continue
        params = {p["flag"]: p["name"] for p in get(f"/api/store/{tid}")["tool"]["params"]}
        values = {params[s["flag"]]: s["name"] for s in saved["saved"] if s["flag"] in params and not s["folder"]}
        for i in post(f"/api/store/{tid}/check", {"params": values})["items"]:
            if i["name"] in values and i["status"] == "error":
                bad.append(f"{stem} {i['param']} {i['message']}")
    check("自己產生嘅範本全部通過自己嘅檢查", not bad, bad[:6])

    deep = hub.DATA_IN_DIR / "deep" / "amy"
    deep.mkdir(parents=True)
    frame({"Case ID": ["T1"], "Round": ["R1"], "Result": ["Pass"]}, "a.xlsx", deep)
    frame({"Case ID": ["T1"], "Round": ["R1"], "Result": [""]}, "m1.xlsx")
    r = chk("uat_merge_results", master="m1.xlsx", folder="deep")
    check("結果檔喺子資料夾都搵到", r["ok"], r)
    frame({"Case ID": ["T1"], "Round": ["R1"]}, "b.xlsx", deep)
    r = chk("uat_merge_results", master="m1.xlsx", folder="deep")
    check("子資料夾入面欠欄嘅檔案會指出", not r["ok"] and "amy/b.xlsx" in r["items"][1]["message"], r)
    frame({"X": [1]}, "form.xlsx")
    frame({"Accounts": ["Cash"]}, "lists.xlsx")
    check("清單喺另一個檔案就唔要求 Lists 工作表", chk("add_dropdowns", file="form.xlsx", lists_file="lists.xlsx", rule="A2:A9=Accounts")["ok"])
    check("冇另一個清單檔就要有 Lists 工作表", "Lists" in str(chk("add_dropdowns", file="form.xlsx", rule="A2:A9=Accounts")["items"]) and not chk("add_dropdowns", file="form.xlsx", rule="A2:A9=Accounts")["ok"])

    # ---- 時限
    tid = tool["je_balance_check"]
    check("時限有上下限", c.patch(f"/api/store/{tid}/timeout", json={"seconds": 5}).status_code == 400)
    c.patch(f"/api/store/{tid}/timeout", json={"seconds": 900})
    r = post(f"/api/store/{tid}/run", {"params": {"input": "je_doc.xlsx", "journal_col": "Doc"}})
    check("執行時用工具自己嘅時限", r["timeout"] == 900 and r["ok"], r)

    # ---- 工作流
    def run_flow(wf, body):
        r = post(f"/api/workflows/{wf}/run", body)
        if not r["ok"]:
            return r
        for _ in range(600):
            s = get(f"/api/workflow-runs/{r['run']['id']}")["run"]
            if s["status"] != "running":
                return s
            check_busy.append(post("/api/projects/active", {"id": "default"})["ok"])
            time.sleep(0.1)
        return s

    check_busy = []
    frame({"Journal No": ["J1", "J1"], "Debit": ["100 ", 0], "Credit": [0, 100]}, "je.xlsx")
    s = run_flow("wf_month_end", {"inputs": {"journal": "je.xlsx"}})
    st = [x["status"] for x in s["steps"]]
    check("月結流程 4 個 Python 步驟成功，VBA 標明人手做", st == ["ok"] * 4 + ["manual"], [(x["status"], x["note"], x["stdout"][-300:]) for x in s["steps"]])
    check("第 2 步用咗第 1 步嘅輸出", s["steps"][0]["outputs"][0] in s["steps"][1]["command"], s["steps"][1]["command"])
    check("執行期間唔可以轉項目", check_busy and not any(check_busy), check_busy)
    form = get("/api/workflows/wf_month_end/form")
    check("記住上次填嘅檔案", form["inputs"][0]["value"] == "je.xlsx")
    check("流程執行有紀錄", get("/api/overview")["history"][0]["kind"] == "流程")

    r = post("/api/workflows/wf_month_end/run", {"inputs": {"journal": "nope.xlsx"}})
    check("執行前發現檔案唔存在就唔開始", not r["ok"] and r["problems"], r)
    r = post("/api/workflows/wf_month_end/run", {"inputs": {}})
    check("未填共用檔案只提示一次", len(r["problems"]) == 1, r)
    wf = post("/api/workflows", {"title": "錯誤測試", "steps": [
        {"kind": "py", "id": "x", "filename": "je_balance_check.py", "label": "a"},
        {"kind": "py", "id": "y", "filename": "format_accounting.py", "label": "b"}]})["workflow"]["id"]
    steps = {"1": {"params": {"input": "je_doc.xlsx"}}, "2": {"params": {"input": "je.xlsx"}}}
    s = run_flow(wf, {"steps": steps, "force": True})
    check("第 1 步出錯，第 2 步唔會行", [x["status"] for x in s["steps"]] == ["error", "blocked"], s)
    s = run_flow(wf, {"steps": steps, "force": True, "stop_on_error": False})
    check("揀咗唔停就會繼續", [x["status"] for x in s["steps"]] == ["error", "ok"], s)
    steps["2"]["params"]["input"] = "{{step1}}"
    s = run_flow(wf, {"steps": steps, "force": True, "stop_on_error": False})
    check("依賴失敗步驟嘅步驟唔會用錯檔", [x["status"] for x in s["steps"]] == ["error", "error"] and "未成功" in s["steps"][1]["note"], s)
    saved_flows = hub.read_json(hub.WORKFLOWS_PATH, [])
    check("檔名唔會寫入會上傳 GitHub 嘅 workflows.json", "je_doc" not in str(saved_flows))
    s = run_flow("wf_month_end", {"inputs": {"journal": "je.xlsx"}, "steps": {"3": {"params": {"password": "SECRET123"}}}})
    guard = hub.flows.active_run
    hub.flows.active_run = lambda: {"id": "x"}
    try:
        codes = [c.post("/api/drafts/run", json={"name": "t.py", "code": "print(1)"}).status_code, c.post("/api/settings/clear-data-out").status_code,
                 c.delete("/api/files/data_out/none.xlsx").status_code, c.get("/api/files").status_code]
    finally:
        hub.flows.active_run = guard
    check("流程執行期間唔可以行草稿或者清輸出夾", codes == [409, 409, 409, 200], codes)
    check("密碼唔會儲存", "SECRET123" not in hub.flows.VALUES_PATH.read_text(encoding="utf-8"))

    # ---- UAT
    box = get("/api/uat/toolbox")
    check("8 個階段、240 個 UAT 工具", len(box["stages"]) == 8 and len(box["items"]) >= 240, [(x["id"], x["py"], x["vba"]) for x in box["stages"]])
    post("/api/projects", {"name": "新月份", "type": "month"})
    form = get("/api/workflows/wf_month_end/form")
    check("新項目唔會帶入其他項目填過嘅值", form["inputs"][0]["value"] == "" and "je.xlsx" not in str(form["steps"]), form["inputs"])
    post("/api/projects", {"name": "UAT 測試", "type": "uat"})
    frame({"Case ID": ["T1", "T2", "T3", "T1", "T2", "T3"], "Round": ["R1"] * 3 + ["R2"] * 3, "Module": ["AP", "AP", "GL"] * 2,
           "Result": ["Fail", "Pass", "Pass", "Pass", "", ""], "Defect ID": ["D1", "", "", "", "", ""]}, "master.xlsx")
    frame({"Defect ID": ["D1", "D2", "D3"], "Title": ["a", "b", "c"], "Severity": ["Critical", "High", "Low"], "Status": ["Closed", "Open", "Deferred"],
           "Created": ["2026-12-01"] * 3}, "defects.xlsx")
    results = hub.DATA_IN_DIR / "results"
    results.mkdir()
    frame({"Case ID": ["T2", "T3"], "Round": ["R2", "R2"], "Result": ["Fail", "Pass"]}, "amy.xlsx", results)
    ev = hub.DATA_IN_DIR / "evidence" / "R2" / "AP" / "T1"
    ev.mkdir(parents=True)
    (ev / "1.png").write_bytes(b"x")
    st = post("/api/uat/status", {"cases": "master.xlsx", "defects": "defects.xlsx", "evidence": "evidence"})["status"]
    check("主頁只計最新一輪", st["cases"]["counts"] == {"通過": 1, "失敗": 0, "阻塞": 0, "未執行": 2} and st["cases"]["pass_rate"] == 100.0, st["cases"])
    check("未關閉缺陷分級", st["defects"]["open"] == 2 and st["defects"]["severity"]["High"] == 1 and st["defects"]["severity"]["Critical"] == 0, st["defects"])
    check("證據檢查", st["evidence"] == {"needed": 1, "missing": 0, "list": []}, st["evidence"])
    form = get("/api/workflows/uat_daily/form")
    check("流程自動帶入項目檔案", [i["value"] for i in form["inputs"]] == ["master.xlsx", "", "defects.xlsx", "evidence"], form["inputs"])
    s = run_flow("uat_daily", {"inputs": {"cases": "master.xlsx", "results": "results", "defects": "defects.xlsx", "evidence": "evidence"}})
    check("每日收工 5 步全部成功", s.get("status") == "done" and [x["status"] for x in s["steps"]] == ["ok"] * 5, s.get("problems") or [(x["status"], x["note"], x["stdout"][-300:]) for x in s["steps"]])
    check("日報用合併後結果", "Merged" in s["steps"][4]["command"], s["steps"][4]["command"])
    merged = s["steps"][0]["outputs"][0]
    st = post("/api/uat/status", {"cases": merged, "defects": "defects.xlsx", "round": "R2"})["status"]
    check("合併後主頁更新", st["cases"]["counts"] == {"通過": 2, "失敗": 1, "阻塞": 0, "未執行": 0}, st)
    s = run_flow("uat_daily", {"inputs": {"cases": "master.xlsx", "defects": "defects.xlsx"}})
    check("冇結果夾就略過合併，改用主表", [x["status"] for x in s["steps"]] == ["skipped", "ok", "ok", "skipped", "ok"], s.get("problems") or [(x["status"], x["note"]) for x in s["steps"]])
    s = run_flow("uat_signoff", {"inputs": {"cases": merged, "defects": "defects.xlsx"}})
    check("簽收流程 3 步成功", s.get("status") == "done", s.get("problems") or [(x["status"], x["note"], x["stdout"][-300:]) for x in s["steps"]])
    out = pd.read_excel(hub.DATA_OUT_DIR / s["steps"][0]["outputs"][0]).set_index("準則")["實際"]
    check("簽收同主頁一樣只計最新一輪", out["通過率"] == "66.7%（2/3）" and out["執行率"] == "100.0%（3/3）", dict(out))
    run_tool = lambda stem, **p: post(f"/api/store/{tool[stem]}/run", {"params": p})
    r = run_tool("uat_exit_criteria", cases="master.xlsx", defects="defects.xlsx", round="r1")
    check("可以揀指定輪次", "輪次 r1（3 個個案）" in r["stdout"], r["stdout"] + r["stderr"])
    r = run_tool("uat_exit_criteria", cases="master.xlsx", defects="defects.xlsx", round="R9")
    check("冇嗰個輪次會報錯", not r["ok"] and "R1、R2" in r["stdout"] + r["stderr"], r)
    r = run_tool("uat_daily_report", cases="master.xlsx", defects="defects.xlsx")
    check("日報只計最新一輪", "完成率 1/3" in r["stdout"], r["stdout"] + r["stderr"])
    frame({"Case ID": ["T1", "T2"], "Result": ["Pass", "Fail"]}, "noround.xlsx")
    r = run_tool("uat_exit_criteria", cases="noround.xlsx", defects="defects.xlsx")
    check("冇 Round 欄照計全部", r["ok"] and "範圍" not in r["stdout"], r["stdout"] + r["stderr"])

    # UAT 頁轉咗檔案同欄名對照，流程要跟住轉
    frame({"個案號碼": ["T1", "T2"], "Round": ["R1", "R1"], "判定": ["Pass", "Fail"], "Defect ID": ["", "D2"], "個案名": ["a", "b"]}, "mapped.xlsx")
    post("/api/uat/status", {"cases": "mapped.xlsx", "defects": "defects.xlsx", "map": "Case ID=個案號碼;Result=判定;Title=個案名", "round": "R1"})
    form = get("/api/workflows/uat_signoff/form")
    check("UAT 頁轉檔後流程用新檔", form["inputs"][0]["value"] == "mapped.xlsx", form["inputs"])
    s = run_flow("uat_signoff", {"inputs": {"cases": "mapped.xlsx", "defects": "defects.xlsx"}, "steps": {str(x["no"]): {"params": {p["name"]: p["value"] for p in x["params"]}} for x in form["steps"]}})
    check("簽收流程用到 UAT 頁嘅欄名對照", s.get("status") == "done" and "判定" in s["steps"][0]["command"] and "R1" in s["steps"][0]["command"], s.get("problems") or [(x["status"], x["note"], x["stdout"][-300:]) for x in s["steps"]])
    results2 = hub.DATA_IN_DIR / "results2"
    results2.mkdir()
    frame({"個案號碼": ["T1"], "Round": ["R1"], "判定": ["Pass"]}, "ben.xlsx", results2)
    s = run_flow("uat_daily", {"inputs": {"cases": "mapped.xlsx", "results": "results2", "defects": "defects.xlsx"}})
    check("每日收工用到欄名對照（合併後都啱）", [x["status"] for x in s.get("steps", [])] == ["ok", "ok", "ok", "skipped", "ok"], s.get("problems") or [(x["status"], x["note"], x["stdout"][-300:]) for x in s["steps"]])
    r = post("/api/workflows/uat_start/run", {"inputs": {}})
    check("開工前檢查乜都冇填就唔會假裝成功", not r["ok"], r)
    frame({"Area": ["環境"], "Item": ["UAT server"], "Status": ["Done"]}, "check.xlsx")
    s = run_flow("uat_start", {"inputs": {"checklist": "check.xlsx"}})
    check("開工前檢查只行有檔案嗰步", [x["status"] for x in s["steps"]] == ["skipped"] * 4 + ["ok"], s.get("problems") or [(x["status"], x["note"]) for x in s["steps"]])
    frame({"X": [1]}, "wrong.xlsx")
    st = post("/api/uat/status", {"cases": "wrong.xlsx", "defects": "defects.xlsx"})["status"]
    check("一個檔有錯唔影響另一部分", st["cases"] is None and st["defects"]["open"] == 2 and "欠缺欄位" in st["errors"][0], st)
    r = post("/api/projects/remove", {"id": "UAT 測試"})
    check("移除項目會保留檔案", r["active"] == "default" and (base / r["kept_folder"] / "data_in" / "master.xlsx").exists(), r)

    # ---- 項目清單損壞
    index = hub.projects.INDEX_PATH
    index.write_text('{"items": [', encoding="utf-8")
    r = get("/api/projects")
    check("項目清單損壞都開到，並顯示警告", r["ok"] and r["active"] == "default" and "projects.json" in r["warning"], r)
    check("項目清單損壞時唔會覆寫個檔", not post("/api/projects", {"name": "新"})["ok"] and index.read_text(encoding="utf-8") == '{"items": [')
    p = subprocess.run([sys.executable, "-c", "import app; print('STARTED')"], capture_output=True, cwd=base)
    check("項目清單損壞都啟動到程式", b"STARTED" in p.stdout, p.stderr[-500:])


if __name__ == "__main__":
    main()
