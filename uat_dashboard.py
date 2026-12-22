"""UAT 項目主頁數字：通過率、未關閉缺陷、欠缺證據。

結果 / 狀態 / 嚴重程度嘅寫法同 store 入面 UAT 工具（例如 uat_exit_criteria.py）一致，兩邊數字先會對得上。
"""
import re
from pathlib import Path

import pandas as pd

from input_checker import parse_map

ALIAS = {
    "Case ID": "個案編號|測試個案編號|Test Case ID|TC ID|Case No", "Result": "結果|測試結果", "Module": "模組|功能模組",
    "Round": "輪次|Cycle", "Title": "標題|名稱|Summary", "Tester": "測試員|Tested By", "Defect ID": "缺陷編號|Bug ID|Issue Key",
    "Severity": "嚴重程度", "Status": "狀態", "Owner": "負責人|Assignee",
}
RESULTS = ("通過", "失敗", "阻塞", "未執行")
SEVERITIES = ("Critical", "High", "Medium", "Low")
LIST_LIMIT = 50


class DashboardError(ValueError):
    pass


def txt(v) -> str:
    if v is None or pd.isna(v):
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()


def verdict(v) -> str:
    s = txt(v).casefold()
    if s in ("pass", "passed", "ok", "通過", "合格", "p"):
        return "通過"
    if s in ("fail", "failed", "失敗", "不合格", "f"):
        return "失敗"
    if s in ("blocked", "block", "阻塞", "受阻"):
        return "阻塞"
    return "未執行"


def is_closed(v) -> bool:
    return txt(v).casefold() in ("closed", "done", "verified", "關閉", "已關閉", "完成", "已完成")


def severity(v) -> str:
    s = txt(v).casefold()
    for name, words in (("Critical", "critical|blocker|嚴重|致命|1"), ("High", "high|major|高|2"), ("Medium", "medium|normal|中|3"), ("Low", "low|minor|trivial|低|4")):
        if s in words.split("|"):
            return name
    return "未分級"


def read_table(path: Path, need: list[str], extra: list[str], mapping: dict) -> pd.DataFrame:
    if not path.is_file():
        raise DashboardError(f"搵唔到檔案：{path.name}")
    try:
        if path.suffix.lower() in (".csv", ".txt"):
            for enc in ("utf-8-sig", "cp950", "gb18030"):
                try:
                    df = pd.read_csv(path, dtype=str, encoding=enc)
                    break
                except UnicodeDecodeError:
                    continue
            else:
                raise DashboardError(f"{path.name} 讀唔到文字編碼，請另存為 UTF-8 CSV")
        else:
            df = pd.read_excel(path, dtype=object)
    except PermissionError as e:
        raise DashboardError(f"{path.name} 開唔到，可能喺 Excel 開緊") from e
    except DashboardError:
        raise
    except Exception as e:
        raise DashboardError(f"{path.name} 開唔到，可能有密碼、已損壞，或者唔係 Excel / CSV") from e
    df = df.dropna(how="all").reset_index(drop=True)
    low = {txt(c).casefold(): c for c in reversed(df.columns)}
    out, missing = pd.DataFrame(index=df.index), []
    for name in [*need, *extra]:
        options = [mapping[name]] if name in mapping else [name, *ALIAS.get(name, "").split("|")]
        hit = next((low[o.casefold()] for o in options if o.casefold() in low), None)
        if hit is not None:
            out[name] = df[hit].map(txt)
        elif name in need:
            missing.append(name)
        else:
            out[name] = ""
    if missing:
        raise DashboardError(f"{path.name} 欠缺欄位：{'、'.join(missing)}。現有：{'、'.join(txt(c) for c in df.columns)}")
    return out


def _round_key(r: str):
    n = re.search(r"\d+", r)
    return (int(n.group()) if n else -1, r)


def _evidence(folder: Path) -> dict[str, bool]:
    """個案資料夾名 -> 有冇證據檔（同 uat_evidence_gaps.py 一樣，任何一層都得）。"""
    found: dict[str, bool] = {}
    for d in folder.rglob("*"):
        if d.is_dir():
            has = any(f.is_file() and f.name != "證據說明.txt" and f.stat().st_size for f in d.rglob("*"))
            found[d.name.casefold()] = found.get(d.name.casefold(), False) or has
    return found


def _pct(a: int, b: int):
    return round(a / b * 100, 1) if b else None


def build(cases: Path | None, defects: Path | None, evidence: Path | None, mapping: str = "", round_: str = "") -> dict:
    """每部分獨立：一個檔讀唔到只會顯示嗰部分嘅錯誤。"""
    m = parse_map(mapping)
    out = {"cases": None, "defects": None, "evidence": None, "errors": [], "rounds": []}
    c = None
    if cases:
        try:
            c = read_table(cases, ["Case ID", "Result"], ["Module", "Round", "Title", "Tester"], m)
            c = c[c["Case ID"] != ""]
            out["rounds"] = sorted({r for r in c["Round"] if r}, key=_round_key)
            if round_ and round_ in out["rounds"]:
                c = c[c["Round"] == round_]
            elif out["rounds"]:  # 冇揀輪次：每個個案只計最新一輪
                c = c.assign(_k=c["Round"].map(_round_key)).sort_values("_k", kind="stable").drop_duplicates("Case ID", keep="last").sort_index()
            c = c.assign(v=c["Result"].map(verdict))
            n = {r: int((c["v"] == r).sum()) for r in RESULTS}
            ran = len(c) - n["未執行"]
            mods = []
            for name, g in c.groupby(c["Module"].replace("", "（未分模組）"), sort=True):
                k = {r: int((g["v"] == r).sum()) for r in RESULTS}
                mods.append({"module": name, "total": len(g), **k, "pass_rate": _pct(k["通過"], len(g) - k["未執行"])})
            todo = c[c["v"].isin(["失敗", "阻塞"])]
            out["cases"] = {
                "file": cases.name, "total": len(c), "counts": n, "executed": ran,
                "exec_rate": _pct(ran, len(c)), "pass_rate": _pct(n["通過"], ran), "modules": mods,
                "attention": todo[["Case ID", "Title", "Module", "Tester", "v"]].head(LIST_LIMIT).to_dict("records"), "attention_total": len(todo),
            }
        except DashboardError as e:
            out["errors"].append(f"執行表：{e}")
    if defects:
        try:
            d = read_table(defects, ["Defect ID", "Severity", "Status"], ["Title", "Module", "Owner"], m)
            d = d[d["Defect ID"] != ""]
            op = d[~d["Status"].map(is_closed).astype(bool)]
            op = op.assign(s=op["Severity"].map(severity))
            order = [*SEVERITIES, "未分級"]
            sev = {s: int((op["s"] == s).sum()) for s in order}
            top = op.assign(_k=op["s"].map(order.index)).sort_values("_k", kind="stable")
            out["defects"] = {
                "file": defects.name, "total": len(d), "open": len(op), "severity": sev,
                "attention": top[["Defect ID", "Title", "s", "Status", "Owner"]].head(LIST_LIMIT).to_dict("records"),
            }
        except DashboardError as e:
            out["errors"].append(f"缺陷清單：{e}")
    if evidence:
        if not evidence.is_dir():
            out["errors"].append(f"證據資料夾：搵唔到 {evidence.name}")
        elif c is not None and out["cases"]:
            have = _evidence(evidence)
            need = c[c["v"].isin(["通過", "失敗"])]
            miss = [x for x in need["Case ID"] if not have.get(re.sub(r'[\\/:*?"<>|]+', "_", x).casefold())]
            out["evidence"] = {"needed": len(need), "missing": len(miss), "list": miss[:LIST_LIMIT]}
    return out
