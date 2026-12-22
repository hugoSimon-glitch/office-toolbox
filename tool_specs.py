"""每個工具要準備咩工作表、咩欄位（資料：tool_specs.json，key 係 py:<檔名> 或 vba:<模組檔名>）。"""
import json
from pathlib import Path

SPEC_PATH = Path(__file__).resolve().parent / "tool_specs.json"
NEED = {"must": "必須", "optional": "可選", "either": "同其他來源揀一樣"}
_cache = {"mtime": None, "data": {}}


def load_specs() -> dict:
    mtime = SPEC_PATH.stat().st_mtime_ns if SPEC_PATH.exists() else None
    if mtime != _cache["mtime"]:
        _cache["data"] = json.loads(SPEC_PATH.read_text(encoding="utf-8")) if mtime else {}
        _cache["mtime"] = mtime
    return _cache["data"]


def get_spec(kind: str, stem: str):
    """kind = "py" / "vba"；未有規格就回傳 None（介面會標明係自動估計）。"""
    return load_specs().get(f"{kind}:{stem}")


def field_label(f: dict) -> str:
    return (f"{f['col']} 欄 " if f.get("col") else "") + f["name"]


def summary(spec: dict) -> str:
    """卡片用嘅一行摘要：工作表名 + 必填欄。"""
    parts = []
    for s in spec["sheets"]:
        if s["kind"] == "none":
            return s.get("note") or "唔使準備工作表"
        if s["kind"] in ("file", "folder") and not s.get("fields"):
            text = s.get("note") or s["sheet"]
        else:
            text = s["sheet"].split("（名稱任意）")[0]
            if s.get("auto"):
                text += "（自動建立）"
            must = [field_label(f) for f in s.get("fields", []) if f["required"]]
            if must:
                text += "：" + "、".join(must)
        if s.get("param"):
            text = f"{s['param']} → {text}"
        if s.get("need") in ("optional", "either") and not s.get("auto"):
            text += f"（{NEED[s['need']]}）"
        parts.append(text)
    return "；".join(parts)


def to_markdown(spec: dict) -> str:
    """說明文件用嘅表格。"""
    cell = lambda x: str(x).replace("|", "\\|").replace("\n", " ")
    L = ["## 要準備嘅工作表同欄位對照", ""]
    for i, s in enumerate(spec["sheets"], 1):
        if s["kind"] == "none":
            L += [s.get("note") or "唔使準備工作表", ""]
            continue
        tags = [f"參數 `{s['param']}`"] if s.get("param") else []
        tags.append("自動建立" if s.get("auto") else NEED.get(s.get("need"), "必須"))
        L.append(f"**{i}. {s['sheet']}**（{'，'.join(tags)}）")
        if s.get("note"):
            L.append(f"- {s['note']}")
        if s.get("fields"):
            L += ["", "| 欄位 | 必填 | 亦認得 / 改欄名參數 |", "| --- | --- | --- |"]
            for f in s["fields"]:
                other = "、".join(f.get("aliases", [])) or (f"`{f['option']}`" if f.get("option") else "-")
                L.append(f"| {cell(field_label(f))} | {'標題已建立' if s.get('auto') and not f['required'] else '必填' if f['required'] else '可選'} | {cell(other)} |")
        L.append("")
    if spec.get("remap"):
        L += [f"**唔同名點算**：{spec['remap']}", ""]
    return "\n".join(L)
