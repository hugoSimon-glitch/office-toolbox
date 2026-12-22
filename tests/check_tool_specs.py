#!/usr/bin/env python3
"""檢查每個 Python 工具同 VBA 模組都有列明工作表同欄位對照（tool_specs.json）。

    python tests/check_tool_specs.py

會報告：未有規格嘅工具、已刪除工具留低嘅規格、程式碼搵唔到嘅參數 / 工作表名 / 欄名，
以及程式有讀但規格漏咗嘅欄。有問題就以 exit code 1 結束。
"""
import json
import re
import sys
from pathlib import Path

BASE = Path(__file__).resolve().parents[1]
KINDS = {"none", "first", "all", "folder", "file", "named", "active", "selection"}


def check() -> list[str]:
    specs = json.loads((BASE / "tool_specs.json").read_text(encoding="utf-8"))
    files = {f"py:{p.stem}": p for p in (BASE / "store").rglob("*.py")}
    files |= {f"vba:{p.stem}": p for p in (BASE / "vba_store" / "store").rglob("*.bas")}
    bad = [f"{k}：未有規格，請喺 tool_specs.json 加返" for k in sorted(files.keys() - specs.keys())]
    bad += [f"{k}：工具已經唔存在，請刪除規格" for k in sorted(specs.keys() - files.keys())]
    for key in sorted(files.keys() & specs.keys()):
        code, is_py = files[key].read_text(encoding="utf-8", errors="replace"), key.startswith("py:")
        sheets = specs[key].get("sheets") or []
        if not sheets:
            bad.append(f"{key}：規格冇列明工作表（唔使準備都要寫明）")
        listed, notes = set(), " ".join(s.get("note", "") for s in sheets)
        for s in sheets:
            if s.get("kind") not in KINDS or not s.get("sheet"):
                bad.append(f"{key}：kind / sheet 唔正確")
                continue
            if s.get("param") and f'"{s["param"]}"' not in code:
                bad.append(f"{key}：程式冇參數 {s['param']}")
            if s["kind"] == "named" and not s["sheet"].startswith("（") and s["sheet"] not in code:
                bad.append(f"{key}：程式搵唔到工作表名「{s['sheet']}」")
            for f in s.get("fields", []):
                listed.add(f["name"])
                if f.get("option") and f'"{f["option"]}"' not in code:
                    bad.append(f"{key}：程式冇參數 {f['option']}")
                # 有欄位字母 = 按位置讀，標題文字只係說明
                if not f.get("col") and "……" not in f["name"] and not f["name"].startswith("（") and f["name"] not in code:
                    bad.append(f"{key}：程式搵唔到欄名「{f['name']}」")
        if is_py:
            # 直接寫死欄名嘅 read(a.xxx, "欄,欄?")
            used = {c.strip().rstrip("?") for m in re.findall(r'\bread\([^()"]+, "([^"{}]+)"', code) for c in m.split(",")}
        else:
            used = set(re.findall(r'(?<!Add)\bCol\(\w+, "([^"]+)"', code))
            used -= set(re.findall(r'AddCol\(\w+, "([^"]+)"', code))
        bad += [f"{key}：程式有讀「{c}」欄，但規格未列明" for c in sorted(used - listed) if c and c not in notes]
    return bad


if __name__ == "__main__":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    problems = check()
    print("\n".join(f"❌ {x}" for x in problems) or "✅ 全部工具都有列明工作表同欄位對照")
    sys.exit(1 if problems else 0)
