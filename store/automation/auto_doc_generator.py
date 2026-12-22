"""
自動檢查 Store 內所有 Python 腳本用途並產生中文 Markdown 文件
輸出：store/DOCS.md、store/docs/*.md、workspace/data_out/STORE_DOCS.md
依賴：標準庫（使用 AST 靜態分析，免 API 費）
"""
import os
import sys
from pathlib import Path

ROOT = Path(os.environ.get("PYSTORE_ROOT", Path(__file__).resolve().parents[2]))
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from doc_analyzer import generate_store_docs


def main():
    result = generate_store_docs(base_dir=ROOT, write_files=True)
    print(f"自動檢查完成！共分析 {result['count']} 個 Python 腳本。")
    print(f"- 語法正常：{result['ok_count']} / {result['count']}")
    print(f"- 檢查提示：{result['warning_count']} 項")
    print(f"- 總覽文件：{result['doc_path']}")
    print(f"- 匯出副本：{result['export_path']}")
    print(f"- 個別說明：store/docs/（共 {len(result['per_script_files'])} 份）")

    for s in result["scripts"]:
        flag = "OK" if s["syntax_ok"] else "ERR"
        warn = f"（{len(s['warnings'])} 項提示）" if s["warnings"] else ""
        print(f"  [{flag}] {s['path']} {warn}")


if __name__ == "__main__":
    main()
