#!/usr/bin/env python3
"""Write a Chinese (zh-hk) Markdown data dictionary for a SQLite database (covers py_db_07).

Scans every table and view and writes:
  * 概覽: database file, size, date, table list with row counts
  * per table: columns (name, type, NOT NULL, default, primary key),
    foreign keys, indexes (unique or not, columns), row count,
    3 sample values per column (--no-samples to leave out, e.g. for
    personal data), and an empty "說明" column for you to fill in
  * views with their SQL
Output: <db name>_schema.md (UTF-8). Open in VS Code / Typora / Obsidian,
        or paste into Confluence / Notion.

Example
    python schema_to_markdown.py --db finance.db
    python schema_to_markdown.py --db finance.db --no-samples --out docs/finance_schema.md

Dependencies: sqlite3 (standard library)
"""
import argparse
import os
import sqlite3
from datetime import datetime
from pathlib import Path


def default_out(src, name):
    """Default output: PYSTORE_DATA_OUT when run from the toolbox, else next to the input."""
    return Path(os.environ.get("PYSTORE_DATA_OUT") or Path(src).parent) / name


def q(con, sql, args=()):
    return con.execute(sql, args).fetchall()


def esc(v, n=40):
    s = "" if v is None else str(v)
    s = s.replace("|", "\\|").replace("\n", " ")
    return s if len(s) <= n else s[: n - 1] + "…"


def main():
    ap = argparse.ArgumentParser(description="SQLite schema -> Markdown (zh-hk)")
    ap.add_argument("--db", required=True)
    ap.add_argument("--out")
    ap.add_argument("--no-samples", action="store_true")
    a = ap.parse_args()

    db = Path(a.db)
    con = sqlite3.connect(f"file:{db.resolve()}?mode=ro", uri=True)
    tables = [r[0] for r in q(con, "SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%' ORDER BY name")]
    views = q(con, "SELECT name, sql FROM sqlite_master WHERE type='view' ORDER BY name")
    counts = {t: q(con, f'SELECT COUNT(*) FROM "{t}"')[0][0] for t in tables}

    L = [f"# 資料庫結構說明：{db.name}", "",
         f"- 檔案：`{db}`", f"- 大小：{db.stat().st_size / 1024:,.1f} KB",
         f"- 產生時間：{datetime.now():%Y-%m-%d %H:%M}", f"- 資料表：{len(tables)} 個；檢視表：{len(views)} 個", "",
         "## 概覽", "", "| 資料表 | 行數 |", "| --- | ---: |"]
    L += [f"| [{t}](#{t.lower()}) | {counts[t]:,} |" for t in tables]
    for t in tables:
        cols = q(con, f'PRAGMA table_info("{t}")')
        fks = q(con, f'PRAGMA foreign_key_list("{t}")')
        idx = q(con, f'PRAGMA index_list("{t}")')
        L += ["", f"## {t}", "", f"行數：{counts[t]:,}", ""]
        hdr = "| 欄位 | 類型 | 必填 | 預設值 | 主鍵 |" + ("" if a.no_samples else " 樣本值 |") + " 說明 |"
        L += [hdr, "| " + " | ".join(["---"] * (hdr.count("|") - 1)) + " |"]
        for cid, name, typ, notnull, default, pk in cols:
            row = f"| `{name}` | {typ or '（未指定）'} | {'是' if notnull else ''} | {esc(default)} | {pk if pk else ''} |"
            if not a.no_samples:
                vals = [r[0] for r in q(con, f'SELECT DISTINCT "{name}" FROM "{t}" WHERE "{name}" IS NOT NULL LIMIT 3')]
                row += " " + esc(", ".join(esc(v, 20) for v in vals), 60) + " |"
            L.append(row + "  |")
        if fks:
            L += ["", "**外鍵**", ""]
            L += [f"- `{f[3]}` → `{f[2]}.{f[4]}`（更新：{f[5]}，刪除：{f[6]}）" for f in fks]
        if idx:
            L += ["", "**索引**", ""]
            for _, iname, unique, origin, *_ in idx:
                icols = ", ".join(f"`{c[2]}`" for c in q(con, f'PRAGMA index_info("{iname}")'))
                L.append(f"- {iname}：{icols}{'（唯一）' if unique else ''}{'（主鍵自動索引）' if origin == 'pk' else ''}")
    if views:
        L += ["", "## 檢視表 (Views)"]
        for name, sql in views:
            L += ["", f"### {name}", "", "```sql", sql or "", "```"]
    con.close()
    out = Path(a.out) if a.out else default_out(db, db.stem + "_schema.md")
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text("\n".join(L) + "\n", encoding="utf-8")
    print(f"{len(tables)} table(s), {len(views)} view(s) -> {out}")


if __name__ == "__main__":
    main()
