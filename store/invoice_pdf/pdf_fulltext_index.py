#!/usr/bin/env python3
"""SQLite 全文搜尋 FTS5 單據索引庫 (covers py2_db_08)

Two commands:
  index   read every PDF in --folder (and sub-folders) with pypdf and store the
          text of each page in an FTS5 table. Re-running only re-reads files that
          are new or changed (size or modified time), and drops deleted files.
  search  full-text search: words, "exact phrase", OR, NOT, prefix*  e.g.
          "ABC Trading" AND invoice   |   provision NOT reversal   |   inv2026*
          Chinese text is matched by character trigrams, so 2+ character words
          work (e.g. 發票, 有限公司).

Input : --db index file (default doc_index.db), --folder of PDFs for "index";
        a query for "search".
Output: index: the .db file with tables files and pages_fts; a summary line.
        search: file, page and a snippet with the hit in [brackets], best first;
                --csv saves the results.

Example
    python pdf_fulltext_index.py index --folder D:\\Invoices\\2026
    python pdf_fulltext_index.py search "\"ABC Trading\" AND 2026"
    python pdf_fulltext_index.py search 撥備 --limit 50 --csv hits.csv

Dependencies: sqlite3 (standard library), pypdf
"""
import argparse
import csv
import sqlite3
from pathlib import Path

from pypdf import PdfReader


def connect(db):
    con = sqlite3.connect(db)
    con.executescript("""
    CREATE TABLE IF NOT EXISTS files (path TEXT PRIMARY KEY, size INTEGER, mtime REAL, pages INTEGER, note TEXT);
    CREATE VIRTUAL TABLE IF NOT EXISTS pages_fts USING fts5(path UNINDEXED, page UNINDEXED, body, tokenize='trigram');
    """)
    return con


def index(a):
    con = connect(a.db)
    root = Path(a.folder)
    found = {str(p.resolve()): p for p in root.rglob("*.pdf")}
    known = {r[0]: (r[1], r[2]) for r in con.execute("SELECT path, size, mtime FROM files")}
    added = updated = removed = skipped = 0
    for path in set(known) - set(found):
        con.execute("DELETE FROM pages_fts WHERE path=?", (path,))
        con.execute("DELETE FROM files WHERE path=?", (path,))
        removed += 1
    for path, p in sorted(found.items()):
        st = p.stat()
        if path in known and known[path] == (st.st_size, st.st_mtime):
            skipped += 1
            continue
        con.execute("DELETE FROM pages_fts WHERE path=?", (path,))
        note, n = "", 0
        try:
            reader = PdfReader(str(p))
            for i, page in enumerate(reader.pages, 1):
                text = page.extract_text() or ""
                if text.strip():
                    con.execute("INSERT INTO pages_fts (path, page, body) VALUES (?,?,?)", (path, i, text))
                n = i
            if n and not con.execute("SELECT 1 FROM pages_fts WHERE path=? LIMIT 1", (path,)).fetchone():
                note = "no text layer (scanned?)"
        except Exception as e:
            note = f"cannot read: {e.__class__.__name__}"
        con.execute("INSERT OR REPLACE INTO files VALUES (?,?,?,?,?)", (path, st.st_size, st.st_mtime, n, note))
        if path in known:
            updated += 1
        else:
            added += 1
        con.commit()
    con.commit()
    total = con.execute("SELECT COUNT(*) FROM files").fetchone()[0]
    print(f"added {added}, updated {updated}, removed {removed}, unchanged {skipped}; {total} PDF(s) in {a.db}")
    for path, note in con.execute("SELECT path, note FROM files WHERE note <> ''"):
        print(f"  note: {Path(path).name}: {note}")


def search(a):
    con = connect(a.db)
    sql = ("SELECT path, page, snippet(pages_fts, 2, '[', ']', ' ... ', 16) FROM pages_fts "
           "WHERE pages_fts MATCH ? ORDER BY rank LIMIT ?")
    try:
        rows = con.execute(sql, (a.query, a.limit)).fetchall()
    except sqlite3.OperationalError as e:
        raise SystemExit(f"search error: {e} (put phrases in double quotes; words need 3+ letters or 2+ Chinese characters)")
    if not rows and len(a.query.strip()) < 3:
        rows = con.execute("SELECT path, page, substr(body, 1, 120) FROM pages_fts WHERE body LIKE ? LIMIT ?",
                           (f"%{a.query.strip()}%", a.limit)).fetchall()
    for path, page, snip in rows:
        print(f"{Path(path).name}  p.{page}: {' '.join(snip.split())}")
    print(f"{len(rows)} hit(s)")
    if a.csv:
        with open(a.csv, "w", newline="", encoding="utf-8-sig") as fh:
            w = csv.writer(fh)
            w.writerow(["File", "Path", "Page", "Snippet"])
            w.writerows([(Path(p).name, p, pg, " ".join(s.split())) for p, pg, s in rows])


def main():
    ap = argparse.ArgumentParser(description="Full-text index of PDF documents in SQLite FTS5")
    sub = ap.add_subparsers(dest="cmd", required=True)
    i = sub.add_parser("index")
    i.add_argument("--folder", required=True)
    i.add_argument("--db", default="doc_index.db")
    s = sub.add_parser("search")
    s.add_argument("query")
    s.add_argument("--db", default="doc_index.db")
    s.add_argument("--limit", type=int, default=20)
    s.add_argument("--csv")
    a = ap.parse_args()
    index(a) if a.cmd == "index" else search(a)


if __name__ == "__main__":
    main()
