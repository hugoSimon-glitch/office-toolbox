#!/usr/bin/env python3
"""Make an action-item list from Word meeting minutes (covers py_doc_07).

Picks up lines (paragraphs and table rows) that look like actions:
  * start with or contain: Action, Action item, AI:, TODO, To do, Follow up,
    Follow-up, 跟進, 待辦, 行動
  * or table rows under a header that has "Action" / "跟進"
From each line it tries to read:
  * Owner  - "Owner: Peter", "Responsible: Peter", "負責人：陳生", "(Peter)",
             "@Peter", or a table column called Owner / PIC / 負責
  * Due    - "Due: 15/1/2027", "by 31 Jan 2027", "限期：2027-01-15", or a
             Due / Deadline / 限期 column (day-first dates)
Output: Excel (or CSV with --csv) with File, No., Action, Owner, Due, Source;
        overdue items (due before --today) are marked.
        --md also prints a Markdown checklist you can paste into Notion /
        Teams / e-mail.

Example
    python meeting_action_items.py --input "Minutes 2026-12-15.docx" --md
    python meeting_action_items.py --folder minutes_2026 --out actions_2026.xlsx

Dependencies: python-docx, re (pandas used only to write Excel if installed)
"""
import argparse
import csv
import re
from datetime import date, datetime
from pathlib import Path

from docx import Document

ACTION_RE = re.compile(r"^\s*(?:[-•*\d.)\s]*)?(?:action(?: item)?s?|AI|todo|to do|to-do|follow[\s-]?up|跟進|待辦|行動)\s*[:：\-]?\s*(.*)$", re.I)
OWNER_RE = re.compile(r"(?:owner|responsible|pic|person in charge|負責人?|跟進人)\s*[:：]\s*([^,;，；()\n]+?)(?=\s*(?:限期|截止|due\b|by\b|deadline|[,;，；()]|$))"
                      r"|@(\w[\w .]{0,30})|\(([A-Z][\w .]{1,30})\)\s*$", re.I)
DATE_TXT = r"(\d{1,2}[/-]\d{1,2}[/-]\d{2,4}|\d{4}-\d{1,2}-\d{1,2}|\d{1,2}\s+[A-Za-z]{3,9}\s+\d{4}|\d{4}年\d{1,2}月\d{1,2}日)"
DUE_RE = re.compile(rf"(?:due|by|deadline|before|限期|截止)\s*(?:date)?\s*[:：]?\s*{DATE_TXT}", re.I)


def parse_date(s):
    s = s.strip()
    m = re.match(r"(\d{4})年(\d{1,2})月(\d{1,2})日", s)
    if m:
        return date(*map(int, m.groups()))
    for f in ("%d/%m/%Y", "%d/%m/%y", "%d-%m-%Y", "%Y-%m-%d", "%d %b %Y", "%d %B %Y"):
        try:
            return datetime.strptime(s, f).date()
        except ValueError:
            pass
    return None


def owner_of(text):
    m = OWNER_RE.search(text)
    if not m:
        return ""
    return next(g for g in m.groups() if g).strip()


def due_of(text):
    m = DUE_RE.search(text)
    return parse_date(m.group(1)) if m else None


def from_doc(path):
    d = Document(path)
    items = []
    for p in d.paragraphs:
        m = ACTION_RE.match(p.text)
        if m and m.group(1).strip():
            t = m.group(1).strip()
            items.append({"Action": t, "Owner": owner_of(t), "Due": due_of(t), "Source": "paragraph"})
    for t in d.tables:
        hdr = [c.text.strip().lower() for c in t.rows[0].cells] if t.rows else []
        def col(*names):
            for i, h in enumerate(hdr):
                if any(n in h for n in names):
                    return i
            return None
        ia, io, idu = col("action", "跟進", "follow", "task"), col("owner", "pic", "負責", "responsible"), col("due", "deadline", "限期", "target")
        for r in t.rows[1:]:
            cells = [c.text.strip() for c in r.cells]
            line = " | ".join(cells)
            if ia is not None and cells[ia]:
                act = cells[ia]
            else:
                m = ACTION_RE.match(line)
                if not m:
                    continue
                act = m.group(1).strip()
            own = cells[io] if io is not None else owner_of(line)
            due = parse_date(cells[idu]) if idu is not None and cells[idu] else due_of(line)
            items.append({"Action": act, "Owner": own, "Due": due, "Source": "table"})
    return items


def main():
    ap = argparse.ArgumentParser(description="Action items from meeting minutes")
    ap.add_argument("--input")
    ap.add_argument("--folder")
    ap.add_argument("--today", default=date.today().isoformat())
    ap.add_argument("--out", default="Action_Items.xlsx")
    ap.add_argument("--csv", action="store_true")
    ap.add_argument("--md", action="store_true")
    a = ap.parse_args()

    files = [Path(a.input)] if a.input else sorted(p for p in Path(a.folder).glob("*.docx") if not p.name.startswith("~$"))
    today = date.fromisoformat(a.today)
    rows = []
    for f in files:
        for n, it in enumerate(from_doc(f), start=1):
            st = "OVERDUE" if it["Due"] and it["Due"] < today else ""
            rows.append({"File": f.name, "No.": n, **it, "Status": st})
    cols = ["File", "No.", "Action", "Owner", "Due", "Status", "Source"]
    if a.csv or not a.out.lower().endswith(".xlsx"):
        out = a.out if not a.out.lower().endswith(".xlsx") else a.out[:-5] + ".csv"
        with open(out, "w", newline="", encoding="utf-8-sig") as fh:
            w = csv.DictWriter(fh, fieldnames=cols)
            w.writeheader()
            w.writerows(rows)
    else:
        import pandas as pd
        out = a.out
        pd.DataFrame(rows, columns=cols).to_excel(out, index=False)
    if a.md:
        print("\n## Action items")
        for r in rows:
            due = f" - due {r['Due']:%d %b %Y}" if r["Due"] else ""
            own = f" ({r['Owner']})" if r["Owner"] else ""
            print(f"- [ ] {r['Action']}{own}{due}{' **OVERDUE**' if r['Status'] else ''}")
    print(f"\n{len(rows)} action item(s) from {len(files)} file(s) -> {out}")


if __name__ == "__main__":
    main()
