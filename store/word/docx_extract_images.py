#!/usr/bin/env python3
"""Word 文件圖片批量抽取另存資料夾 (covers py2_doc_08)

A .docx is a zip file; its pictures are stored unchanged in word/media, so
copying them out keeps full quality.

Input : --file one .docx (or .xlsx / .pptx, which work the same way) or
        --folder of them.
Output: pictures copied to --out-dir (default "data_out") / <document name> /
        named <document name>_01.png, _02.jpg ... in the order Word stores them,
        plus images_list.csv: document, picture file, size in KB.
        Identical pictures used more than once are saved once.

Example
    python docx_extract_images.py --file site_visit_report.docx
    python docx_extract_images.py --folder reports --out-dir data_out

Dependencies: none (zipfile, pathlib are in the standard library)
"""
import argparse
import csv
import hashlib
import re
import zipfile
from pathlib import Path


def natural(s):
    return [int(t) if t.isdigit() else t for t in re.split(r"(\d+)", s)]


def main():
    ap = argparse.ArgumentParser(description="Extract pictures from Word files")
    ap.add_argument("--file")
    ap.add_argument("--folder")
    ap.add_argument("--out-dir", default="data_out")
    a = ap.parse_args()
    files = [Path(a.file)] if a.file else []
    if a.folder:
        files += sorted(p for ext in ("*.docx", "*.xlsx", "*.pptx") for p in Path(a.folder).glob(ext) if not p.name.startswith("~$"))
    if not files:
        ap.error("give --file or --folder")
    out = Path(a.out_dir)
    out.mkdir(parents=True, exist_ok=True)
    rows = []
    for f in files:
        try:
            z = zipfile.ZipFile(f)
        except zipfile.BadZipFile:
            print(f"SKIP {f.name}: not a .docx/.xlsx/.pptx (old .doc files must be saved as .docx first)")
            continue
        media = sorted((n for n in z.namelist() if re.match(r"(word|xl|ppt)/media/", n)), key=natural)
        seen, k = set(), 0
        dest = out / f.stem
        for n in media:
            data = z.read(n)
            h = hashlib.sha1(data).hexdigest()
            if h in seen:
                continue
            seen.add(h)
            k += 1
            dest.mkdir(parents=True, exist_ok=True)
            p = dest / f"{f.stem}_{k:02d}{Path(n).suffix.lower()}"
            p.write_bytes(data)
            rows.append({"Document": f.name, "Picture": str(p), "KB": round(len(data) / 1024, 1)})
        print(f"{f.name}: {k} picture(s)")
    with open(out / "images_list.csv", "w", newline="", encoding="utf-8-sig") as fh:
        w = csv.DictWriter(fh, fieldnames=["Document", "Picture", "KB"])
        w.writeheader()
        w.writerows(rows)
    print(f"{len(rows)} picture(s) -> {out}")


if __name__ == "__main__":
    main()
