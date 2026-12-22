#!/usr/bin/env python3
"""PDF 加密 / 解除密碼

輸入：--pdf 一份 PDF（放喺 data_in）；--password 密碼；--unlock 解除密碼（要知道原密碼，程式唔會破解）。
輸出：<檔名>_locked.pdf 或者 <檔名>_unlocked.pdf，原檔唔會改動。
注意：忘記密碼係冇得救返；密碼唔好同檔案放喺同一封電郵。
      由工具箱介面執行時，密碼唔會存入「上次參數」。

例子
    python pdf_password.py --pdf payslip.pdf --password ********
    python pdf_password.py --pdf statement.pdf --password ******** --unlock

套件：已包括喺 requirements.txt。
"""
import argparse
import os
import sys
from pathlib import Path

from pypdf import PdfReader, PdfWriter
from pypdf.errors import PyPdfError


def fail(msg):
    print(f"❌ {msg}")
    sys.exit(1)


def new_path(src, name, out=None):
    """輸出位置：--out，否則 PYSTORE_DATA_OUT，否則輸入檔隔離。已有同名就加 (2)，絕不覆寫。"""
    p = Path(out) if out else Path(os.environ.get("PYSTORE_DATA_OUT") or Path(src).parent) / name
    p.parent.mkdir(parents=True, exist_ok=True)
    first, n = p, 1
    while p.exists():
        n += 1
        p = first.with_name(f"{first.stem} ({n}){first.suffix}")
    return p


def open_pdf(path):
    if not path or not Path(path).is_file():
        fail(f"搵唔到 PDF：{path or '（未填檔名）'}")
    try:
        reader = PdfReader(path)
        if reader.is_encrypted and not reader.decrypt(""):
            fail(f"{Path(path).name} 有密碼，請先用「PDF 加密 / 解除密碼」解除")
        len(reader.pages)
        return reader
    except (PyPdfError, OSError, ValueError) as e:
        fail(f"無法讀取 {Path(path).name}，檔案可能損壞：{e}")


def main():
    ap = argparse.ArgumentParser(description="Add or remove a PDF password")
    ap.add_argument("--pdf", help="來源 PDF 檔名")
    ap.add_argument("--password", help="密碼（唔會儲存）")
    ap.add_argument("--unlock", action="store_true", help="解除密碼（留空 = 加密）")
    ap.add_argument("--out", help="輸出名稱")
    a = ap.parse_args()
    if not a.password:
        fail("請填 --password")
    stem = Path(a.pdf or "").stem
    if a.unlock:
        if not a.pdf or not Path(a.pdf).is_file():
            fail(f"搵唔到 PDF：{a.pdf or '（未填檔名）'}")
        try:
            reader = PdfReader(a.pdf)
            if not reader.is_encrypted:
                fail("呢份 PDF 本身冇密碼")
            if not reader.decrypt(a.password):
                fail("密碼唔啱")
            writer = PdfWriter(clone_from=reader)
        except (PyPdfError, OSError, ValueError) as e:
            fail(f"無法讀取：{e}")
        out = new_path(a.pdf, f"{stem}_unlocked.pdf", a.out)
        writer.write(out)
        print(f"✅ 已解除密碼 -> {out}")
        return
    if len(a.password) < 6:
        fail("密碼最少 6 個字")
    writer = PdfWriter(clone_from=open_pdf(a.pdf))
    writer.encrypt(a.password, algorithm="AES-256")
    out = new_path(a.pdf, f"{stem}_locked.pdf", a.out)
    writer.write(out)
    if not PdfReader(out).decrypt(a.password):
        out.unlink()
        fail("加密後檢查失敗，未有輸出檔案")
    print(f"✅ 已加密並測試過可以用密碼打開 -> {out}")


if __name__ == "__main__":
    main()
