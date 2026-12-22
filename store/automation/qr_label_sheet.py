#!/usr/bin/env python3
"""QR Code 批量產生標籤檔 (covers n300_py_138)

由資產或文件編號批量產生 QR Code，並排入可列印 Excel 標籤表。

Input :
    --data       清單，欄位：Code，可加 Label（必填）
    --cols       每行幾多個標籤（預設 3）
    --size       QR Code 大細（像素）（預設 110）
    --prefix     加喺編號前面嘅文字，例如 https://example.com/asset/
    --map        欄名同上面唔同時用，例如 --map "Case ID=個案號碼;Status=結果"
Output:
    QR_Labels.xlsx，A4 可列印標籤表；唔使安裝額外套件，每個內容最多約 210 個英文字
    原始檔唔會被改動；同名輸出會自動加 (2)。

Example
    python qr_label_sheet.py --data data.xlsx

Dependencies: pandas, openpyxl, Pillow
"""
import argparse
import io
import os
import re
import sys
from pathlib import Path

import pandas as pd
from PIL import Image, ImageChops, ImageDraw, ImageOps
from openpyxl import Workbook, load_workbook

ALIAS = {
    "Case ID": "個案編號|測試個案編號|Test Case ID|TC ID|Case No", "ID": "編號|Req ID|需求編號|Requirement ID", "Description": "描述|內容|說明",
    "Requirement ID": "需求編號|Req ID", "Module": "模組|功能模組", "Role": "角色", "Status": "狀態", "Result": "結果|測試結果", "Steps": "步驟|測試步驟",
    "Expected": "預期結果|Expected Result", "Actual": "實際結果|Actual Result", "Title": "標題|名稱|Summary", "Tester": "測試員|Tested By", "Date": "日期",
    "Defect ID": "缺陷編號|Bug ID|Issue Key", "Severity": "嚴重程度", "Priority": "優先級|優先次序", "Owner": "負責人|Assignee", "Amount": "金額",
    "Currency": "幣別|貨幣", "Account": "科目|科目編號", "User": "用戶|使用者", "Permission": "權限", "Round": "輪次|Cycle", "Precondition": "前置條件",
    "Created": "開單日期|Created Date", "Closed": "關閉日期|Closed Date", "Due Date": "到期日", "Vendor": "供應商", "Customer": "客戶", "Company": "公司",
    "Invoice": "發票編號|Invoice No", "Department": "部門", "Name": "姓名|名稱", "Type": "類型", "Hours": "時數|工時", "Version": "版本",
}


MAP = {}


def fail(msg):
    print(f"❌ {msg}")
    sys.exit(1)


def txt(v):
    """儲存格轉文字：空白變空字串，1.0 變 1。"""
    if v is None or (not isinstance(v, (list, tuple, dict)) and pd.isna(v)):
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()


def read(path, cols="", sheet=None, header=0):
    """讀 Excel / CSV。cols 列明需要嘅欄（尾加 ? 代表可以冇），欄名唔同可以用 --map 對照。"""
    p = Path(path or "")
    if not p.is_file():
        fail(f"搵唔到檔案：{path}")
    if p.suffix.lower() in (".csv", ".txt"):
        for enc in ("utf-8-sig", "cp950", "gb18030"):
            try:
                df = pd.read_csv(p, dtype=str, encoding=enc, header=header)
                break
            except UnicodeDecodeError:
                continue
        else:
            fail(f"讀唔到 {p.name} 嘅文字編碼，請另存為 UTF-8 CSV")
    else:
        book = pd.ExcelFile(p)
        if sheet and sheet not in book.sheet_names:
            fail(f"{p.name} 冇工作表「{sheet}」，現有：{'、'.join(book.sheet_names)}")
        df = book.parse(sheet or 0, dtype=object, header=header)
        book.close()
    df = df.dropna(how="all").reset_index(drop=True)
    if header is None:
        return df
    df.columns = [txt(c) for c in df.columns]
    low = {c.casefold(): c for c in reversed(df.columns)}
    missing = []
    for want in [c.strip() for c in cols.split(",") if c.strip()]:
        name, optional = want.rstrip("?"), want.endswith("?")
        options = [MAP[name]] if name in MAP else [name, *ALIAS.get(name, "").split("|")]
        hit = next((low[o.casefold()] for o in options if o.casefold() in low), None)
        if hit is None and optional:
            df[name] = None
        elif hit is None:
            missing.append(name)
        elif hit != name:
            if name in df.columns:
                df = df.drop(columns=name)
            df[name] = df[hit] if hit in MAP.values() else df.pop(hit)
    if missing:
        fail(f"{p.name} 欠缺欄位：{'、'.join(missing)}。現有欄位：{'、'.join(df.columns)}。欄名唔同可以用 --map \"{missing[0]}=你嘅欄名\"")
    return df


def key(series):
    return series.map(txt)


def out_path(out, src, name):
    """輸出位置：--out，否則工具箱輸出夾，否則輸入檔隔離；同名會加 (2)，唔會覆寫。"""
    base = Path(src or ".")
    p = Path(out) if out else Path(os.environ.get("PYSTORE_DATA_OUT") or (base if base.is_dir() else base.parent)) / name
    p.parent.mkdir(parents=True, exist_ok=True)
    n, first = 2, p
    while p.exists():
        p = first.with_name(f"{first.stem} ({n}){first.suffix}")
        n += 1
    return p


ECC_LEN, BLOCKS = (10, 16, 26, 18, 24, 16, 18, 22, 22, 26), (1, 1, 1, 2, 2, 4, 4, 4, 5, 5)  # 版本 1–10，糾錯級別 M


def gf_mul(x, y):
    z = 0
    for i in range(7, -1, -1):
        z = (z << 1) ^ ((z >> 7) * 0x11D)
        z ^= ((y >> i) & 1) * x
    return z


def ecc_bytes(data, n):
    """Reed-Solomon 糾錯碼。"""
    div, root = [0] * (n - 1) + [1], 1
    for _ in range(n):
        for j in range(n):
            div[j] = gf_mul(div[j], root) ^ (div[j + 1] if j + 1 < n else 0)
        root = gf_mul(root, 2)
    rem = [0] * n
    for b in data:
        f = b ^ rem.pop(0)
        rem = [r ^ gf_mul(c, f) for r, c in zip(rem + [0], div)]
    return rem


def raw_bits(v):
    n = (16 * v + 128) * v + 64
    if v > 1:
        g = v // 7 + 2
        n -= (25 * g - 10) * g - 55 + (36 if v > 6 else 0)
    return n


def qr_matrix(text):
    """文字轉 QR Code 黑白格（True 係黑），UTF-8 byte mode。"""
    raw = text.encode("utf-8")
    for v in range(1, 11):
        cap, w = raw_bits(v) // 8 - ECC_LEN[v - 1] * BLOCKS[v - 1], 8 if v < 10 else 16
        if 4 + w + len(raw) * 8 <= cap * 8:
            break
    else:
        fail(f"內容太長（{len(raw)} bytes），請縮短：{text[:40]}")
    bits = "0100" + f"{len(raw):0{w}b}" + "".join(f"{b:08b}" for b in raw)
    bits += "0" * min(4, cap * 8 - len(bits))
    bits += "0" * (-len(bits) % 8)
    data = [int(bits[i:i + 8], 2) for i in range(0, len(bits), 8)]
    data += [0xEC, 0x11] * cap
    data = data[:cap]
    nb, ne, total = BLOCKS[v - 1], ECC_LEN[v - 1], raw_bits(v) // 8
    short, base, blocks, k = nb - total % nb, total // nb - ne, [], 0
    for i in range(nb):
        n = base + (i >= short)
        blocks.append((data[k:k + n], ecc_bytes(data[k:k + n], ne)))
        k += n
    code = [b[0][i] for i in range(base + 1) for b in blocks if i < len(b[0])] + [b[1][i] for i in range(ne) for b in blocks]
    s = 17 + 4 * v
    M, F = [[False] * s for _ in range(s)], [[False] * s for _ in range(s)]

    def put(x, y, dark):
        M[y][x], F[y][x] = bool(dark), True
    for i in range(s):  # 定時線
        put(6, i, i % 2 == 0)
        put(i, 6, i % 2 == 0)
    for cx, cy in ((3, 3), (s - 4, 3), (3, s - 4)):  # 三個定位角
        for dy in range(-4, 5):
            for dx in range(-4, 5):
                if 0 <= cx + dx < s and 0 <= cy + dy < s:
                    put(cx + dx, cy + dy, max(abs(dx), abs(dy)) not in (2, 4))
    if v > 1:  # 對齊圖案
        g = v // 7 + 2
        step = (v * 8 + g * 3 + 5) // (g * 4 - 4) * 2
        pos = [6] + [s - 7 - i * step for i in range(g - 1)][::-1]
        for i, cx in enumerate(pos):
            for j, cy in enumerate(pos):
                if (i, j) not in ((0, 0), (0, g - 1), (g - 1, 0)):
                    for dy in range(-2, 3):
                        for dx in range(-2, 3):
                            put(cx + dx, cy + dy, max(abs(dx), abs(dy)) != 1)

    def put_format(mask):
        rem = mask
        for _ in range(10):
            rem = (rem << 1) ^ ((rem >> 9) * 0x537)
        b = [((mask << 10 | rem) ^ 0x5412) >> i & 1 for i in range(15)]
        for i in range(6):
            put(8, i, b[i])
        put(8, 7, b[6])
        put(8, 8, b[7])
        put(7, 8, b[8])
        for i in range(9, 15):
            put(14 - i, 8, b[i])
        for i in range(8):
            put(s - 1 - i, 8, b[i])
        for i in range(8, 15):
            put(8, s - 15 + i, b[i])
        put(8, s - 8, True)
    put_format(0)
    if v > 6:  # 版本資料
        rem = v
        for _ in range(12):
            rem = (rem << 1) ^ ((rem >> 11) * 0x1F25)
        for i in range(18):
            b, p, q = (v << 12 | rem) >> i & 1, s - 11 + i % 3, i // 3
            put(p, q, b)
            put(q, p, b)
    stream, i = "".join(f"{b:08b}" for b in code), 0
    right = s - 1
    while right > 0:  # 由右下角上落行填資料
        if right == 6:
            right = 5
        for t in range(s):
            for x in (right, right - 1):
                y = s - 1 - t if (right + 1) & 2 == 0 else t
                if not F[y][x]:
                    M[y][x] = i < len(stream) and stream[i] == "1"
                    i += 1
        right -= 2
    rule = (lambda x, y: (x + y) % 2, lambda x, y: y % 2, lambda x, y: x % 3, lambda x, y: (x + y) % 3, lambda x, y: (x // 3 + y // 2) % 2,
            lambda x, y: x * y % 2 + x * y % 3, lambda x, y: (x * y % 2 + x * y % 3) % 2, lambda x, y: ((x + y) % 2 + x * y % 3) % 2)
    best = None
    for n, r in enumerate(rule):  # 揀最易掃描嘅遮罩
        put_format(n)
        t = [[M[y][x] ^ (not F[y][x] and r(x, y) == 0) for x in range(s)] for y in range(s)]
        lines = ["".join("1" if c else "0" for c in q) for q in [*t, *map(list, zip(*t))]]
        cost = sum(len(m[0]) - 2 for q in lines for m in re.finditer(r"0{5,}|1{5,}", q)) + 40 * sum(len(re.findall(r"(?=10111010000|00001011101)", q)) for q in lines)
        cost += 3 * sum(t[y][x] == t[y][x + 1] == t[y + 1][x] == t[y + 1][x + 1] for y in range(s - 1) for x in range(s - 1))
        cost += int(abs(sum(map(sum, t)) * 20 / s / s - 10)) * 10
        if best is None or cost < best[0]:
            best = (cost, t)
    return best[1]


def run(a):
    from openpyxl.drawing.image import Image as Pic
    from openpyxl.styles import Alignment, Font
    d, k, px = read(a.data, "Code,Label?"), int(a.cols), int(a.size)
    if not 1 <= k <= 8 or not 60 <= px <= 400:
        fail("--cols 要喺 1 至 8、--size 要喺 60 至 400 之間")
    d = d[key(d["Code"]) != ""]
    dup = key(d["Code"])[key(d["Code"]).duplicated()].unique()
    if len(dup):
        print(f"⚠ 編號重複：{'、'.join(dup[:10])}")
    wb = Workbook()
    ws = wb.active
    ws.title = "Labels"
    for i in range(1, k + 1):
        ws.column_dimensions[chr(64 + i)].width = px / 7 + 4
    for n, r in enumerate(d.to_dict("records")):
        code, row, col = txt(r["Code"]), n // k * 2 + 1, n % k + 1
        m = qr_matrix((a.prefix or "") + code)
        s = len(m) + 8
        im = Image.new("1", (s, s), 1)
        for y, line in enumerate(m):
            for x, v in enumerate(line):
                if v:
                    im.putpixel((x + 4, y + 4), 0)
        z = max(px * 2 // s, 3)
        buf = io.BytesIO()
        im.resize((s * z, s * z), Image.NEAREST).save(buf, "PNG")
        buf.seek(0)
        pic = Pic(buf)
        pic.width = pic.height = px
        ws.add_image(pic, f"{chr(64 + col)}{row}")
        ws.row_dimensions[row].height, ws.row_dimensions[row + 1].height = px * .75 + 4, 30
        c = ws.cell(row + 1, col, code + (f"\n{txt(r['Label'])}" if txt(r["Label"]) else ""))
        c.data_type, c.alignment, c.font = "s", Alignment(horizontal="center", vertical="top", wrap_text=True), Font(size=9)
    ws.page_setup.paperSize, ws.page_setup.fitToWidth, ws.page_setup.fitToHeight, ws.sheet_properties.pageSetUpPr.fitToPage = 9, 1, 0, True
    p = out_path(a.out, a.data, "QR_Labels.xlsx")
    wb.save(p)
    print(f"✅ 產生 {len(d)} 個 QR Code 標籤 -> {p}\n大量列印之前，請先用手機掃描一張確認。")


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description='QR Code 批量產生標籤檔')
    ap.add_argument("--data", help='清單，欄位：Code，可加 Label（必填）')
    ap.add_argument("--cols", default='3', help='每行幾多個標籤')
    ap.add_argument("--size", default='110', help='QR Code 大細（像素）')
    ap.add_argument("--prefix", help='加喺編號前面嘅文字，例如 https://example.com/asset/')
    ap.add_argument("--map", default="", help="欄名對照，例如 Case ID=個案號碼;Status=結果")
    ap.add_argument("--out", help="輸出檔名（留空自動命名）")
    a = ap.parse_args()
    for flag, value in (('--data', a.data),):
        if not value:
            fail(f"請填寫 {flag}")
    MAP.update(x.split("=", 1) for x in a.map.split(";") if "=" in x)
    run(a)


if __name__ == "__main__":
    main()
