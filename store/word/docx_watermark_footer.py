#!/usr/bin/env python3
"""Word 批量加上機密浮水印 / 頁尾免責聲明 (covers py2_doc_05)

Input : --folder of .docx files (or --file one file). Settings:
          --watermark   diagonal text behind each page, e.g. "CONFIDENTIAL" or
                        "DRAFT" ("" for none)
          --header      text at the top right of every page (e.g. "Strictly Private")
          --disclaimer  footer text (e.g. "For review only. Not for distribution.")
          --version     version label; the footer shows "<version> | <date>"
Output: copies in --out-dir (default "marked") with the same names; originals are
        never changed. Every section of each document gets the header, footer and
        watermark. Existing header / footer text is kept: the new lines are added
        below it. The watermark is a standard Word text watermark (the same kind
        as Design > Watermark), so it can be removed in Word later.

Example
    python docx_watermark_footer.py --folder to_client --watermark "CONFIDENTIAL" --disclaimer "For discussion only." --version v1.2
    python docx_watermark_footer.py --file report.docx --watermark DRAFT --header "Internal" --out-dir draft_copies

Dependencies: python-docx
"""
import argparse
from datetime import date
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.shared import Pt, RGBColor

VML = ('<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
       'xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office">'
       '<w:pict><v:shapetype id="_x0000_t136" coordsize="21600,21600" o:spt="136" adj="10800" '
       'path="m@7,l@8,m@5,21600l@6,21600e"><v:path textpathok="t" o:connecttype="custom"/>'
       '<v:textpath on="t" fitshape="t"/></v:shapetype>'
       '<v:shape id="PowerPlusWaterMarkObject{n}" o:spid="_x0000_s20{n:02d}" type="#_x0000_t136" '
       'style="position:absolute;margin-left:0;margin-top:0;width:468pt;height:117pt;rotation:315;'
       'z-index:-251657216;mso-position-horizontal:center;mso-position-horizontal-relative:margin;'
       'mso-position-vertical:center;mso-position-vertical-relative:margin" o:allowincell="f" '
       'fillcolor="silver" stroked="f"><v:fill opacity=".5"/>'
       '<v:textpath style="font-family:&quot;Calibri&quot;;font-size:1pt" string="{text}"/></v:shape>'
       '</w:pict></w:r>')


def esc(s):
    return s.replace("&", "&amp;").replace('"', "&quot;").replace("<", "&lt;").replace(">", "&gt;")


def mark(path, out, a):
    doc = Document(str(path))
    stamp = f"{a.version} | {date.today():%d %b %Y}" if a.version else f"{date.today():%d %b %Y}"
    for n, sec in enumerate(doc.sections, 1):
        headers = [sec.header] + ([sec.first_page_header] if sec.different_first_page_header_footer else []) + \
                  ([sec.even_page_header] if doc.settings.odd_and_even_pages_header_footer else [])
        footers = [sec.footer] + ([sec.first_page_footer] if sec.different_first_page_header_footer else []) + \
                  ([sec.even_page_footer] if doc.settings.odd_and_even_pages_header_footer else [])
        for k, h in enumerate(headers):
            h.is_linked_to_previous = False
            p = h.add_paragraph() if (h.paragraphs and h.paragraphs[0].text.strip()) else (h.paragraphs[0] if h.paragraphs else h.add_paragraph())
            if a.header:
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                r = p.add_run(a.header)
                r.bold, r.font.size = True, Pt(9)
            if a.watermark:
                p._p.append(parse_xml(VML.format(n=n * 10 + k, text=esc(a.watermark))))
        for f in footers:
            f.is_linked_to_previous = False
            p = f.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            if a.disclaimer:
                r = p.add_run(a.disclaimer + "\n")
                r.italic, r.font.size, r.font.color.rgb = True, Pt(8), RGBColor(0x59, 0x59, 0x59)
            r = p.add_run(stamp)
            r.font.size = Pt(8)
    doc.save(str(out))


def main():
    ap = argparse.ArgumentParser(description="Add watermark, header label and footer disclaimer to Word files")
    ap.add_argument("--folder")
    ap.add_argument("--file")
    ap.add_argument("--watermark", default="CONFIDENTIAL")
    ap.add_argument("--header", default="")
    ap.add_argument("--disclaimer", default="")
    ap.add_argument("--version", default="")
    ap.add_argument("--out-dir", default="marked")
    a = ap.parse_args()
    files = [Path(a.file)] if a.file else []
    if a.folder:
        files += sorted(p for p in Path(a.folder).glob("*.docx") if not p.name.startswith("~$"))
    if not files:
        ap.error("give --file or --folder")
    out = Path(a.out_dir)
    out.mkdir(parents=True, exist_ok=True)
    for f in files:
        dest = out / f.name
        if dest.resolve() == f.resolve():
            raise SystemExit("--out-dir must be different from the source folder")
        try:
            mark(f, dest, a)
            print(f"marked {f.name} -> {dest}")
        except Exception as e:
            print(f"SKIP {f.name}: {e}")


if __name__ == "__main__":
    main()
