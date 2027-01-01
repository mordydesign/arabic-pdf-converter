#!/usr/bin/env python3
"""Phase-2 tools tests on real PDFs. Run: python tests/test_tools2.py"""
import io
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import pymupdf
from PIL import Image, ImageDraw, ImageFont

import tools_api as T

PASS = []


def ok(name, cond, extra=""):
    assert cond, f"FAIL {name} {extra}"
    PASS.append(name)
    print(f"PASS {name} {extra}")


def make_pdf():
    doc = pymupdf.open()
    for i in range(3):
        page = doc.new_page(width=595, height=842)
        page.insert_text((72, 120), f"Page {i + 1} report SECRETWORD here",
                         fontsize=16)
        page.insert_text((72, 160), "Arabic converter test document",
                         fontsize=12)
    img = Image.new("RGB", (300, 200), (0, 122, 94))
    ImageDraw.Draw(img).ellipse((60, 30, 240, 170), fill=(251, 191, 36))
    buf = io.BytesIO(); img.save(buf, "PNG")
    doc[0].insert_image(pymupdf.Rect(72, 220, 372, 420), stream=buf.getvalue())
    return doc.tobytes()


def make_scanned_arabic():
    img = Image.new("RGB", (1240, 1754), "white")
    d = ImageDraw.Draw(img)
    font = ImageFont.truetype(T._arabic_font_path(), 64)
    d.text((620, 300), "مستند عربي ممسوح ضوئيا", font=font, fill="black",
           anchor="mm", direction="rtl", language="ar")
    d.text((620, 450), "التحويل إلى نص قابل للبحث", font=font, fill="black",
           anchor="mm", direction="rtl", language="ar")
    buf = io.BytesIO(); img.save(buf, "PNG")
    doc = pymupdf.open()
    page = doc.new_page(width=595, height=842)
    page.insert_image(page.rect, stream=buf.getvalue())
    return doc.tobytes()


pdf = make_pdf()

# watermark (Arabic text, center + tile + bottom + image)
for pos in ("center", "tile", "bottom"):
    out, suffix, rep = T.watermark_pdf(pdf, "مسودة سرية", pos, 0.35, 54, "red")
    d = pymupdf.open(stream=out, filetype="pdf")
    ok(f"watermark-{pos}", d.page_count == 3 and rep["stamped"] == 3
       and len(d[0].get_images()) >= 2)
img_buf = io.BytesIO(); Image.new("RGBA", (200, 200), (200, 0, 0, 128)).save(img_buf, "PNG")
out, _, _ = T.watermark_pdf(pdf, "", "center", 0.4, 48, "gray",
                            image_bytes=img_buf.getvalue())
ok("watermark-image", pymupdf.open(stream=out, filetype="pdf").page_count == 3)

# page numbers Arabic label + skip first + start
out, _, rep = T.page_numbers_pdf(pdf, "bottom-center", "arabic", "arabic",
                                 start=5, skip_first=True, size=14)
d = pymupdf.open(stream=out, filetype="pdf")
ok("page-numbers", rep["numbered"] == 2 and len(d[1].get_images()) >= 1)

# protect -> needs password, wrong fails, unlock with password works
out, _, rep = T.protect_pdf(pdf, "s3cret-pass", allow_print=True)
d = pymupdf.open(stream=out, filetype="pdf")
ok("protect-needs-pass", d.needs_pass and not d.authenticate("wrong"))
try:
    T.unlock_pdf(out, "wrong"); ok("unlock-wrong-rejected", False)
except T.ToolError:
    ok("unlock-wrong-rejected", True)
out2, _, _ = T.unlock_pdf(out, "s3cret-pass")
d2 = pymupdf.open(stream=out2, filetype="pdf")
ok("unlock", not d2.is_encrypted and "SECRETWORD" in d2[0].get_text())
try:
    T.unlock_pdf(pdf); ok("unlock-unprotected-rejected", False)
except T.ToolError:
    ok("unlock-unprotected-rejected", True)

# extract text / images
out, suffix, rep = T.extract_text_pdf(pdf)
ok("extract-text", suffix == "text.txt" and b"SECRETWORD" in out
   and "صفحة 1".encode() in out, f"chars={rep['chars']}")
out, suffix, rep = T.extract_images_pdf(pdf)
ok("extract-images", rep["images_extracted"] == 1 and suffix.endswith(".png"))

# organize reorder + duplicate + Arabic-Indic digits
out, _, rep = T.organize_pdf(pdf, "٣، 1، 1")
d = pymupdf.open(stream=out, filetype="pdf")
ok("organize", rep["order"] == [3, 1, 1]
   and "Page 3" in d[0].get_text() and "Page 1" in d[1].get_text())

# repair: corrupt the xref by truncating/replacing trailer offsets
broken = bytearray(pdf)
idx = broken.rfind(b"startxref")
broken[idx:] = b"startxref\n999999\n%%EOF\n"
try:
    out, _, rep = T.repair_pdf(bytes(broken))
    d = pymupdf.open(stream=out, filetype="pdf")
    ok("repair", d.page_count == 3 and "Page 1" in d[0].get_text(),
       f"was_damaged={rep['was_damaged']}")
except T.ToolError as e:
    ok("repair", False, str(e))

# OCR searchable on scanned Arabic page
scanned = make_scanned_arabic()
out, _, rep = T.ocr_searchable_pdf(scanned)
d = pymupdf.open(stream=out, filetype="pdf")
text = d[0].get_text()
ok("ocr-searchable", rep["ocr_pages"] == [1] and rep["words"] > 0
   and len(text.strip()) > 5, f"words={rep['words']} text={text.strip()[:60]!r}")

# crop auto + margins
out, _, rep = T.crop_pdf(pdf, "auto")
d = pymupdf.open(stream=out, filetype="pdf")
ok("crop-auto", rep["cropped"] >= 1 and d[1].rect.height < 842)
out, _, rep = T.crop_pdf(pdf, "margins", 15)
d = pymupdf.open(stream=out, filetype="pdf")
ok("crop-margins", abs(d[0].rect.width - (595 - 2 * 15 * 72 / 25.4)) < 2)

# redact removes underlying text
out, _, rep = T.redact_pdf(pdf, "SECRETWORD")
d = pymupdf.open(stream=out, filetype="pdf")
ok("redact", rep["redactions"] == 3
   and all("SECRETWORD" not in d[i].get_text() for i in range(3)))
try:
    T.redact_pdf(pdf, "NOTTHERE"); ok("redact-missing-rejected", False)
except T.ToolError:
    ok("redact-missing-rejected", True)

# office-to-pdf: real Arabic docx/xlsx/pptx via LibreOffice if present
import shutil
if shutil.which("soffice"):
    from docx import Document
    docx_doc = Document()
    docx_doc.add_paragraph("مستند عربي للتحويل إلى PDF")
    buf = io.BytesIO(); docx_doc.save(buf)
    out, _, rep = T.office_to_pdf("ملف.docx", buf.getvalue())
    d = pymupdf.open(stream=out, filetype="pdf")
    ok("office-docx", d.page_count >= 1, f"pages={rep['pages']}")
    from openpyxl import Workbook
    wb = Workbook(); ws = wb.active; ws["A1"] = "الاسم"; ws["B1"] = "محمد"
    buf = io.BytesIO(); wb.save(buf)
    out, _, rep = T.office_to_pdf("جدول.xlsx", buf.getvalue())
    ok("office-xlsx", pymupdf.open(stream=out, filetype="pdf").page_count >= 1)
    from pptx import Presentation
    prs = Presentation(); slide = prs.slides.add_slide(prs.slide_layouts[1])
    slide.shapes.title.text = "عرض عربي"
    buf = io.BytesIO(); prs.save(buf)
    out, _, rep = T.office_to_pdf("عرض.pptx", buf.getvalue())
    ok("office-pptx", pymupdf.open(stream=out, filetype="pdf").page_count >= 1)
else:
    print("SKIP office (no LibreOffice locally)")

# Flask endpoints through the real app
os.environ.setdefault("SITE_URL", "")
import app as app_module
client = app_module.app.test_client()
r = client.get("/api/tools")
ok("api-tools-index", r.status_code == 200 and len(r.get_json()["tools"]) >= 19)
r = client.post("/api/tools/watermark", data={
    "pdf": (io.BytesIO(pdf), "تقرير.pdf"), "text": "مسودة",
    "position": "center"}, content_type="multipart/form-data")
j = r.get_json()
ok("api-watermark", r.status_code == 200 and j["ok"] and j["download_url"])
r = client.get("/download/" + j["token"])
ok("api-download-pdf", r.status_code == 200
   and r.mimetype == "application/pdf" and r.data[:4] == b"%PDF")
r = client.post("/api/tools/extract-text", data={
    "pdf": (io.BytesIO(pdf), "a.pdf")}, content_type="multipart/form-data")
j = r.get_json()
r = client.get("/download/" + j["token"])
ok("api-extract-text-txt", j["ok"] and "text/plain" in r.mimetype)
r = client.post("/api/tools/protect", data={
    "pdf": (io.BytesIO(pdf), "a.pdf"), "new_password": "1234"},
    content_type="multipart/form-data")
ok("api-protect", r.get_json()["ok"])

print(f"\nALL {len(PASS)} TESTS PASSED")
