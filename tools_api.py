#!/usr/bin/env python3
"""All-in-one PDF tools — Phase 1 (merge/split/compress/rotate/pages/images).

Self-contained module built in isolation for Mohamed's Arabic PDF converter.
Matches the existing Flask server (app.py): same /api/ prefix (CORS already
covers it), same JSON shape {ok, token, download_url, filename, report},
same 30-minute in-memory download STORE, Arabic error messages.

MERGE (coordinator): copy this file next to app.py, then in app.py add:
    import tools_api
    tools_api.register(app, STORE, public_base)
No new dependencies: PyMuPDF is already in requirements.txt; Pillow comes
with it transitively in practice, but add `Pillow>=10` to requirements.txt
to be explicit. engine.py is untouched.

Every tool is a pure function bytes->(bytes, filename_suffix, report dict)
so it can be unit-tested without HTTP; the Flask layer is a thin wrapper.
"""
import io
import os
import re
import secrets
import time
import zipfile

import pymupdf  # PyMuPDF >= 1.24 (already a server dependency)

MAX_PAGES = 500          # honest guard for the 0.5 GB free Railway box
MAX_FILES = 50           # merge / images-to-pdf batch cap


class ToolError(Exception):
    """User-facing error, message already in Arabic."""


# ---------------------------------------------------------------- helpers
_AR_DIGITS = str.maketrans("٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹", "01234567890123456789")


def parse_pages(spec, total):
    """'1-3, ٥, 8-' -> sorted unique 0-based page indexes. Arabic-Indic
    numerals accepted (Arabic-first). Raises ToolError on bad input."""
    spec = (spec or "").translate(_AR_DIGITS).strip()
    if not spec:
        raise ToolError("اكتب أرقام الصفحات، مثال: 1-3، 5")
    out = []
    for part in re.split(r"[,،;\s]+", spec):
        if not part:
            continue
        m = re.fullmatch(r"(\d*)-(\d*)", part)
        if m and (m.group(1) or m.group(2)):
            a = int(m.group(1)) if m.group(1) else 1
            b = int(m.group(2)) if m.group(2) else total
            if a > b:
                a, b = b, a
            out.extend(range(a, b + 1))
        elif part.isdigit():
            out.append(int(part))
        else:
            raise ToolError(f"صيغة صفحات غير صحيحة: «{part}» — مثال صحيح: 1-3، 5")
    pages = sorted({p - 1 for p in out if 1 <= p <= total})
    if not pages:
        raise ToolError(f"الصفحات المطلوبة خارج الملف (الملف {total} صفحة)")
    return pages


def _open(data, password=""):
    try:
        doc = pymupdf.open(stream=data, filetype="pdf")
    except Exception:
        raise ToolError("الملف ليس PDF صحيحًا أو تالف")
    if doc.needs_pass:
        if not password:
            raise ToolError("الملف محمي بكلمة مرور — اكتبها في خانة كلمة المرور")
        if not doc.authenticate(password):
            raise ToolError("كلمة المرور غير صحيحة")
    if doc.page_count == 0:
        raise ToolError("الملف لا يحتوي على صفحات")
    if doc.page_count > MAX_PAGES:
        raise ToolError(f"الملف كبير جدًا ({doc.page_count} صفحة) — الحد {MAX_PAGES} صفحة")
    return doc


def _save(doc, **kw):
    kw.setdefault("garbage", 3)
    kw.setdefault("deflate", True)
    return doc.tobytes(**kw)


def _zip(items):
    """items: [(name, bytes)] -> zip bytes. Names keep Arabic (UTF-8 flag)."""
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in items:
            z.writestr(name, data)
    return buf.getvalue()


def _stem(filename, fallback="ملف"):
    stem = os.path.splitext(os.path.basename(filename or ""))[0].strip()
    return stem or fallback


# ------------------------------------------------------------------- tools
def merge_pdfs(files, password=""):
    """files: [(filename, bytes)] in user order -> one PDF."""
    if len(files) < 2:
        raise ToolError("اختر ملفين PDF على الأقل للدمج")
    if len(files) > MAX_FILES:
        raise ToolError(f"الحد الأقصى {MAX_FILES} ملفًا في المرة الواحدة")
    out = pymupdf.open()
    per_file = []
    for name, data in files:
        doc = _open(data, password)
        out.insert_pdf(doc)
        per_file.append({"file": name, "pages": doc.page_count})
        doc.close()
    if out.page_count > MAX_PAGES:
        raise ToolError(f"الناتج كبير جدًا ({out.page_count} صفحة) — الحد {MAX_PAGES}")
    data = _save(out)
    return data, "merged.pdf", {"pages": out.page_count, "files": per_file,
                                 "size": len(data)}


def split_pdf(data, mode="ranges", ranges="", password="", stem="ملف"):
    """mode='ranges': '1-3,5' each comma part = one output file.
    mode='every': one PDF per page. 1 output -> PDF, many -> ZIP."""
    doc = _open(data, password)
    total = doc.page_count
    groups = []  # (label, [0-based pages])
    if mode == "every":
        groups = [(f"صفحة-{i + 1}", [i]) for i in range(total)]
    else:
        spec = (ranges or "").translate(_AR_DIGITS)
        parts = [p for p in re.split(r"[,،;]+", spec) if p.strip()]
        if not parts:
            raise ToolError("اكتب نطاقات التقسيم، مثال: 1-3، 4-6")
        for part in parts:
            pages = parse_pages(part, total)
            label = (f"صفحات-{pages[0] + 1}-{pages[-1] + 1}"
                     if len(pages) > 1 else f"صفحة-{pages[0] + 1}")
            groups.append((label, pages))
    outputs = []
    for label, pages in groups:
        part_doc = pymupdf.open()
        for p in pages:
            part_doc.insert_pdf(doc, from_page=p, to_page=p)
        outputs.append((f"{stem}-{label}.pdf", _save(part_doc)))
        part_doc.close()
    report = {"pages": total, "parts": len(outputs),
              "part_pages": [len(p) for _, p in groups]}
    if len(outputs) == 1:
        return outputs[0][1], "split.pdf", report
    return _zip(outputs), "split.zip", report


_COMPRESS_LEVELS = {  # level -> (target dpi, jpeg quality, label)
    "low":     (200, 85, "خفيف — جودة عالية"),
    "medium":  (150, 72, "متوسط — موصى به"),
    "high":    (110, 58, "قوي"),
    "extreme": (72,  42, "أقصى ضغط — للمعاينة والمشاركة السريعة"),
}


def compress_pdf(data, level="medium", password=""):
    if level not in _COMPRESS_LEVELS:
        raise ToolError("اختر مستوى ضغط صحيحًا")
    dpi, quality, label = _COMPRESS_LEVELS[level]
    doc = _open(data, password)
    before = len(data)
    # Re-encode embedded images down to the target dpi/quality (the real
    # size win), then garbage-collect + deflate streams. Text stays text.
    try:
        doc.rewrite_images(dpi_target=dpi, dpi_threshold=dpi + 10,
                           quality=quality)
    except Exception:
        pass  # image-less / odd PDFs still get stream compression below
    out = _save(doc, garbage=4, deflate=True, deflate_images=True,
                deflate_fonts=True, clean=True)
    # Never hand back a bigger file pretending it is "compressed".
    if len(out) >= before:
        out, note = data, "الملف مضغوط أصلًا — أعدنا الأصلي كما هو"
    else:
        note = label
    saved = before - len(out)
    return out, "compressed.pdf", {
        "pages": doc.page_count, "level": level, "note": note,
        "size_before": before, "size_after": len(out),
        "saved_bytes": saved,
        "saved_percent": round(100 * saved / before, 1) if before else 0}


def rotate_pdf(data, angle=90, pages="", password=""):
    if angle not in (90, 180, 270, -90):
        raise ToolError("زاوية التدوير يجب أن تكون 90 أو 180 أو 270")
    doc = _open(data, password)
    targets = parse_pages(pages, doc.page_count) if pages.strip() \
        else list(range(doc.page_count))
    for p in targets:
        page = doc[p]
        page.set_rotation((page.rotation + angle) % 360)
    out = _save(doc)
    return out, "rotated.pdf", {"pages": doc.page_count,
                                 "rotated": len(targets), "angle": angle,
                                 "size": len(out)}


def pages_pdf(data, op="extract", pages="", password=""):
    """op='extract' keep only listed pages; op='delete' remove them."""
    doc = _open(data, password)
    listed = parse_pages(pages, doc.page_count)
    if op == "delete":
        keep = [p for p in range(doc.page_count) if p not in set(listed)]
        if not keep:
            raise ToolError("لا يمكن حذف كل الصفحات")
    elif op == "extract":
        keep = listed
    else:
        raise ToolError("عملية غير معروفة")
    out_doc = pymupdf.open()
    for p in keep:
        out_doc.insert_pdf(doc, from_page=p, to_page=p)
    out = _save(out_doc)
    suffix = "extracted.pdf" if op == "extract" else "trimmed.pdf"
    return out, suffix, {"pages_before": doc.page_count,
                          "pages_after": len(keep), "size": len(out)}


def pdf_to_images(data, fmt="png", dpi=150, pages="", password="",
                  stem="ملف"):
    if fmt not in ("png", "jpg"):
        raise ToolError("اختر PNG أو JPG")
    dpi = max(72, min(int(dpi or 150), 300))
    doc = _open(data, password)
    targets = parse_pages(pages, doc.page_count) if pages.strip() \
        else list(range(doc.page_count))
    zoom = dpi / 72.0
    items = []
    for p in targets:
        pix = doc[p].get_pixmap(matrix=pymupdf.Matrix(zoom, zoom),
                                alpha=False)
        img = pix.tobytes("png" if fmt == "png" else "jpeg",
                          jpg_quality=88)
        items.append((f"{stem}-صفحة-{p + 1}.{fmt}", img))
    report = {"pages": doc.page_count, "images": len(items), "dpi": dpi,
              "format": fmt}
    if len(items) == 1:
        return items[0][1], f"page.{fmt}", report
    return _zip(items), "images.zip", report


def images_to_pdf(files, page_size="fit", margin_mm=0):
    """files: [(filename, bytes)] PNG/JPG/WebP/BMP/GIF -> one PDF,
    one image per page, EXIF orientation honoured, order preserved."""
    if not files:
        raise ToolError("اختر صورة واحدة على الأقل")
    if len(files) > MAX_FILES:
        raise ToolError(f"الحد الأقصى {MAX_FILES} صورة في المرة الواحدة")
    from PIL import Image, ImageOps  # explicit dep at merge time
    A4 = (595.28, 841.89)
    margin = max(0, min(float(margin_mm or 0), 50)) * 72 / 25.4
    doc = pymupdf.open()
    for name, data in files:
        try:
            img = ImageOps.exif_transpose(Image.open(io.BytesIO(data)))
            img.load()
        except Exception:
            raise ToolError(f"تعذر قراءة الصورة: {name}")
        if img.mode in ("RGBA", "LA", "P"):
            bg = Image.new("RGB", img.size, "white")
            bg.paste(img, mask=img.convert("RGBA").split()[-1])
            img = bg
        elif img.mode != "RGB":
            img = img.convert("RGB")
        buf = io.BytesIO()
        img.save(buf, "JPEG", quality=90)
        jpeg = buf.getvalue()
        if page_size == "a4":
            pw, ph = A4
            if img.width > img.height:
                pw, ph = ph, pw
        else:  # fit: page = image size at 96 dpi
            pw, ph = img.width * 72 / 96, img.height * 72 / 96
        page = doc.new_page(width=pw, height=ph)
        rect = pymupdf.Rect(margin, margin, pw - margin, ph - margin)
        page.insert_image(rect, stream=jpeg, keep_proportion=True)
    out = _save(doc)
    return out, "images.pdf", {"pages": doc.page_count, "images": len(files),
                                "size": len(out)}


# ------------------------------------------------------------- Flask layer
_MIME = {"pdf": "application/pdf", "zip": "application/zip",
         "png": "image/png", "jpg": "image/jpeg"}


def register(app, store, public_base):
    """Attach /api/tools/<tool> to the existing app. `store` is app.py's
    STORE dict, `public_base` its https-forcing helper — so downloads use
    the exact same token route and mixed-content fix as /api/convert."""
    from flask import request, Response

    def finish(data, out_name, report):
        token = secrets.token_urlsafe(18)
        store[token] = (data, out_name, time.time() + 1800)
        for k in [k for k, v in store.items() if v[2] < time.time()]:
            store.pop(k, None)
        return {"ok": True, "token": token,
                "download_url": f"{public_base()}/download/{token}",
                "filename": out_name, "report": report}

    def one_pdf():
        f = request.files.get("pdf")
        if not f or not f.filename.lower().endswith(".pdf"):
            raise ToolError("اختر ملف PDF صحيحًا")
        return f, f.read()

    def many(field, exts):
        files = [f for f in request.files.getlist(field) if f.filename]
        for f in files:
            if not f.filename.lower().endswith(exts):
                raise ToolError(f"نوع ملف غير مدعوم: {f.filename}")
        return [(f.filename, f.read()) for f in files]

    @app.route("/api/tools/<tool>", methods=["OPTIONS"])
    def tools_preflight(tool):
        return Response(status=204)

    @app.post("/api/tools/<tool>")
    def tools_dispatch(tool):
        form = request.form
        pw = form.get("password", "")
        try:
            if tool == "merge":
                files = many("pdfs", (".pdf",))
                data, suffix, report = merge_pdfs(files, pw)
                name = f"{_stem(files[0][0])}-merged.pdf" if files \
                    else "merged.pdf"
            elif tool == "split":
                f, raw = one_pdf()
                data, suffix, report = split_pdf(
                    raw, form.get("mode", "ranges"), form.get("ranges", ""),
                    pw, _stem(f.filename))
                name = f"{_stem(f.filename)}-{suffix}"
            elif tool == "compress":
                f, raw = one_pdf()
                data, suffix, report = compress_pdf(
                    raw, form.get("level", "medium"), pw)
                name = f"{_stem(f.filename)}-{suffix}"
            elif tool == "rotate":
                f, raw = one_pdf()
                data, suffix, report = rotate_pdf(
                    raw, int(form.get("angle", 90)), form.get("pages", ""), pw)
                name = f"{_stem(f.filename)}-{suffix}"
            elif tool == "pages":
                f, raw = one_pdf()
                data, suffix, report = pages_pdf(
                    raw, form.get("op", "extract"), form.get("pages", ""), pw)
                name = f"{_stem(f.filename)}-{suffix}"
            elif tool == "pdf-to-images":
                f, raw = one_pdf()
                data, suffix, report = pdf_to_images(
                    raw, form.get("format", "png"),
                    int(form.get("dpi", 150)), form.get("pages", ""), pw,
                    _stem(f.filename))
                name = f"{_stem(f.filename)}-{suffix}"
            elif tool == "images-to-pdf":
                files = many("images", (".png", ".jpg", ".jpeg", ".webp",
                                        ".bmp", ".gif"))
                data, suffix, report = images_to_pdf(
                    files, form.get("page_size", "fit"),
                    form.get("margin_mm", 0))
                name = f"{_stem(files[0][0], 'صور')}-{suffix}" if files \
                    else "images.pdf"
            else:
                return {"ok": False, "error": "أداة غير معروفة"}, 404
        except ToolError as e:
            return {"ok": False, "error": str(e)}, 422
        except Exception as e:  # honest, Arabic, no stack leak
            return {"ok": False, "error": f"تعذر تنفيذ العملية: {e}"}, 422
        return finish(data, name, report)

    @app.get("/api/tools")
    def tools_index():
        return {"ok": True, "tools": [
            "merge", "split", "compress", "rotate", "pages",
            "pdf-to-images", "images-to-pdf"]}
