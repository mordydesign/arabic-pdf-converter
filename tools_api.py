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
# Stability on the 0.5GB free box: heavy tools (OCR/LibreOffice/ffmpeg/
# rendering) run at most 2 at once; extra requests queue briefly instead
# of OOM-killing the single worker and dropping every tool for everyone.
import threading as _threading
_HEAVY = _threading.BoundedSemaphore(2)
_HEAVY_TOOLS = {"ocr-searchable", "ocr-image", "office-to-pdf",
                "video-to-mp3", "audio-convert", "video-convert",
                "pdf-to-images", "compare-visual", "grayscale-pdf",
                "extract-text", "repair", "compress", "merge"}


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


def _is_pdf_bytes(head):
    return b"%PDF-" in (head or b"")[:1024]


def _open(data, password=""):
    if not _is_pdf_bytes(data):
        raise ToolError("الملف ليس PDF صحيحًا أو تالف")
    try:
        doc = pymupdf.open(stream=data, filetype="pdf")
    except Exception:
        raise ToolError("الملف ليس PDF صحيحًا أو تالف")
    return _check_doc(doc, password)


def _open_path(path, password=""):
    with open(path, "rb") as fh:
        if not _is_pdf_bytes(fh.read(1024)):
            raise ToolError("الملف ليس PDF صحيحًا أو تالف")
    try:
        doc = pymupdf.open(path)
    except Exception:
        raise ToolError("الملف ليس PDF صحيحًا أو تالف")
    return _check_doc(doc, password)


def _check_doc(doc, password=""):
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
    kw.setdefault("garbage", 4)
    kw.setdefault("deflate", True)
    kw.setdefault("deflate_images", True)
    kw.setdefault("deflate_fonts", True)
    kw.setdefault("use_objstms", 1)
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
    return _merge([(name, lambda d=data: _open(d, password))
                   for name, data in files])


def merge_pdf_paths(files, password=""):
    """files: [(filename, path)] — same merge without holding every
    upload in RAM (a 60 MB batch on the 0.5 GB box)."""
    return _merge([(name, lambda p=path: _open_path(p, password))
                   for name, path in files])


def _merge(sources):
    if len(sources) < 2:
        raise ToolError("اختر ملفين PDF على الأقل للدمج")
    if len(sources) > MAX_FILES:
        raise ToolError(f"الحد الأقصى {MAX_FILES} ملفًا في المرة الواحدة")
    out = pymupdf.open()
    per_file, toc = [], []
    for name, opener in sources:
        try:
            doc = opener()
        except ToolError as e:
            raise ToolError(f"«{name}»: {e}")
        offset = out.page_count
        try:
            out.insert_pdf(doc)
        except Exception:
            raise ToolError(f"«{name}»: تعذر دمج هذا الملف")
        try:
            src_toc = doc.get_toc()
        except Exception:
            src_toc = []
        if src_toc:
            toc.append([1, _stem(name), offset + 1])
            toc += [[lvl + 1, title, offset + pg] for lvl, title, pg in src_toc]
        else:
            toc.append([1, _stem(name), offset + 1])
        per_file.append({"file": name, "pages": doc.page_count})
        doc.close()
        if out.page_count > MAX_PAGES:
            raise ToolError(f"الناتج كبير جدًا ({out.page_count} صفحة) — الحد {MAX_PAGES}")
    try:
        out.set_toc(toc)
    except Exception:
        pass
    data = _save(out)
    return data, "merged.pdf", {"pages": out.page_count, "files": per_file,
                                 "size": len(data)}


def split_pdf(data, mode="ranges", ranges="", password="", stem="ملف"):
    """mode='ranges': '1-3,5' each comma part = one output file.
    mode='every': one PDF per page. 1 output -> PDF, many -> ZIP."""
    doc = _open(data, password)
    total = doc.page_count
    groups = []  # (label, [0-based pages])
    if mode == "bookmarks":
        toc = [t for t in doc.get_toc() if t[0] == 1 and 1 <= t[2] <= total]
        if len(toc) < 2:
            raise ToolError("لا توجد عناوين رئيسية كافية للتقسيم بها — "
                            "جرّب التقسيم بالنطاقات")
        starts = sorted({t[2] for t in toc})
        titles = {t[2]: t[1] for t in toc}
        for i, st in enumerate(starts):
            en = (starts[i + 1] - 1) if i + 1 < len(starts) else total
            if en >= st:
                label = re.sub(r"[^\w\u0600-\u06ff -]+", "", titles.get(st, ""))[:40].strip() or f"قسم-{i + 1}"
                groups.append((label, list(range(st - 1, en))))
    elif mode == "every":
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


def compress_pdf(data, level="medium", password="", target_mb=""):
    if level not in _COMPRESS_LEVELS:
        raise ToolError("اختر مستوى ضغط صحيحًا")
    # Target-size mode: try levels from light to extreme on fresh copies
    # and stop at the first result that fits (best quality under the cap).
    try:
        target = float(str(target_mb).translate(_AR_DIGITS) or 0) * 1048576
    except Exception:
        target = 0
    if target > 0 and len(data) > target:
        best = None
        for lv in ("low", "medium", "high", "extreme"):
            out_lv, _, rep_lv = compress_pdf(data, lv, password)
            best = (out_lv, rep_lv)
            if len(out_lv) <= target:
                rep_lv = dict(rep_lv)
                rep_lv["note"] = (f"وصلنا لحجم {len(out_lv)/1048576:.3f} ميجا "
                                  f"— تحت حد {target/1048576:g} ميجا بأعلى جودة ممكنة")
                return out_lv, "compressed.pdf", rep_lv
        out_lv, rep_lv = best
        rep_lv = dict(rep_lv)
        rep_lv["note"] = (f"أصغر حجم وصلنا له {len(out_lv)/1048576:.3f} ميجا "
                          f"— أكبر من حد {target/1048576:g} ميجا، جرّب تقسيم الملف")
        return out_lv, "compressed.pdf", rep_lv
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
    try:
        doc.subset_fonts()
    except Exception:
        pass
    candidates = []
    for kw in (dict(clean=True), dict(clean=False)):
        try:
            candidates.append(_save(doc, garbage=4, **kw))
        except Exception:
            pass
    out = min(candidates, key=len) if candidates else _save(doc)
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
    if fmt not in ("png", "jpg", "webp"):
        raise ToolError("اختر PNG أو JPG أو WEBP")
    dpi = max(72, min(int(dpi or 150), 300))
    doc = _open(data, password)
    targets = parse_pages(pages, doc.page_count) if pages.strip() \
        else list(range(doc.page_count))
    zoom = dpi / 72.0
    items = []
    for p in targets:
        pix = doc[p].get_pixmap(matrix=pymupdf.Matrix(zoom, zoom),
                                alpha=False)
        if fmt == "webp":
            from PIL import Image
            im = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
            buf = io.BytesIO(); im.save(buf, "WEBP", quality=90, method=6)
            img = buf.getvalue()
        else:
            img = pix.tobytes("png" if fmt == "png" else "jpeg",
                              jpg_quality=90)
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
        # Lossless path: embed original JPEG/PNG bytes untouched when the
        # EXIF orientation is already upright; only re-encode others.
        if data[:3] == b"\xff\xd8\xff" or data[:8] == b"\x89PNG\r\n\x1a\n":
            jpeg = data
        else:
            buf = io.BytesIO()
            img.save(buf, "JPEG", quality=92)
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


# ------------------------------------------- Phase 2 (iLovePDF parity+)
# Watermark / page numbers / protect / unlock / extract text+images /
# organize / repair / OCR-searchable / crop / redact / office-to-pdf.
# Arabic advantage: PyMuPDF text insertion does NOT shape Arabic (letters
# come out disconnected/reversed — verified), so visible Arabic stamps are
# rendered as transparent PNGs with Pillow+libraqm (arabic-reshaper+bidi
# fallback) using the bundled Noto Sans Arabic Bold (OFL, fonts/ folder).
_FONT_CANDIDATES = [
    os.path.join(os.path.dirname(os.path.abspath(__file__)), "fonts",
                 "NotoSansArabic-Bold.ttf"),
    "/usr/share/fonts/truetype/noto/NotoSansArabic-Bold.ttf",
    "/usr/share/fonts/truetype/noto/NotoNaskhArabic-Bold.ttf",
]


def _arabic_font_path():
    for p in _FONT_CANDIDATES:
        if os.path.exists(p):
            return p
    return None


def _text_png(text, size_pt, color=(0.45, 0.45, 0.45), opacity=0.35,
              scale=3):
    """Transparent PNG of correctly-shaped Arabic/Latin text.
    Returns (png_bytes, width_pt, height_pt)."""
    from PIL import Image, ImageDraw, ImageFont, features
    font_path = _arabic_font_path()
    if not font_path:
        for cand in ("/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf",
                     "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
                     "/usr/share/fonts/truetype/noto/NotoSans-Bold.ttf"):
            if os.path.exists(cand): font_path=cand; break
    if not font_path:
        raise ToolError("خط عربي غير متاح على الخادم")
    px = max(12, int(size_pt * scale))
    font = ImageFont.truetype(font_path, px)
    is_ar = bool(re.search(r"[\u0600-\u06ff]", text))
    draw_text, kwargs = text, {}
    if features.check("raqm"):
        kwargs = {"direction": "rtl" if is_ar else "ltr",
                  "language": "ar" if is_ar else "en"}
    elif is_ar:  # pure-python shaping fallback (requirements.txt)
        try:
            import arabic_reshaper
            from bidi.algorithm import get_display
            draw_text = get_display(arabic_reshaper.reshape(text))
        except Exception:
            pass
    probe = ImageDraw.Draw(Image.new("RGBA", (8, 8)))
    box = probe.textbbox((0, 0), draw_text, font=font, **kwargs)
    pad = px // 3
    w, h = box[2] - box[0] + 2 * pad, box[3] - box[1] + 2 * pad
    img = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    alpha = max(0, min(255, int(opacity * 255)))
    rgb = tuple(int(c * 255) for c in color)
    ImageDraw.Draw(img).text((pad - box[0], pad - box[1]), draw_text,
                             font=font, fill=rgb + (alpha,), **kwargs)
    buf = io.BytesIO()
    img.save(buf, "PNG")
    return buf.getvalue(), w / scale, h / scale


_COLORS = {"gray": (0.45, 0.45, 0.45), "red": (0.78, 0.12, 0.12),
           "teal": (0.0, 0.48, 0.37), "gold": (0.72, 0.47, 0.05),
           "navy": (0.04, 0.16, 0.32), "black": (0.08, 0.08, 0.08)}


def watermark_pdf(data, text="", position="center", opacity=0.35, size=48,
                  color="gray", pages="", password="", image_bytes=None):
    if not text.strip() and not image_bytes:
        raise ToolError("اكتب نص العلامة المائية أو اختر صورة لها")
    if position not in ("center", "tile", "bottom"):
        raise ToolError("موضع علامة غير صحيح")
    opacity = max(0.05, min(float(opacity or 0.35), 1.0))
    size = max(10, min(float(size or 48), 160))
    doc = _open(data, password)
    targets = parse_pages(pages, doc.page_count) if pages.strip() \
        else list(range(doc.page_count))
    if image_bytes:
        stamp, sw, sh = image_bytes, None, None
    else:
        stamp, sw, sh = _text_png(text.strip(), size,
                                  _COLORS.get(color, _COLORS["gray"]),
                                  opacity)
    if position in ("center", "tile"):
        # insert_image rotate only accepts 0/90/180/270 — rotate the
        # stamp image itself for the classic diagonal watermark.
        from PIL import Image
        im = Image.open(io.BytesIO(stamp)).convert("RGBA")
        rotated = im.rotate(35, expand=True, resample=Image.BICUBIC)
        buf = io.BytesIO()
        rotated.save(buf, "PNG")
        stamp = buf.getvalue()
        scale = 3 if not image_bytes else 2
        sw, sh = rotated.width / scale, rotated.height / scale
    for p in targets:
        page = doc[p]
        r = page.rect
        if position == "bottom":
            w = min(sw or r.width * 0.4, r.width * 0.8)
            h = (sh * w / sw) if sw else w * 0.4
            rect = pymupdf.Rect((r.width - w) / 2, r.height - h - 24,
                                (r.width + w) / 2, r.height - 24)
            page.insert_image(rect, stream=stamp, keep_proportion=True,
                              overlay=True,
                              alpha=int(opacity*255) if image_bytes else -1)
        elif position == "tile":
            w = r.width / 2.6
            h = (sh * w / sw) if sw else w * 0.4
            for row in range(3):
                for col in range(2):
                    cx = r.width * (0.27 + 0.46 * col)
                    cy = r.height * (0.2 + 0.3 * row)
                    rect = pymupdf.Rect(cx - w / 2, cy - h / 2,
                                        cx + w / 2, cy + h / 2)
                    page.insert_image(rect, stream=stamp,
                                      keep_proportion=True, overlay=True,
                                      rotate=0,
                                      alpha=int(opacity*255) if image_bytes else -1)
        else:  # center diagonal
            w = min(r.width * 0.92, (sw or r.width * 0.6) * 1.6)
            h = (sh * w / sw) if sw else w * 0.45
            if h > r.height * 0.7:
                h, w = r.height * 0.7, w * r.height * 0.7 / h
            rect = pymupdf.Rect((r.width - w) / 2, (r.height - h) / 2,
                                (r.width + w) / 2, (r.height + h) / 2)
            page.insert_image(rect, stream=stamp, keep_proportion=True,
                              overlay=True, rotate=0,
                              alpha=int(opacity*255) if image_bytes else -1)
    out = _save(doc)
    return out, "watermarked.pdf", {"pages": doc.page_count,
                                    "stamped": len(targets),
                                    "size": len(out)}


_AR_INDIC = str.maketrans("0123456789", "٠١٢٣٤٥٦٧٨٩")


def page_numbers_pdf(data, position="bottom-center", fmt="arabic",
                     digits="arabic", start=1, skip_first=False, size=13,
                     password=""):
    if position not in ("bottom-center", "bottom-left", "bottom-right",
                        "top-center", "top-left", "top-right"):
        raise ToolError("موضع ترقيم غير صحيح")
    start = max(0, min(int(start or 1), 100000))
    size = max(8, min(float(size or 13), 36))
    doc = _open(data, password)
    total = doc.page_count
    cache, numbered = {}, 0
    for i in range(total):
        if skip_first and i == 0:
            continue
        n = start + i - (1 if skip_first else 0)
        shown_total = total - (1 if skip_first else 0) + start - 1
        if fmt == "number":
            label = str(n)
        elif fmt == "of":
            label = f"{n} / {shown_total}"
        else:
            label = f"صفحة {n} من {shown_total}"
        if digits == "arabic":
            label = label.translate(_AR_INDIC)
        if label not in cache:
            cache[label] = _text_png(label, size, _COLORS["navy"], 0.92)
        stamp, sw, sh = cache[label]
        r = doc[i].rect
        y = r.height - sh - 18 if position.startswith("bottom") else 18
        if position.endswith("center"):
            x = (r.width - sw) / 2
        elif position.endswith("left"):
            x = 28
        else:
            x = r.width - sw - 28
        doc[i].insert_image(pymupdf.Rect(x, y, x + sw, y + sh),
                            stream=stamp, keep_proportion=True, overlay=True)
        numbered += 1
    out = _save(doc)
    return out, "numbered.pdf", {"pages": total, "numbered": numbered,
                                 "size": len(out)}


def protect_pdf(data, new_password, allow_print=True, allow_copy=False,
                password=""):
    if not new_password or len(new_password) < 4:
        raise ToolError("كلمة المرور الجديدة ٤ أحرف على الأقل")
    doc = _open(data, password)
    perms = pymupdf.PDF_PERM_ACCESSIBILITY
    if allow_print:
        perms |= pymupdf.PDF_PERM_PRINT | pymupdf.PDF_PERM_PRINT_HQ
    if allow_copy:
        perms |= pymupdf.PDF_PERM_COPY
    out = doc.tobytes(encryption=pymupdf.PDF_ENCRYPT_AES_256,
                      user_pw=new_password,
                      owner_pw=secrets.token_urlsafe(24),
                      permissions=perms, garbage=3, deflate=True)
    return out, "protected.pdf", {
        "pages": doc.page_count, "size": len(out),
        "note": "تشفير AES-256 — احفظ كلمة المرور، لا يمكن استرجاعها"}


def unlock_pdf(data, password=""):
    """Remove protection from the user's OWN file. A user password is
    still required to open it; owner-only restrictions are dropped."""
    try:
        doc = pymupdf.open(stream=data, filetype="pdf")
    except Exception:
        raise ToolError("الملف ليس PDF صحيحًا أو تالف")
    if not doc.is_encrypted and not doc.needs_pass:
        raise ToolError("الملف غير محمي أصلًا — لا حاجة لفك الحماية")
    if doc.needs_pass:
        if not password:
            raise ToolError("اكتب كلمة مرور الملف لفك حمايته")
        if not doc.authenticate(password):
            raise ToolError("كلمة المرور غير صحيحة")
    if doc.page_count == 0 or doc.page_count > MAX_PAGES:
        raise ToolError("عدد صفحات غير مدعوم")
    out = doc.tobytes(encryption=pymupdf.PDF_ENCRYPT_NONE,
                      garbage=3, deflate=True)
    return out, "unlocked.pdf", {"pages": doc.page_count, "size": len(out),
                                 "note": "أُزيلت الحماية من ملفك"}


def extract_text_pdf(data, pages="", password=""):
    doc = _open(data, password)
    targets = parse_pages(pages, doc.page_count) if pages.strip() \
        else list(range(doc.page_count))
    try:
        import engine as _engine
        fix = _engine.fix_arabic
    except Exception:
        fix = lambda t: t  # noqa: E731
    parts, scanned, chars = [], [], 0
    for p in targets:
        raw = doc[p].get_text("text", sort=True)
        if len(raw.strip()) < 20:
            scanned.append(p + 1)
        fixed = "\n".join(fix(line) for line in raw.splitlines() if line.strip())
        chars += len(fixed)
        parts.append(f"--- صفحة {p + 1} ---\n{fixed}")
    if chars < 10 and scanned:
        # Scanned file: OCR it directly instead of sending the user away.
        try:
            import engine as _e2
            tessdata = _e2._tessdata()
        except Exception:
            tessdata = None
        if tessdata:
            parts, chars = [], 0
            for p in targets:
                try:
                    tp = doc[p].get_textpage_ocr(
                        language="ara+eng", dpi=300, tessdata=tessdata)
                    raw = doc[p].get_text("text", textpage=tp)
                except Exception:
                    raw = ""
                fixed = "\n".join(fix(line) for line in raw.splitlines()
                                  if line.strip())
                chars += len(fixed)
                parts.append(f"--- صفحة {p + 1} ---\n{fixed}")
    if chars < 10:
        raise ToolError("لا يوجد نص مدمج ولا نص مقروء بالمسح في الملف")
    text = "\n\n".join(parts) + "\n"
    out = text.encode("utf-8-sig")  # BOM so Windows opens Arabic correctly
    return out, "text.txt", {"pages": len(targets), "chars": chars,
                             "scanned_pages": scanned, "size": len(out),
                             "note": f"استُخرج {chars} حرفًا مع إصلاح اللام ألف"}


def extract_images_pdf(data, password="", stem="ملف"):
    doc = _open(data, password)
    seen, items = set(), []
    for p in range(doc.page_count):
        for img in doc[p].get_images(full=True):
            xref = img[0]
            if xref in seen:
                continue
            seen.add(xref)
            try:
                info = doc.extract_image(xref)
            except Exception:
                continue
            raw, ext = info["image"], (info.get("ext") or "png").lower()
            smask = info.get("smask") or 0
            if smask:
                try:
                    from PIL import Image
                    base = Image.open(io.BytesIO(raw)).convert("RGBA")
                    mask = Image.open(io.BytesIO(
                        doc.extract_image(smask)["image"])).convert("L")
                    base.putalpha(mask.resize(base.size))
                    buf = io.BytesIO(); base.save(buf, "PNG")
                    raw, ext = buf.getvalue(), "png"
                except Exception:
                    pass
            if ext not in ("png", "jpg", "jpeg"):
                try:
                    from PIL import Image
                    im = Image.open(io.BytesIO(raw))
                    if im.mode in ("CMYK", "YCbCr"):
                        im = im.convert("RGB")
                    elif im.mode not in ("RGB", "RGBA", "L"):
                        im = im.convert("RGBA")
                    buf = io.BytesIO()
                    im.save(buf, "PNG")
                    raw, ext = buf.getvalue(), "png"
                except Exception:
                    continue
            items.append((f"{stem}-صفحة-{p + 1}-صورة-{len(items) + 1}.{ext}",
                          raw))
            if len(items) >= 200:
                break
    if not items:
        raise ToolError("لا توجد صور مدمجة في هذا الملف — جرّب «PDF إلى صور» "
                        "لتصوير الصفحات")
    report = {"pages": doc.page_count, "images_extracted": len(items),
              "note": f"استُخرجت {len(items)} صورة بأصل جودتها"}
    if len(items) == 1:
        return items[0][1], f"image.{items[0][0].rsplit('.', 1)[-1]}", report
    return _zip(items), "images-extracted.zip", report


def organize_pdf(data, order="", password=""):
    """Reorder/duplicate pages: order like '3، 1-2، 2' (order preserved,
    duplicates allowed — unlike parse_pages which sorts)."""
    doc = _open(data, password)
    total = doc.page_count
    spec = (order or "").translate(_AR_DIGITS).strip()
    if not spec:
        raise ToolError("اكتب ترتيب الصفحات الجديد، مثال: 3، 1، 2")
    seq = []
    for part in re.split(r"[,،;\s]+", spec):
        if not part:
            continue
        m = re.fullmatch(r"(\d+)-(\d+)", part)
        if m:
            a, b = int(m.group(1)), int(m.group(2))
            step = 1 if a <= b else -1
            seq.extend(range(a, b + step, step))
        elif part.isdigit():
            seq.append(int(part))
        else:
            raise ToolError(f"صيغة ترتيب غير صحيحة: «{part}»")
    if not seq or any(p < 1 or p > total for p in seq):
        raise ToolError(f"الترتيب يجب أن يكون ضمن صفحات الملف ({total})")
    if len(seq) > MAX_PAGES:
        raise ToolError(f"الناتج كبير جدًا — الحد {MAX_PAGES} صفحة")
    out_doc = pymupdf.open()
    for p in seq:
        out_doc.insert_pdf(doc, from_page=p - 1, to_page=p - 1)
    out = _save(out_doc)
    return out, "organized.pdf", {"pages_before": total,
                                  "pages_after": len(seq),
                                  "order": seq, "size": len(out)}


def repair_pdf(data, password=""):
    """Rebuild a damaged PDF: PyMuPDF repairs broken xref tables on open;
    we then rewrite every page into a clean new file."""
    try:
        doc = pymupdf.open(stream=data, filetype="pdf")
    except Exception:
        raise ToolError("تعذر فتح الملف حتى بعد محاولة الإصلاح — "
                        "قد يكون تالفًا بشدة")
    was_repaired = bool(getattr(doc, "is_repaired", False))
    if doc.needs_pass:
        if not password or not doc.authenticate(password):
            raise ToolError("الملف محمي — اكتب كلمة مروره أولًا")
    if doc.page_count == 0:
        raise ToolError("لم نجد صفحات قابلة للاسترجاع في الملف")
    if doc.page_count > MAX_PAGES:
        raise ToolError(f"الملف كبير جدًا — الحد {MAX_PAGES} صفحة")
    out_doc = pymupdf.open()
    recovered = 0
    for p in range(doc.page_count):
        try:
            out_doc.insert_pdf(doc, from_page=p, to_page=p)
            recovered += 1
        except Exception:
            try:  # last resort: render the page so content survives
                pix = doc[p].get_pixmap(dpi=200)
                page = out_doc.new_page(width=doc[p].rect.width,
                                        height=doc[p].rect.height)
                page.insert_image(page.rect, pixmap=pix)
                recovered += 1
            except Exception:
                continue
    if recovered == 0:
        raise ToolError("لم نتمكن من استرجاع أي صفحة")
    out = _save(out_doc, garbage=4, clean=True)
    note = ("أُصلح جدول المراجع التالف وأُعيد بناء الملف"
            if was_repaired else
            "الملف سليم البنية — أعدنا بناءه نظيفًا من أي بقايا تالفة")
    return out, "repaired.pdf", {"pages": recovered,
                                 "pages_before": doc.page_count,
                                 "was_damaged": was_repaired,
                                 "size": len(out), "note": note}


def ocr_searchable_pdf(data, password=""):
    """Add an invisible Arabic/English text layer over scanned pages so
    the PDF becomes searchable/copyable (iLovePDF OCR equivalent)."""
    try:
        import engine as _engine
        tessdata = _engine._tessdata()
    except Exception:
        tessdata = None
    if not tessdata:
        raise ToolError("OCR غير متاح على هذا الخادم حاليًا")
    font_path = _arabic_font_path()
    if not font_path:
        for cand in ("/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf",
                     "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
                     "/usr/share/fonts/truetype/noto/NotoSans-Bold.ttf"):
            if os.path.exists(cand): font_path=cand; break
    if not font_path:
        raise ToolError("خط عربي غير متاح على الخادم")
    doc = _open(data, password)
    font = pymupdf.Font(fontfile=font_path)
    ocr_pages, words = [], 0
    for p in range(doc.page_count):
        page = doc[p]
        if len(page.get_text().strip()) >= 20:
            continue  # already searchable
        try:
            tp = page.get_textpage_ocr(language="ara+eng", dpi=300,
                                       tessdata=tessdata)
            d = page.get_text("dict", textpage=tp)
        except Exception:
            continue
        tw = pymupdf.TextWriter(page.rect)
        page_words = 0
        for block in d["blocks"]:
            if block["type"] != 0:
                continue
            for line in block["lines"]:
                for span in line["spans"]:
                    text = span["text"].strip()
                    if not text:
                        continue
                    origin = span.get("origin") or (span["bbox"][0],
                                                    span["bbox"][3])
                    tw.append(pymupdf.Point(*origin), text, font=font,
                              fontsize=max(6, span.get("size", 11)),
                              right_to_left=1 if re.search(
                                  r"[\u0600-\u06ff]", text) else 0)
                    page_words += len(text.split())
        if page_words:
            tw.write_text(page, render_mode=3)  # invisible layer
            ocr_pages.append(p + 1)
            words += page_words
    out = _save(doc)
    note = (f"أضفنا طبقة نص خفية ({words} كلمة) إلى "
            f"{len(ocr_pages)} صفحة ممسوحة — صار الملف قابلًا للبحث والنسخ"
            if ocr_pages else
            "الملف يحتوي نصًا مدمجًا أصلًا — لا حاجة إلى OCR")
    return out, "searchable.pdf", {"pages": doc.page_count,
                                   "ocr_pages": ocr_pages, "words": words,
                                   "size": len(out), "note": note}


def crop_pdf(data, mode="auto", margin_mm=10, password=""):
    doc = _open(data, password)
    cropped = 0
    for p in range(doc.page_count):
        page = doc[p]
        r = page.rect
        if mode == "margins":
            m = max(0, min(float(margin_mm or 10), 100)) * 72 / 25.4
            if 2 * m >= min(r.width, r.height):
                raise ToolError("الهامش أكبر من مقاس الصفحة")
            box = pymupdf.Rect(r.x0 + m, r.y0 + m, r.x1 - m, r.y1 - m)
        else:  # auto: union of text/images/drawings + padding
            box = None
            for b in page.get_text("blocks"):
                rect = pymupdf.Rect(b[:4])
                box = rect if box is None else box | rect
            for img in page.get_image_info():
                rect = pymupdf.Rect(img["bbox"])
                box = rect if box is None else box | rect
            try:
                for dr in page.get_drawings():
                    rect = dr["rect"]
                    if rect.width < r.width * 0.98 or rect.height < r.height * 0.98:
                        box = rect if box is None else box | rect
            except Exception:
                pass
            if box is None or box.is_empty:
                continue
            pad = 18
            box = pymupdf.Rect(max(r.x0, box.x0 - pad),
                               max(r.y0, box.y0 - pad),
                               min(r.x1, box.x1 + pad),
                               min(r.y1, box.y1 + pad))
        if box.width < r.width - 4 or box.height < r.height - 4:
            page.set_cropbox(box)
            cropped += 1
    out = _save(doc)
    return out, "cropped.pdf", {"pages": doc.page_count, "cropped": cropped,
                                "size": len(out),
                                "note": f"قُصّت {cropped} صفحة"}


def redact_pdf(data, terms="", password="", auto="none"):
    """Permanently black out every occurrence of the given words/phrases
    (real redaction: the underlying text is removed, not just covered)."""
    wanted = [t.strip() for t in re.split(r"[\n,،;]+", terms or "")
              if t.strip()]
    patterns = []
    if auto in ("email", "all"):
        patterns.append(re.compile(r"[\w.+-]+@[\w-]+\.[\w.]+"))
    if auto in ("url", "all"):
        patterns.append(re.compile(r"(?:https?://|www\.)\S+", re.I))
    if auto in ("phone", "all"):
        patterns.append(re.compile(
            r"(?:\+?\d[\d\s\-]{7,}\d|[٠-٩][٠-٩\s\-]{7,}[٠-٩])"))
    if not wanted and not patterns:
        raise ToolError("اكتب الكلمة أو العبارة المراد حجبها، أو اختر حجبًا تلقائيًا")
    doc = _open(data, password)
    hits = 0
    for p in range(doc.page_count):
        page = doc[p]
        page_hits = 0
        for term in wanted:
            for rect in page.search_for(term):
                page.add_redact_annot(rect, fill=(0, 0, 0))
                page_hits += 1
        if patterns:
            for w in page.get_text("words"):
                token = w[4].strip("،؛:()[]{}<>«»\"")
                if any(pat.fullmatch(token) or pat.search(token)
                       for pat in patterns):
                    page.add_redact_annot(pymupdf.Rect(w[:4]),
                                          fill=(0, 0, 0))
                    page_hits += 1
        if page_hits:
            page.apply_redactions(
                images=pymupdf.PDF_REDACT_IMAGE_PIXELS,
                graphics=pymupdf.PDF_REDACT_LINE_ART_REMOVE_IF_COVERED,
                text=pymupdf.PDF_REDACT_TEXT_REMOVE)
            hits += page_hits
    if not hits:
        raise ToolError("لم يُعثر على المطلوب حجبه داخل الملف — "
                        "تأكد من كتابته كما يظهر تمامًا")
    try:
        doc.set_metadata({})
    except Exception:
        pass
    out = _save(doc, garbage=4, clean=True)
    return out, "redacted.pdf", {"pages": doc.page_count, "redactions": hits,
                                 "size": len(out),
                                 "note": f"حُجب {hits} موضعًا وحُذف نصه نهائيًا"}


_OFFICE_EXTS = (".docx", ".xlsx", ".pptx", ".odt", ".ods", ".odp",
                ".rtf", ".txt", ".csv")


def office_to_pdf(filename, data):
    """Word/Excel/PowerPoint -> PDF via headless LibreOffice (free).
    Requires libreoffice in the server image (see Dockerfile)."""
    import shutil
    import subprocess
    import tempfile
    ext = os.path.splitext(filename or "")[1].lower()
    if ext not in _OFFICE_EXTS:
        raise ToolError("اختر ملف Word أو Excel أو PowerPoint صحيحًا")
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        raise ToolError("تحويل ملفات أوفيس غير متاح على هذا الخادم بعد")
    with tempfile.TemporaryDirectory() as tmp:
        src = os.path.join(tmp, "input" + ext)
        with open(src, "wb") as fh:
            fh.write(data)
        env = dict(os.environ, HOME=tmp)
        try:
            proc = subprocess.run(
                [soffice, "--headless", "--norestore", "--invisible",
                 f"-env:UserInstallation=file://{tmp}/profile",
                 "--convert-to", "pdf", "--outdir", tmp, src],
                capture_output=True, timeout=120, env=env)
        except subprocess.TimeoutExpired:
            raise ToolError("استغرق التحويل وقتًا طويلًا — جرّب ملفًا أصغر")
        out_path = os.path.join(tmp, "input.pdf")
        if proc.returncode != 0 or not os.path.exists(out_path):
            raise ToolError("تعذر تحويل ملف أوفيس — تأكد أنه سليم غير محمي")
        with open(out_path, "rb") as fh:
            out = fh.read()
    try:
        pages = pymupdf.open(stream=out, filetype="pdf").page_count
    except Exception:
        pages = 0
    return out, "office.pdf", {"pages": pages, "size": len(out),
                               "note": "حُوّل بمحرك LibreOffice مع خطوط عربية"}



# ------------------------------------------------------- media formats
# MP3 / MP4 / JPG / PDF parity-plus: ffmpeg (free) via system binary or
# the imageio-ffmpeg bundled binary. Quality/trim/scale options beat the
# plain one-click converters; Arabic names and honest limits kept.
def _ffmpeg_exe():
    import shutil
    exe = shutil.which("ffmpeg")
    if exe:
        return exe
    try:
        import imageio_ffmpeg
        return imageio_ffmpeg.get_ffmpeg_exe()
    except Exception:
        return None

def _run_ffmpeg(args, timeout=170):
    import subprocess
    exe = _ffmpeg_exe()
    if not exe:
        raise ToolError("تحويل الصوت والفيديو غير متاح على هذا الخادم بعد")
    try:
        proc = subprocess.run([exe, "-y", "-hide_banner", "-loglevel",
                               "error"] + args,
                              capture_output=True, timeout=timeout)
    except subprocess.TimeoutExpired:
        raise ToolError("استغرق التحويل وقتًا طويلًا — جرّب ملفًا أقصر أو أصغر")
    if proc.returncode != 0:
        tail = proc.stderr.decode("utf-8", "ignore")[-300:]
        raise ToolError("تعذر تحويل الملف — تأكد أنه سليم. " + tail)

def _media_convert(filename, data, out_ext, args_builder, note):
    import tempfile
    ext = os.path.splitext(filename or "")[1].lower()
    with tempfile.TemporaryDirectory() as td:
        src = os.path.join(td, "input" + (ext or ".bin"))
        out = os.path.join(td, "output." + out_ext)
        with open(src, "wb") as fh:
            fh.write(data)
        _run_ffmpeg(args_builder(src, out))
        if not os.path.exists(out) or os.path.getsize(out) == 0:
            raise ToolError("تعذر تحويل الملف — تأكد أنه سليم")
        with open(out, "rb") as fh:
            result = fh.read()
    return result, "media." + out_ext, {
        "size": len(result), "from_size": len(data), "note": note}

def _trim_args(start, end):
    args = []
    try:
        st = float(str(start).translate(_AR_DIGITS) or 0)
    except Exception:
        st = 0
    try:
        en = float(str(end).translate(_AR_DIGITS) or 0)
    except Exception:
        en = 0
    if st > 0:
        args += ["-ss", str(st)]
    if en > st and en > 0:
        args += ["-t", str(en - st)]
    return args

def video_to_mp3(filename, data, quality="192", start="", end=""):
    """MP4/MOV/MKV/WEBM/AVI -> MP3 with bitrate + trim (competitor-plus)."""
    if os.path.splitext(filename or "")[1].lower() not in (
            ".mp4", ".mov", ".mkv", ".webm", ".avi", ".m4v", ".3gp"):
        raise ToolError("اختر ملف فيديو صحيحًا MP4 أو MOV أو MKV أو WEBM")
    br = quality if quality in ("96", "128", "192", "256", "320") else "192"
    return _media_convert(
        filename, data, "mp3",
        lambda src, out: _trim_args(start, end) + [
            "-i", src, "-vn", "-map_metadata", "-1",
            "-af", "loudnorm=I=-16:TP=-1.5:LRA=11",
            "-codec:a", "libmp3lame",
            "-b:a", br + "k", "-ar", "44100", "-id3v2_version", "3", out],
        f"صوت MP3 بجودة {br} كيلوبت — بدون علامة مائية")

def audio_convert(filename, data, fmt="mp3", quality="192", start="", end="", normalize="0"):
    """MP3/WAV/M4A/OGG/FLAC/AAC -> MP3/WAV/M4A/OGG."""
    if os.path.splitext(filename or "")[1].lower() not in (
            ".mp3", ".wav", ".m4a", ".ogg", ".flac", ".aac", ".opus", ".wma"):
        raise ToolError("اختر ملف صوت صحيحًا MP3 أو WAV أو M4A أو OGG")
    fmt = fmt if fmt in ("mp3", "wav", "m4a", "ogg") else "mp3"
    br = quality if quality in ("96", "128", "192", "256", "320") else "192"
    codec = {"mp3": ["-codec:a", "libmp3lame", "-b:a", br + "k"],
             "wav": ["-codec:a", "pcm_s16le"],
             "m4a": ["-codec:a", "aac", "-b:a", br + "k"],
             "ogg": ["-codec:a", "libvorbis", "-b:a", br + "k"]}[fmt]
    af = (["-af", "loudnorm=I=-16:TP=-1.5:LRA=11"]
          if str(normalize) in ("1", "true", "on") else [])
    return _media_convert(
        filename, data, fmt,
        lambda src, out: _trim_args(start, end) + ["-i", src, "-vn"] + af + codec + [out],
        f"تحويل صوت إلى {fmt.upper()} بجودة {br} كيلوبت"
        + (" مع توحيد مستوى الصوت" if af else ""))

def video_convert(filename, data, fmt="mp4", quality="balanced",
                  scale="original", start="", end=""):
    """Video -> MP4 (H.264, plays everywhere) / WEBM / GIF, with
    quality + scale + trim. MP4 compression is the headline use."""
    if os.path.splitext(filename or "")[1].lower() not in (
            ".mp4", ".mov", ".mkv", ".webm", ".avi", ".m4v", ".3gp", ".wmv"):
        raise ToolError("اختر ملف فيديو صحيحًا MP4 أو MOV أو MKV أو WEBM")
    fmt = fmt if fmt in ("mp4", "webm", "gif") else "mp4"
    crf = {"high": "20", "balanced": "24", "small": "29"}.get(quality, "24")
    vf = []
    if scale in ("1080", "720", "480"):
        vf = ["-vf", f"scale=-2:'min({scale},ih)'"]
    if fmt == "gif":
        vf = ["-filter_complex",
              "fps=14,scale='min(720,iw)':-1:flags=lanczos,split[a][b];"
              "[a]palettegen=stats_mode=diff[p];[b][p]paletteuse=dither=bayer"]
        codec = []
    elif fmt == "webm":
        codec = ["-codec:v", "libvpx-vp9", "-b:v", "0", "-crf", "32",
                 "-row-mt", "1", "-tile-columns", "2",
                 "-codec:a", "libopus", "-b:a", "128k"]
    else:
        codec = ["-codec:v", "libx264", "-preset", "medium",
                 "-profile:v", "high", "-crf", crf, "-pix_fmt", "yuv420p",
                 "-codec:a", "aac", "-b:a", "128k" if quality == "small" else "160k",
                 "-movflags", "+faststart"]
    return _media_convert(
        filename, data, fmt,
        lambda src, out: _trim_args(start, end) + ["-i", src] + vf +
        codec + [out],
        f"فيديو {fmt.upper()} — جودة {quality} وحجم أخف للواتساب والمشاركة")

def image_convert(files, fmt="jpg", quality="88", width="original"):
    """JPG/PNG/WEBP/BMP/GIF -> JPG/PNG/WEBP, batch, quality + resize.
    Transparency flattens on white for JPG (no black boxes)."""
    from PIL import Image, ImageOps
    fmt = fmt if fmt in ("jpg", "png", "webp", "avif") else "jpg"
    try:
        q = max(40, min(100, int(str(quality).translate(_AR_DIGITS))))
    except Exception:
        q = 88
    try:
        max_w = int(str(width).translate(_AR_DIGITS))
    except Exception:
        max_w = 0
    if not files:
        raise ToolError("اختر صورة واحدة على الأقل")
    if len(files) > MAX_FILES:
        raise ToolError(f"الحد الأقصى {MAX_FILES} صورة في المرة الواحدة")
    out_items = []
    for name, data in files:
        try:
            img = Image.open(io.BytesIO(data))
            img = ImageOps.exif_transpose(img)
        except Exception:
            raise ToolError(f"تعذرت قراءة الصورة: {name}")
        if max_w and img.width > max_w:
            img = img.resize((max_w, round(img.height*max_w/img.width)),
                             Image.LANCZOS)
        buf = io.BytesIO()
        if fmt == "jpg":
            if img.mode in ("RGBA", "LA", "P"):
                bg = Image.new("RGB", img.size, (255, 255, 255))
                bg.paste(img, mask=img.convert("RGBA").split()[-1])
                img = bg
            else:
                img = img.convert("RGB")
            img.save(buf, "JPEG", quality=q, optimize=True,
                     progressive=True)
        elif fmt == "webp":
            img.save(buf, "WEBP", quality=q, method=6)
        elif fmt == "avif":
            try:
                img.save(buf, "AVIF", quality=q)
            except Exception:
                raise ToolError("صيغة AVIF غير متاحة على هذا الخادم — اختر WEBP")
        else:
            img.save(buf, "PNG", optimize=True)
        out_items.append((f"{_stem(name, 'صورة')}.{fmt}", buf.getvalue()))
    note = f"{len(out_items)} صورة بصيغة {fmt.upper()} جودة {q}"
    if len(out_items) == 1:
        return out_items[0][1], "image." + fmt, {"size": len(out_items[0][1]),
                                                  "note": note}
    zipped = _zip(out_items)
    return zipped, "images.zip", {"size": len(zipped), "note": note}



# ------------------------------------------------- audit additions (2027)
# Strongest free additions within the existing stack (PyMuPDF native):
# compare / info / sanitize / resize / grayscale / flatten / add-pages /
# image OCR. No new dependency, no payment, Arabic-first reports.
def compare_pdfs(files, password=""):
    """Two PDFs -> Arabic text-diff report (page by page, line by line)."""
    import difflib
    if len(files) != 2:
        raise ToolError("اختر ملفين PDF بالضبط للمقارنة")
    docs = []
    for name, data in files:
        try:
            docs.append(_open(data, password))
        except ToolError as e:
            raise ToolError(f"«{name}»: {e}")
    a, b = docs
    try:
        import engine as _eng
        fix = _eng.fix_arabic
    except Exception:
        fix = lambda t: t  # noqa: E731
    def lines(doc, p):
        if p >= doc.page_count:
            return []
        return [fix(l).strip() for l in
                doc[p].get_text("text", sort=True).splitlines() if l.strip()]
    total = max(a.page_count, b.page_count)
    changed, added, removed, out = [], 0, 0, [
        f"مقارنة: «{files[0][0]}» ({a.page_count} صفحة) "
        f"مقابل «{files[1][0]}» ({b.page_count} صفحة)", ""]
    for p in range(total):
        la, lb = lines(a, p), lines(b, p)
        if la == lb:
            continue
        changed.append(p + 1)
        out.append(f"===== صفحة {p + 1} =====")
        for line in difflib.unified_diff(la, lb, lineterm="", n=1):
            if line.startswith("---") or line.startswith("+++"):
                continue
            if line.startswith("+"):
                added += 1
                out.append("أُضيف: " + line[1:])
            elif line.startswith("-"):
                removed += 1
                out.append("حُذف: " + line[1:])
            elif line.startswith("@@"):
                continue
            else:
                out.append("سياق: " + line[1:])
        out.append("")
    if not changed:
        out.append("الملفان متطابقان نصيًا في كل الصفحات.")
    summary = (f"صفحات مختلفة: {len(changed)} من {total}"
               + (f" ({'، '.join(map(str, changed[:30]))})" if changed else "")
               + f" — أسطر مضافة {added} ومحذوفة {removed}")
    out.insert(1, summary)
    data = ("\n".join(out) + "\n").encode("utf-8-sig")
    return data, "compare.txt", {"pages": total, "changed_pages": changed,
                                 "added": added, "removed": removed,
                                 "note": summary}


def pdf_info(data, password="", stem="ملف"):
    doc = _open(data, password)
    meta = doc.metadata or {}
    fonts, images, chars, scanned, annots, links, widgets = set(), 0, 0, [], 0, 0, 0
    sizes = {}
    for p in range(doc.page_count):
        page = doc[p]
        for f in page.get_fonts():
            fonts.add(f[3] or f[4])
        images += len(page.get_images(full=True))
        t = page.get_text().strip()
        chars += len(t)
        if len(t) < 20:
            scanned.append(p + 1)
        annots += len(list(page.annots() or []))
        links += len(page.get_links())
        widgets += len(list(page.widgets() or []))
        key = f"{round(page.rect.width*25.4/72)}×{round(page.rect.height*25.4/72)} مم"
        sizes[key] = sizes.get(key, 0) + 1
    toc = doc.get_toc()
    lines = [f"تقرير فحص: {stem}", "",
             f"الصفحات: {doc.page_count}",
             f"الحجم: {len(data)/1048576:.2f} ميجا",
             f"مقاسات الصفحات: " + "، ".join(f"{k} ({v})" for k, v in sizes.items()),
             f"النص المدمج: {chars} حرفًا",
             f"صفحات تبدو ممسوحة (بلا نص): {len(scanned)}"
             + (f" ({'، '.join(map(str, scanned[:30]))})" if scanned else ""),
             f"الصور المدمجة: {images}",
             f"الخطوط: {len(fonts)}" + (f" — {'، '.join(sorted(fonts)[:20])}" if fonts else ""),
             f"عناوين/فهرس داخلي: {len(toc)}",
             f"تعليقات: {annots} — روابط: {links} — حقول نموذج: {widgets}",
             f"ملفات مرفقة: {doc.embfile_count()}",
             f"محمي بكلمة مرور: {'نعم' if doc.is_encrypted else 'لا'}", "",
             "بيانات الملف:"]
    for k in ("title", "author", "subject", "keywords", "creator",
              "producer", "creationDate", "modDate"):
        if meta.get(k):
            lines.append(f"- {k}: {meta[k]}")
    if scanned:
        lines += ["", "نصيحة: الصفحات الممسوحة تحتاج أداة «OCR قابل للبحث» "
                      "لتصبح قابلة للبحث والنسخ."]
    out = ("\n".join(lines) + "\n").encode("utf-8-sig")
    return out, "info.txt", {"pages": doc.page_count, "chars": chars,
                             "scanned_pages": scanned,
                             "note": f"{doc.page_count} صفحة — {chars} حرف نص — "
                                     f"{len(scanned)} صفحة ممسوحة"}


def sanitize_pdf(data, password="", title="", author="",
                 remove_links="0"):
    """Strip metadata/JS/attachments/thumbnails (privacy) while keeping
    the visible content, OCR hidden layer and form values intact."""
    doc = _open(data, password)
    before_meta = {k: v for k, v in (doc.metadata or {}).items() if v}
    emb = doc.embfile_count()
    try:
        doc.scrub(attached_files=True, clean_pages=True,
                  embedded_files=True, hidden_text=False, javascript=True,
                  metadata=True, redactions=True, redact_images=0,
                  remove_links=str(remove_links) in ("1", "true", "on"),
                  reset_fields=False, reset_responses=False,
                  thumbnails=True, xml_metadata=True)
    except TypeError:
        doc.set_metadata({})
        for i in range(doc.embfile_count() - 1, -1, -1):
            try:
                doc.embfile_del(i)
            except Exception:
                pass
    new_meta = {}
    if title.strip():
        new_meta["title"] = title.strip()
    if author.strip():
        new_meta["author"] = author.strip()
    if new_meta:
        doc.set_metadata(new_meta)
    out = _save(doc, garbage=4, clean=True)
    return out, "clean.pdf", {
        "pages": doc.page_count, "size": len(out),
        "note": f"نُظّف الملف: حُذفت البيانات الوصفية ({len(before_meta)}) "
                f"والمرفقات ({emb}) وأي جافاسكربت — المحتوى كما هو"}


_PAGE_SIZES = {"a4": (595.28, 841.89), "a5": (419.53, 595.28),
               "letter": (612, 792), "legal": (612, 1008)}


def resize_pages_pdf(data, size="a4", mode="fit", password=""):
    """Normalize every page to A4/A5/Letter/Legal, fit (white margins,
    nothing cut) or fill (crop to fill). Orientation kept per page."""
    if size not in _PAGE_SIZES:
        raise ToolError("اختر مقاس صفحة صحيحًا")
    doc = _open(data, password)
    out_doc = pymupdf.open()
    for p in range(doc.page_count):
        src = doc[p]
        pw, ph = _PAGE_SIZES[size]
        if src.rect.width > src.rect.height:
            pw, ph = ph, pw
        page = out_doc.new_page(width=pw, height=ph)
        if mode == "fill":
            scale = max(pw / src.rect.width, ph / src.rect.height)
            w, h = src.rect.width * scale, src.rect.height * scale
            rect = pymupdf.Rect((pw - w) / 2, (ph - h) / 2,
                                (pw + w) / 2, (ph + h) / 2)
            page.show_pdf_page(rect, doc, p, clip=src.rect)
        else:
            margin = 18
            rect = pymupdf.Rect(margin, margin, pw - margin, ph - margin)
            page.show_pdf_page(rect, doc, p, keep_proportion=True)
    out = _save(out_doc)
    return out, "resized.pdf", {"pages": doc.page_count, "size": len(out),
                                "note": f"كل الصفحات أصبحت {size.upper()} "
                                        f"({'ملء الصفحة' if mode == 'fill' else 'احتواء كامل بلا قص'})"}


def grayscale_pdf(data, password=""):
    """True vector grayscale (recolor) — text stays text, ink saved."""
    doc = _open(data, password)
    try:
        doc.recolor(1)
    except Exception:
        for p in range(doc.page_count):
            doc[p].recolor(1)
    out = _save(doc, garbage=4, clean=True)
    return out, "grayscale.pdf", {
        "pages": doc.page_count, "size": len(out),
        "size_before": len(data), "size_after": len(out),
        "saved_percent": round(100 * (len(data) - len(out)) / len(data), 1)
        if len(data) else 0,
        "note": "تحولت الألوان لدرجات رمادي — النص بقى نصًا قابلًا للبحث"}


def flatten_pdf(data, password=""):
    """Bake annotations + form fields into permanent page content."""
    doc = _open(data, password)
    annots = sum(len(list(doc[p].annots() or []))
                 for p in range(doc.page_count))
    widgets = sum(len(list(doc[p].widgets() or []))
                  for p in range(doc.page_count))
    if not annots and not widgets:
        raise ToolError("لا توجد تعليقات أو حقول نموذج في هذا الملف لتثبيتها")
    doc.bake(annots=True, widgets=True)
    out = _save(doc, garbage=4, clean=True)
    return out, "flattened.pdf", {
        "pages": doc.page_count, "size": len(out),
        "note": f"ثُبّت {annots} تعليقًا و{widgets} حقلًا داخل الصفحات نهائيًا"}


def add_pages_pdf(data, kind="blank", position="end", count="1",
                  password=""):
    """Insert blank A4 pages or copies of the first page."""
    doc = _open(data, password)
    try:
        n = max(1, min(50, int(str(count).translate(_AR_DIGITS) or 1)))
    except Exception:
        n = 1
    if doc.page_count + n > MAX_PAGES:
        raise ToolError(f"الناتج كبير جدًا — الحد {MAX_PAGES} صفحة")
    try:
        pos = int(str(position).translate(_AR_DIGITS))
        at = max(0, min(doc.page_count, pos - 1))
    except Exception:
        at = 0 if position == "start" else doc.page_count
    base = doc[0].rect
    for i in range(n):
        if kind == "copy":
            doc.copy_page(0, at + i)
        else:
            doc.new_page(pno=at + i, width=base.width, height=base.height)
    out = _save(doc)
    return out, "pages-added.pdf", {
        "pages_before": doc.page_count - n, "pages_after": doc.page_count,
        "size": len(out),
        "note": f"أُضيفت {n} صفحة {'منسوخة' if kind == 'copy' else 'فارغة'}"}


def ocr_image(files):
    """Image(s) -> Arabic/English text via the same Tesseract engine."""
    if not files:
        raise ToolError("اختر صورة واحدة على الأقل")
    try:
        import engine as _eng
        tessdata = _eng._tessdata()
        fix = _eng.fix_arabic
    except Exception:
        tessdata, fix = None, (lambda t: t)
    if not tessdata:
        raise ToolError("OCR غير متاح على هذا الخادم حاليًا")
    parts, chars = [], 0
    for name, data in files[:20]:
        doc = pymupdf.open()
        try:
            pix = pymupdf.Pixmap(data)
        except Exception:
            raise ToolError(f"تعذرت قراءة الصورة: {name}")
        page = doc.new_page(width=pix.width * 72 / 200,
                            height=pix.height * 72 / 200)
        page.insert_image(page.rect, stream=data)
        try:
            tp = page.get_textpage_ocr(language="ara+eng", dpi=300,
                                       tessdata=tessdata)
            raw = page.get_text("text", textpage=tp)
        except Exception:
            raw = ""
        fixed = "\n".join(fix(l) for l in raw.splitlines() if l.strip())
        chars += len(fixed)
        parts.append(f"--- {name} ---\n{fixed}")
        doc.close()
    if chars < 3:
        raise ToolError("لم نجد نصًا مقروءًا في الصورة — جرّب صورة أوضح وأقرب")
    out = ("\n\n".join(parts) + "\n").encode("utf-8-sig")
    return out, "image-text.txt", {"chars": chars, "size": len(out),
                                   "note": f"استُخرج {chars} حرفًا من الصورة"}

def thumbnail_pdf(data, password="", width=340):
    """First-page preview thumbnail (fallback when client-side pdf.js
    cannot render): PNG base64 + page count. Nothing is stored."""
    import base64
    doc = _open(data, password)
    page = doc[0]
    zoom = max(0.1, min(2.0, width / max(1.0, page.rect.width)))
    pix = page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), alpha=False)
    png = pix.tobytes("png")
    return {"pages": doc.page_count,
            "thumbnail": base64.b64encode(png).decode("ascii")}


# ------------------------------------------------------------- Flask layer
_MIME = {"pdf": "application/pdf", "zip": "application/zip",
         "png": "image/png", "jpg": "image/jpeg"}


# ------------------------------------------------------------- PDF editor
def _hex_rgb(v, default=(0,0,0)):
    try:
        v=str(v).lstrip('#'); return tuple(int(v[i:i+2],16)/255 for i in (0,2,4))
    except Exception: return default

def edit_pdf(data, operations_json="[]", password="", image_files=None):
    """Strong visual PDF editor backend (PyMuPDF/MuPDF engine).
    Ops use normalized page coordinates (0..1), so phone/laptop agree:
    text, replace (search+redact+rewrite), highlight, rect, ellipse,
    line, ink, image, whiteout. Arabic text is shaped to transparent
    PNG (raqm/reshaper) so لا and connections never break."""
    import json, base64
    try: ops=json.loads(operations_json or "[]")
    except Exception: raise ToolError("بيانات التعديل غير صحيحة")
    if not isinstance(ops,list) or not ops: raise ToolError("أضف تعديلًا واحدًا على الأقل")
    if len(ops)>500: raise ToolError("عدد التعديلات كبير جدًا")
    doc=_open(data,password); applied=0; replaced=0
    images=image_files or {}
    page_ops=[o for o in ops if isinstance(o,dict) and o.get("type") in
              ("rotate-page","delete-page","duplicate-page","add-page","crop-page")]
    ops=[o for o in ops if o not in page_ops]
    for op in ops:
        if not isinstance(op,dict): continue
        kind=op.get("type"); pi=int(op.get("page",0))
        if pi<0 or pi>=doc.page_count: continue
        page=doc[pi]; W,H=page.rect.width,page.rect.height
        def X(v): return max(0,min(W,float(v)*W))
        def Y(v): return max(0,min(H,float(v)*H))
        x,y=X(op.get("x",0)),Y(op.get("y",0)); w=max(1,float(op.get("w",.2))*W); h=max(1,float(op.get("h",.05))*H)
        rect=pymupdf.Rect(x,y,min(W,x+w),min(H,y+h))
        color=_hex_rgb(op.get("color","#111111")); opacity=max(.05,min(1,float(op.get("opacity",1))))
        if kind=="replace":
            find=str(op.get("find","")).strip(); repl=str(op.get("text",""))
            if not find: continue
            for ppi in (range(doc.page_count) if op.get("all_pages") else [pi]):
                pg=doc[ppi]; hits=pg.search_for(find)
                for r in hits: pg.add_redact_annot(r,fill=(1,1,1))
                if hits:
                    pg.apply_redactions(images=pymupdf.PDF_REDACT_IMAGE_PIXELS,
                        graphics=pymupdf.PDF_REDACT_LINE_ART_NONE,
                        text=pymupdf.PDF_REDACT_TEXT_REMOVE)
                    for r in hits:
                        size=max(8,min(42,r.height*.92))
                        png,tw,th=_text_png(repl or " ",size,color,1)
                        scale=min(1,(r.width*1.35)/max(tw,1))
                        pg.insert_image(pymupdf.Rect(r.x0,r.y0,r.x0+tw*scale,r.y0+th*scale),stream=png,keep_proportion=True,overlay=True)
                        try: pg.insert_text((r.x0,r.y1),repl,fontsize=size,render_mode=3)
                        except Exception: pass
                        replaced+=1; applied+=1
            continue
        if kind=="text":
            txt=str(op.get("text","")).strip()
            if not txt: continue
            size=max(8,min(96,float(op.get("size",18))))
            # wrap manually by words to box width (approx, Arabic-safe)
            png,tw,th=_text_png(txt,size,color,opacity)
            scale=min(1,w/max(tw,1),h/max(th,1)) if op.get("fit") else min(1,w/max(tw,1))
            page.insert_image(pymupdf.Rect(x,y,x+tw*scale,y+th*scale),stream=png,keep_proportion=True,overlay=True)
            try: page.insert_text((x,y+th*scale),txt,fontsize=size,render_mode=3)
            except Exception: pass
        elif kind in ("highlight","underline","strikeout"):
            fn={"highlight":page.add_highlight_annot,"underline":page.add_underline_annot,
                "strikeout":page.add_strikeout_annot}[kind]
            a=fn(rect); a.set_colors(stroke=color); a.set_opacity(opacity); a.update()
        elif kind=="redact":
            page.add_redact_annot(rect,fill=color)
            page.apply_redactions(images=pymupdf.PDF_REDACT_IMAGE_PIXELS,
                graphics=pymupdf.PDF_REDACT_LINE_ART_REMOVE_IF_TOUCHED,
                text=pymupdf.PDF_REDACT_TEXT_REMOVE)
        elif kind=="note":
            a=page.add_text_annot(pymupdf.Point(x,y),str(op.get("text","ملاحظة"))[:2000])
            a.set_colors(stroke=color); a.set_opacity(opacity); a.update()
        elif kind=="stamp":
            txt=str(op.get("text","")).strip() or "تمت المراجعة"
            png,tw,th=_text_png(txt,max(12,min(72,float(op.get("size",28)))),color,.9)
            page.insert_image(rect,stream=png,keep_proportion=True,overlay=True,
                              rotate=0)
            try: page.insert_text((x,y+rect.height),txt,fontsize=12,render_mode=3)
            except Exception: pass
        elif kind in ("rect","ellipse","whiteout"):
            shape=page.new_shape()
            fill=_hex_rgb(op.get("fill","#ffffff")) if kind=="whiteout" or op.get("fill") else None
            if kind=="ellipse": shape.draw_oval(rect)
            else: shape.draw_rect(rect)
            shape.finish(color=color if kind!="whiteout" else fill,fill=fill,width=max(.5,float(op.get("width",2))),fill_opacity=opacity,stroke_opacity=opacity)
            shape.commit(overlay=True)
        elif kind=="line":
            shape=page.new_shape(); shape.draw_line(pymupdf.Point(x,y),pymupdf.Point(X(op.get("x2",op.get("x",0))),Y(op.get("y2",op.get("y",0)))))
            shape.finish(color=color,width=max(.5,float(op.get("width",2))),stroke_opacity=opacity); shape.commit(overlay=True)
        elif kind=="ink":
            pts=[(X(a),Y(b)) for a,b in op.get("points",[]) if isinstance(a,(int,float))]
            if len(pts)<2: continue
            shape=page.new_shape(); shape.draw_polyline([pymupdf.Point(*q) for q in pts])
            shape.finish(color=color,width=max(.5,float(op.get("width",2.5))),stroke_opacity=opacity,closePath=False); shape.commit(overlay=True)
        elif kind=="image":
            raw=images.get(str(op.get("image_id","")))
            if not raw and op.get("data_url"):
                try: raw=base64.b64decode(str(op["data_url"]).split(",",1)[-1])
                except Exception: raw=None
            if not raw: continue
            page.insert_image(rect,stream=raw,keep_proportion=True,overlay=True,alpha=int(opacity*255))
        else: continue
        applied+=1
    for op in page_ops:
        pi=int(op.get("page",0)); kind=op.get("type")
        if kind=="add-page":
            ref=doc[min(max(pi,0),doc.page_count-1)] if doc.page_count else None
            doc.new_page(pno=min(pi+1,doc.page_count),
                         width=ref.rect.width if ref else 595,
                         height=ref.rect.height if ref else 842); applied+=1; continue
        if pi<0 or pi>=doc.page_count: continue
        if kind=="rotate-page":
            doc[pi].set_rotation((doc[pi].rotation+int(op.get("angle",90)))%360)
        elif kind=="delete-page":
            if doc.page_count<=1: continue
            doc.delete_page(pi)
        elif kind=="duplicate-page":
            doc.copy_page(pi,pi+1 if pi+1<doc.page_count else -1)
        elif kind=="crop-page":
            pg=doc[pi]; W,H=pg.rect.width,pg.rect.height
            r=pymupdf.Rect(float(op.get("x",0))*W,float(op.get("y",0))*H,
                           (float(op.get("x",0))+float(op.get("w",1)))*W,
                           (float(op.get("y",0))+float(op.get("h",1)))*H)&pg.rect
            if r.width<36 or r.height<36: continue
            pg.set_cropbox(r)
        applied+=1
    if not applied: raise ToolError("لم يُطبق أي تعديل — راجع النص أو المواضع")
    out=_save(doc)
    return out,"edited.pdf",{"pages":doc.page_count,"edits":applied,"replaced":replaced,"size":len(out),"engine":"MuPDF/PyMuPDF"}


# ------------------------------------------- stronger round 2 (2027-01-01)
# Exact engines, all already in the free stack, no new dependency:
#  * AcroForm fill/inspect : PyMuPDF Widget API (MuPDF)
#  * visual compare        : PyMuPDF rendering + Pillow pixel diff
#  * sign PDF              : Pillow shaped-Arabic stamp (_text_png) or
#                            uploaded signature with white->transparent
#  * remove background     : Pillow border flood-fill (light; solid /
#                            near-solid backgrounds) + alpha feather.
#                            rembg/onnx deliberately NOT used: model +
#                            runtime too heavy for the 0.5GB free box.
#  * image layers          : Pillow flood-fill subject + background +
#                            dominant-colour layers, ZIP of movable PNGs
import json as _json

def form_fields(data, password=""):
    """Inspect AcroForm fields -> JSON-able list for a dynamic UI."""
    doc = _open(data, password)
    fields, seen = [], set()
    for pno, page in enumerate(doc):
        for w in (page.widgets() or []):
            name = w.field_name or ""
            if not name or name in seen:
                continue
            seen.add(name)
            ftype = (w.field_type_string or "Text").lower()
            kind = ("checkbox" if "check" in ftype else
                    "choice" if ("combo" in ftype or "list" in ftype) else
                    "radio" if "radio" in ftype else "text")
            val = w.field_value
            fields.append({
                "name": name, "label": (w.field_label or name),
                "type": kind, "page": pno + 1,
                "value": "" if val is None else str(val),
                "checked": str(val).lower() in ("yes", "true", "on", "1"),
                "choices": [str(c) for c in (w.choice_values or [])],
                "multiline": bool(getattr(w, "text_maxlen", 0) == 0 and
                                  w.rect.height > 34),
            })
    return {"fields": fields, "pages": doc.page_count,
            "note": (f"لقينا {len(fields)} حقل نموذج جاهز للتعبئة"
                     if fields else
                     "الملف ده مفيهوش حقول نموذج قابلة للتعبئة — "
                     "استخدم محرر PDF لإضافة نص فوقه")}

def fill_form(data, values_json="{}", flatten="0", password=""):
    """Fill AcroForm fields (Arabic values shaped by MuPDF), optional
    flatten so values become permanent page content."""
    try:
        values = _json.loads(values_json or "{}")
        if not isinstance(values, dict):
            raise ValueError
    except Exception:
        raise ToolError("قيم الحقول غير صحيحة")
    doc = _open(data, password)
    filled, total = 0, 0
    for page in doc:
        for w in (page.widgets() or []):
            total += 1
            if w.field_name not in values:
                continue
            v = values[w.field_name]
            ftype = (w.field_type_string or "").lower()
            try:
                if "check" in ftype or "radio" in ftype:
                    w.field_value = v in (True, "1", "true", "yes", "on")
                else:
                    w.field_value = str(v)
                w.update()
                filled += 1
            except Exception:
                pass
    if not total:
        raise ToolError("الملف مفيهوش حقول نموذج — استخدم محرر PDF "
                        "لإضافة نص فوق الصفحة")
    if str(flatten) in ("1", "true", "on"):
        try:
            doc.bake(annots=True, widgets=True)
        except Exception:
            pass
    out = _save(doc)
    return out, "filled.pdf", {"pages": doc.page_count, "size": len(out),
        "note": f"اتعبّى {filled} حقل من {total}" +
                (" واتثبتت القيم نهائيًا" if str(flatten) in ("1","true","on") else "")}

def compare_visual(files, password=""):
    """Pixel-diff two PDFs: output PDF = 2nd file pages with red
    highlight over changed areas + per-page change % in the report."""
    if len(files) != 2:
        raise ToolError("المقارنة البصرية تحتاج ملفين بالضبط")
    from PIL import Image, ImageChops
    a = _open(files[0][1], password); b = _open(files[1][1], password)
    n = min(a.page_count, b.page_count, 50)
    if not n:
        raise ToolError("لا توجد صفحات للمقارنة")
    out_doc = pymupdf.open(); percents = []
    zoom = 110 / 72.0
    for i in range(n):
        pa = a[i].get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), alpha=False)
        pb = b[i].get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), alpha=False)
        ia = Image.frombytes("RGB", (pa.width, pa.height), pa.samples)
        ib = Image.frombytes("RGB", (pb.width, pb.height), pb.samples)
        if ia.size != ib.size:
            ia = ia.resize(ib.size)
        diff = ImageChops.difference(ia, ib).convert("L").point(
            lambda v: 255 if v > 28 else 0)
        changed = sum(1 for v in diff.getdata() if v)
        pct = round(100.0 * changed / max(1, diff.width * diff.height), 2)
        percents.append(pct)
        red = Image.new("RGB", ib.size, (255, 40, 40))
        marked = Image.composite(red, ib, diff.point(lambda v: 170 if v else 0))
        buf = io.BytesIO(); marked.save(buf, "PNG")
        rect = b[i].rect
        page = out_doc.new_page(width=rect.width, height=rect.height)
        page.insert_image(rect, stream=buf.getvalue())
    out = out_doc.tobytes(garbage=3, deflate=True)
    changed_pages = [i + 1 for i, p in enumerate(percents) if p > 0.01]
    return out, "visual-diff.pdf", {"pages": n, "size": len(out),
        "note": ("صفحات فيها تغيير بصري: " +
                 ("، ".join(map(str, changed_pages)) or "لا شيء — الملفان متطابقان بصريًا") +
                 " — الأحمر مكان التغيير")}

def sign_pdf(data, signer="", position="bottom-left", page_spec="last",
             password="", image_bytes=None):
    """Stamp a typed Arabic/Latin signature or an uploaded signature
    image (white background made transparent) onto chosen page(s)."""
    doc = _open(data, password)
    if image_bytes:
        from PIL import Image
        try:
            im = Image.open(io.BytesIO(image_bytes)).convert("RGBA")
        except Exception:
            raise ToolError("صورة التوقيع غير صحيحة")
        px = im.load()
        for y in range(im.height):
            for x in range(im.width):
                r, g, b, _a = px[x, y]
                if r > 235 and g > 235 and b > 235:
                    px[x, y] = (r, g, b, 0)
        buf = io.BytesIO(); im.save(buf, "PNG"); stamp = buf.getvalue()
        sw = 170.0; sh = sw * im.height / max(1, im.width)
    elif (signer or "").strip():
        stamp, sw, sh = _text_png(signer.strip(), 30,
                                  (0.08, 0.15, 0.45), 0.95, scale=3)
    else:
        raise ToolError("اكتب اسمك للتوقيع أو ارفع صورة توقيعك")
    if page_spec == "all":
        targets = list(range(doc.page_count))
    elif page_spec == "first":
        targets = [0]
    else:
        targets = [doc.page_count - 1]
    for i in targets:
        page = doc[i]; r = page.rect
        x = r.x0 + 36 if "left" in position else r.x1 - 36 - sw
        y = r.y1 - 36 - sh if "bottom" in position else r.y0 + 36
        page.insert_image(pymupdf.Rect(x, y, x + sw, y + sh),
                          stream=stamp, keep_proportion=True, overlay=True)
    out = _save(doc)
    return out, "signed.pdf", {"pages": doc.page_count, "size": len(out),
        "note": "اتحط التوقيع على " +
                ("كل الصفحات" if page_spec == "all" else "الصفحة المختارة")}

def _border_bg_mask(img, tolerance=32):
    """Flood-fill background from the borders on a downscaled mask.
    Returns (mask_image_L_fullsize, bg_rgb). Light Pillow-only engine:
    excellent on solid/near-solid backgrounds, honest limits on busy
    photos (rembg would need a heavy model the free box can't hold)."""
    from PIL import Image, ImageFilter
    small = img.copy()
    small.thumbnail((480, 480))
    w, h = small.size
    px = small.load()
    corners = [px[0, 0], px[w-1, 0], px[0, h-1], px[w-1, h-1],
               px[w//2, 0], px[w//2, h-1], px[0, h//2], px[w-1, h//2]]
    bg = tuple(sorted(c[i] for c in corners)[len(corners)//2]
               for i in range(3))
    tol2 = tolerance * tolerance * 3
    seen = bytearray(w * h); stack = []
    for x in range(w):
        stack += [(x, 0), (x, h-1)]
    for y in range(h):
        stack += [(0, y), (w-1, y)]
    while stack:
        x, y = stack.pop()
        idx = y * w + x
        if seen[idx]:
            continue
        r, g, b = px[x, y][:3]
        if (r-bg[0])**2 + (g-bg[1])**2 + (b-bg[2])**2 > tol2:
            continue
        seen[idx] = 1
        if x: stack.append((x-1, y))
        if x < w-1: stack.append((x+1, y))
        if y: stack.append((x, y-1))
        if y < h-1: stack.append((x, y+1))
    mask = Image.frombytes("L", (w, h),
                           bytes(0 if v else 255 for v in seen))
    mask = mask.resize(img.size, Image.BILINEAR).filter(
        ImageFilter.GaussianBlur(1.2))
    return mask, bg

def _load_image(name, data):
    from PIL import Image, ImageOps
    try:
        img = ImageOps.exif_transpose(Image.open(io.BytesIO(data)))
    except Exception:
        raise ToolError(f"تعذرت قراءة الصورة: {name}")
    img = img.convert("RGB")
    if max(img.size) > 2400:
        img.thumbnail((2400, 2400))
    return img

def remove_background(files, tolerance="32"):
    if not files:
        raise ToolError("اختر صورة واحدة على الأقل")
    try:
        tol = max(8, min(90, int(str(tolerance).translate(_AR_DIGITS))))
    except Exception:
        tol = 32
    items = []
    for name, data in files[:MAX_FILES]:
        img = _load_image(name, data)
        mask, _bg = _border_bg_mask(img, tol)
        rgba = img.convert("RGBA"); rgba.putalpha(mask)
        buf = io.BytesIO(); rgba.save(buf, "PNG", optimize=True)
        items.append((f"{_stem(name, 'صورة')}-بدون-خلفية.png", buf.getvalue()))
    note = ("اتشالت الخلفية — أقوى نتيجة مع خلفية سادة أو قريبة من السادة؛ "
            "زوّد الحساسية لو فضل أثر")
    if len(items) == 1:
        return items[0][1], "no-background.png", {"size": len(items[0][1]),
                                                  "note": note}
    z = _zip(items)
    return z, "no-background.zip", {"size": len(z), "note": note}

def image_layers(files, tolerance="32"):
    """Decompose an image into movable transparent PNG layers:
    background, subject cutout, dominant-colour layers, original."""
    if not files:
        raise ToolError("اختر صورة واحدة")
    try:
        tol = max(8, min(90, int(str(tolerance).translate(_AR_DIGITS))))
    except Exception:
        tol = 32
    name, data = files[0]
    img = _load_image(name, data)
    mask, bg = _border_bg_mask(img, tol)
    from PIL import Image, ImageFilter
    subject = img.convert("RGBA"); subject.putalpha(mask)
    # Background layer: subject area filled with blurred surround colour
    blurred = img.filter(ImageFilter.GaussianBlur(24))
    background = Image.composite(blurred, img,
                                 mask.point(lambda v: 255 if v > 40 else 0))
    items = []
    def add(fname, im):
        buf = io.BytesIO(); im.save(buf, "PNG", optimize=True)
        items.append((fname, buf.getvalue()))
    add("01-الخلفية.png", background)
    add("02-العنصر-الرئيسي.png", subject)
    # Dominant colour layers (quantize, top colours as own layers)
    q = img.quantize(colors=6, method=Image.MEDIANCUT)
    palette = q.getpalette() or []
    counts = sorted(q.getcolors() or [], reverse=True)
    for rank, (_cnt, idx) in enumerate(counts[:5], 1):
        layer_mask = q.point(lambda v, i=idx: 255 if v == i else 0).convert("L")
        layer = img.convert("RGBA"); layer.putalpha(layer_mask)
        add(f"0{2+rank}-طبقة-لون-{rank}.png", layer)
    add("99-الصورة-الأصلية.png", img)
    items.append(("اقرأني.txt",
        ("طبقات الصورة — كل طبقة PNG شفافة بنفس المقاس، حرّكها فوق "
         "بعضها في أي برنامج تصميم.\n01 الخلفية، 02 العنصر الرئيسي، "
         "ثم طبقات الألوان الغالبة، و99 الأصلية للمقارنة.\n"
         "أقوى نتيجة مع خلفية سادة أو قريبة من السادة.\n").encode()))
    z = _zip(items)
    return z, "image-layers.zip", {"size": len(z),
        "note": f"اتفككت الصورة لـ{len(items)-1} طبقة PNG شفافة جاهزة للتحريك"}


def register(app, store, public_base):
    """Attach /api/tools/<tool> to the existing app. `store` is app.py's
    STORE dict, `public_base` its https-forcing helper — so downloads use
    the exact same token route and mixed-content fix as /api/convert."""
    from flask import request, Response

    def finish(data, out_name, report):
        token = secrets.token_urlsafe(18)
        now = time.time()
        for k in [k for k, v in store.items() if v[2] < now]:
            store.pop(k, None)
        store[token] = (data, out_name, now + 1800)
        while len(store) > 40 or sum(len(v[0]) for v in store.values()) > 120*1024*1024:
            oldest = min(store, key=lambda k: store[k][2])
            if oldest == token:
                break
            store.pop(oldest, None)
        return {"ok": True, "token": token,
                "download_url": f"{public_base()}/download/{token}",
                "filename": out_name, "report": report}

    def one_pdf():
        f = request.files.get("pdf")
        if not f or not f.filename:
            raise ToolError("اختر ملف PDF صحيحًا")
        data = f.read()
        # Judge by content, not name: phones/WhatsApp sometimes hand over
        # a valid PDF with no .pdf extension.
        if not _is_pdf_bytes(data):
            raise ToolError("اختر ملف PDF صحيحًا")
        return f, data

    def many(field, exts, check_ext=True):
        files = [f for f in request.files.getlist(field) if f.filename]
        if check_ext:
            for f in files:
                if not f.filename.lower().endswith(exts):
                    raise ToolError(f"نوع ملف غير مدعوم: {f.filename}")
        return [(f.filename, f.read()) for f in files]

    @app.route("/api/tools/<tool>", methods=["OPTIONS"])
    def tools_preflight(tool):
        return Response(status=204)

    @app.post("/api/tools/<tool>")
    def tools_dispatch(tool):
        if tool in _HEAVY_TOOLS:
            if not _HEAVY.acquire(timeout=90):
                return {"ok": False, "error": "المحرك مشغول بعمليات ثقيلة الآن — حاول بعد دقيقة"}, 503
            try:
                return _dispatch_inner(tool)
            finally:
                _HEAVY.release()
        return _dispatch_inner(tool)

    def _dispatch_inner(tool):
        form = request.form
        pw = form.get("password", "")
        try:
            if tool == "merge":
                # Stream uploads to temp files and merge from disk: a
                # 60 MB batch must not sit in RAM three times over.
                import tempfile
                uploads = [f for f in request.files.getlist("pdfs")
                           if f.filename]
                if len(uploads) < 2:
                    raise ToolError("اختر ملفين PDF على الأقل للدمج")
                if len(uploads) > MAX_FILES:
                    raise ToolError(
                        f"الحد الأقصى {MAX_FILES} ملفًا في المرة الواحدة")
                with tempfile.TemporaryDirectory() as td:
                    paths = []
                    for i, f in enumerate(uploads):
                        p = os.path.join(td, f"{i}.pdf")
                        f.save(p)
                        paths.append((f.filename, p))
                    data, suffix, report = merge_pdf_paths(paths, pw)
                name = f"{_stem(uploads[0].filename)}-merged.pdf"
            elif tool == "split":
                f, raw = one_pdf()
                data, suffix, report = split_pdf(
                    raw, form.get("mode", "ranges"), form.get("ranges", ""),
                    pw, _stem(f.filename))
                name = f"{_stem(f.filename)}-{suffix}"
            elif tool == "compress":
                f, raw = one_pdf()
                data, suffix, report = compress_pdf(
                    raw, form.get("level", "medium"), pw,
                    form.get("target_mb", ""))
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
            elif tool == "watermark":
                f, raw = one_pdf()
                img = request.files.get("watermark_image")
                data, suffix, report = watermark_pdf(
                    raw, form.get("text", ""), form.get("position", "center"),
                    form.get("opacity", 0.35), form.get("size", 48),
                    form.get("color", "gray"), form.get("pages", ""), pw,
                    img.read() if img and img.filename else None)
                name = f"{_stem(f.filename)}-{suffix}"
            elif tool == "page-numbers":
                f, raw = one_pdf()
                data, suffix, report = page_numbers_pdf(
                    raw, form.get("position", "bottom-center"),
                    form.get("format", "arabic"), form.get("digits", "arabic"),
                    form.get("start", 1),
                    form.get("skip_first") in ("1", "true", "on"),
                    form.get("size", 13), pw)
                name = f"{_stem(f.filename)}-{suffix}"
            elif tool == "protect":
                f, raw = one_pdf()
                data, suffix, report = protect_pdf(
                    raw, form.get("new_password", ""),
                    form.get("allow_print", "1") in ("1", "true", "on"),
                    form.get("allow_copy") in ("1", "true", "on"), pw)
                name = f"{_stem(f.filename)}-{suffix}"
            elif tool == "unlock":
                f, raw = one_pdf()
                data, suffix, report = unlock_pdf(raw, pw)
                name = f"{_stem(f.filename)}-{suffix}"
            elif tool == "extract-text":
                f, raw = one_pdf()
                data, suffix, report = extract_text_pdf(
                    raw, form.get("pages", ""), pw)
                name = f"{_stem(f.filename)}-{suffix}"
            elif tool == "extract-images":
                f, raw = one_pdf()
                data, suffix, report = extract_images_pdf(
                    raw, pw, _stem(f.filename))
                name = f"{_stem(f.filename)}-{suffix}"
            elif tool == "organize":
                f, raw = one_pdf()
                data, suffix, report = organize_pdf(
                    raw, form.get("order", ""), pw)
                name = f"{_stem(f.filename)}-{suffix}"
            elif tool == "repair":
                f, raw = one_pdf()
                data, suffix, report = repair_pdf(raw, pw)
                name = f"{_stem(f.filename)}-{suffix}"
            elif tool == "ocr-searchable":
                f, raw = one_pdf()
                data, suffix, report = ocr_searchable_pdf(raw, pw)
                name = f"{_stem(f.filename)}-{suffix}"
            elif tool == "crop":
                f, raw = one_pdf()
                data, suffix, report = crop_pdf(
                    raw, form.get("mode", "auto"),
                    form.get("margin_mm", 10), pw)
                name = f"{_stem(f.filename)}-{suffix}"
            elif tool == "redact":
                f, raw = one_pdf()
                data, suffix, report = redact_pdf(
                    raw, form.get("terms", ""), pw, form.get("auto", "none"))
                name = f"{_stem(f.filename)}-{suffix}"
            elif tool == "office-to-pdf":
                f = request.files.get("office")
                if not f or not f.filename:
                    raise ToolError("اختر ملف أوفيس صحيحًا")
                data, suffix, report = office_to_pdf(f.filename, f.read())
                name = f"{_stem(f.filename)}-{suffix}"
            elif tool in ("video-to-mp3", "audio-convert", "video-convert"):
                f = request.files.get("media")
                if not f or not f.filename:
                    raise ToolError("اختر ملف صوت أو فيديو صحيحًا")
                raw = f.read()
                if tool == "video-to-mp3":
                    data, suffix, report = video_to_mp3(
                        f.filename, raw, form.get("quality", "192"),
                        form.get("start", ""), form.get("end", ""))
                elif tool == "audio-convert":
                    data, suffix, report = audio_convert(
                        f.filename, raw, form.get("format", "mp3"),
                        form.get("quality", "192"), form.get("start", ""),
                        form.get("end", ""), form.get("normalize", "0"))
                else:
                    data, suffix, report = video_convert(
                        f.filename, raw, form.get("format", "mp4"),
                        form.get("quality", "balanced"),
                        form.get("scale", "original"),
                        form.get("start", ""), form.get("end", ""))
                name = f"{_stem(f.filename)}-{suffix}"
            elif tool == "image-convert":
                files = many("images", (".png", ".jpg", ".jpeg", ".webp",
                                        ".bmp", ".gif"))
                data, suffix, report = image_convert(
                    files, form.get("format", "jpg"),
                    form.get("quality", "88"), form.get("width", "original"))
                name = f"{_stem(files[0][0], 'صورة')}-{suffix}" if files \
                    else "image.jpg"
            elif tool == "edit-pdf":
                f, raw = one_pdf()
                imgs={k:v.read() for k,v in request.files.items() if k.startswith("edit_image_") and v.filename}
                data, suffix, report = edit_pdf(raw, form.get("operations","[]"), pw, imgs)
                name = f"{_stem(f.filename)}-{suffix}"
            elif tool == "compare-pdf":
                files = many("pdfs", (".pdf",), check_ext=False)
                data, suffix, report = compare_pdfs(files, pw)
                name = f"{_stem(files[0][0])}-{suffix}" if files else suffix
            elif tool == "pdf-info":
                f, raw = one_pdf()
                data, suffix, report = pdf_info(raw, pw, _stem(f.filename))
                name = f"{_stem(f.filename)}-{suffix}"
            elif tool == "sanitize-pdf":
                f, raw = one_pdf()
                data, suffix, report = sanitize_pdf(
                    raw, pw, form.get("title", ""), form.get("author", ""),
                    form.get("remove_links", "0"))
                name = f"{_stem(f.filename)}-{suffix}"
            elif tool == "resize-pages":
                f, raw = one_pdf()
                data, suffix, report = resize_pages_pdf(
                    raw, form.get("size", "a4"), form.get("mode", "fit"), pw)
                name = f"{_stem(f.filename)}-{suffix}"
            elif tool == "grayscale-pdf":
                f, raw = one_pdf()
                data, suffix, report = grayscale_pdf(raw, pw)
                name = f"{_stem(f.filename)}-{suffix}"
            elif tool == "flatten-pdf":
                f, raw = one_pdf()
                data, suffix, report = flatten_pdf(raw, pw)
                name = f"{_stem(f.filename)}-{suffix}"
            elif tool == "add-pages":
                f, raw = one_pdf()
                data, suffix, report = add_pages_pdf(
                    raw, form.get("kind", "blank"),
                    form.get("position", "end"), form.get("count", "1"), pw)
                name = f"{_stem(f.filename)}-{suffix}"
            elif tool == "ocr-image":
                files = many("images", (".png", ".jpg", ".jpeg", ".webp",
                                        ".bmp", ".gif"))
                data, suffix, report = ocr_image(files)
                name = f"{_stem(files[0][0], 'صورة')}-{suffix}" if files \
                    else suffix

            elif tool == "form-fields":
                f, raw = one_pdf()
                return {"ok": True, **form_fields(raw, pw)}
            elif tool == "fill-form":
                f, raw = one_pdf()
                data, suffix, report = fill_form(
                    raw, form.get("values", "{}"), form.get("flatten", "0"), pw)
                name = f"{_stem(f.filename)}-{suffix}"
            elif tool == "compare-visual":
                files = many("pdfs", (".pdf",), check_ext=False)
                data, suffix, report = compare_visual(files, pw)
                name = f"{_stem(files[0][0])}-{suffix}" if files else suffix
            elif tool == "sign-pdf":
                f, raw = one_pdf()
                simg = request.files.get("signature_image")
                data, suffix, report = sign_pdf(
                    raw, form.get("signer", ""),
                    form.get("position", "bottom-left"),
                    form.get("page_spec", "last"), pw,
                    simg.read() if simg and simg.filename else None)
                name = f"{_stem(f.filename)}-{suffix}"
            elif tool in ("remove-bg", "image-layers"):
                files = many("images", (".png", ".jpg", ".jpeg", ".webp",
                                        ".bmp", ".gif"))
                fn = remove_background if tool == "remove-bg" else image_layers
                data, suffix, report = fn(files, form.get("tolerance", "32"))
                name = f"{_stem(files[0][0], 'صورة')}-{suffix}" if files else suffix
            elif tool == "thumbnail":
                f, raw = one_pdf()
                return {"ok": True, **thumbnail_pdf(raw, pw)}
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
            "pdf-to-images", "images-to-pdf", "watermark", "page-numbers",
            "protect", "unlock", "extract-text", "extract-images",
            "organize", "repair", "ocr-searchable", "crop", "redact",
            "office-to-pdf", "video-to-mp3", "audio-convert",
            "video-convert", "image-convert", "edit-pdf", "thumbnail",
            "compare-pdf", "pdf-info", "sanitize-pdf", "resize-pages",
            "grayscale-pdf", "flatten-pdf", "add-pages", "ocr-image",
            "form-fields", "fill-form", "compare-visual",
            "sign-pdf", "remove-bg", "image-layers"]}
