#!/usr/bin/env python3
"""Arabic PDF -> DOCX engine (generalized).

Modes:
  design   - text-free page render as background + editable text boxes in place.
             Fixes vs prototype: wider auto-fit boxes (no cell-edge clipping,
             no title wrapping), vertical text as ONE rotated box.
  editable - real Word paragraphs + detected tables (RTL), lam-alef repaired.

Lam-alef: Word PDFs embed broken ToUnicode (االبتدائي/األول); repair rules below.
Note: PyMuPDF is AGPL - commercial/ads use needs licence care (see README).
"""
import io, os, re, html, unicodedata
import pymupdf
from docx import Document
from docx.shared import Pt, Emu, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_ORIENT
from docx.oxml.ns import qn, nsdecls
from docx.oxml import OxmlElement, parse_xml

EMU_PT = 12700
FONT = "Arial"
# Vertical Arabic only renders (Word + LibreOffice) with a real Arabic
# complex-script font; Arial->Liberation substitution drops it entirely.
VERT_FONT = "Noto Naskh Arabic"

BROKEN_LAM_ALEF = ("اال", "األ", "اإل", "اآل", "إال")

def fix_arabic(t: str) -> str:
    # Arabic presentation forms (ﷲ-style glyphs, isolated/medial forms) -> standard
    t = unicodedata.normalize("NFKC", t).replace("\u0640", "")
    # invisible bidi/format controls from broken ToUnicode maps break search
    t = re.sub(r"[\u200b-\u200f\u202a-\u202e\u2066-\u2069\ufeff]", "", t)
    t = (t.replace("األ", "الأ").replace("اإل", "الإ")
           .replace("اآل", "الآ").replace("اال", "الا"))
    t = (t.replace("\ufefb", "لا").replace("\ufef7", "لأ")
           .replace("\ufef9", "لإ").replace("\ufef5", "لآ")
           .replace("\ufefc", "لا").replace("\ufef8", "لأ")
           .replace("\ufefa", "لإ").replace("\ufef6", "لآ"))
    # LibreOffice PDFs reverse the ligature glyph order: لا->ال، لأ->أل، إلا->إال
    t = t.replace("إال", "إلا")
    t = re.sub(r"(?<![\w])ال(?=[\s،.؛:!?؟]|$)", "لا", t)
    t = re.sub(r"(?<![\w])أل(?=[\s،.؛:!?؟]|$)", "لأ", t)
    t = re.sub(r"(?<![\w])إل(?=[\s،.؛:!?؟]|$)", "لإ", t)
    t = re.sub(r"لال(?=[^ا\s])", "للا", t)  # لالختبار -> للاختبار
    m = re.match(r"^\)\s*(.+?)\s*\(\s*(.+)$", t.strip())
    if m:
        t = f"{m.group(1)} ({m.group(2)})"
    # common extraction noise: space before punctuation, doubled spaces
    t = re.sub(r"\s+([،.؛:!?؟%٪])", r"\1", t)
    t = re.sub(r"[ \t]{2,}", " ", t)
    return t.strip()

def _is_arabic(t):
    ar = len(re.findall(r"[\u0600-\u06ff]", t or ""))
    lat = len(re.findall(r"[A-Za-z]", t or ""))
    return ar >= lat and ar > 0

def _tessdata():
    cands = [os.environ.get("TESSDATA_PREFIX", ""),
             "/usr/share/tesseract-ocr/5/tessdata",
             "/usr/share/tesseract-ocr/4.00/tessdata",
             os.path.expanduser("~/workspace/tools/tesseract/usr/share/tesseract-ocr/5/tessdata")]
    for c in cands:
        if c and os.path.exists(os.path.join(c, "ara.traineddata")):
            return c
    return None

def _open(pdf_bytes, password=""):
    try:
        src = pymupdf.open(stream=pdf_bytes, filetype="pdf")
    except Exception:
        raise ValueError("الملف ليس PDF صالحًا أو تالف")
    if src.needs_pass:
        if not password or not src.authenticate(password):
            raise ValueError("الملف محمي بكلمة مرور — أدخل كلمة المرور الصحيحة")
    if len(src) == 0:
        raise ValueError("الملف فارغ أو تالف")
    return src

def _page_indexes(spec, total):
    spec = (spec or "").strip()
    if not spec:
        return list(range(total))
    out = []
    for part in spec.split(","):
        part = part.strip()
        m = re.fullmatch(r"(\d+)\s*-\s*(\d+)", part)
        if m:
            a, b = int(m.group(1)), int(m.group(2))
            out += list(range(min(a, b), max(a, b) + 1))
        elif part.isdigit():
            out.append(int(part))
        else:
            raise ValueError("نطاق الصفحات غير صحيح — مثال: 1-3,5")
    idx = [i - 1 for i in dict.fromkeys(out) if 1 <= i <= total]
    if not idx:
        raise ValueError("نطاق الصفحات خارج صفحات الملف")
    return idx

def _ocr_spans(page):
    """OCR fallback for scanned pages (free Tesseract ara+eng when present)."""
    td = _tessdata()
    if not td:
        return None
    try:
        tp = page.get_textpage_ocr(language="ara+eng", dpi=300, tessdata=td)
        d = page.get_text("dict", textpage=tp)
    except Exception:
        return None
    out = []
    for b in d["blocks"]:
        if b["type"] != 0:
            continue
        for l in b["lines"]:
            for s in l["spans"]:
                if s["text"].strip():
                    out.append((s, l["dir"]))
    return out or None

def _page_spans(page, report=None):
    spans = _spans(page)
    chars = sum(len(s["text"].strip()) for s, _ in spans)
    if chars < 20:  # scanned / image-only page
        ocr = _ocr_spans(page)
        if ocr:
            if report is not None:
                report.setdefault("ocr_pages", []).append(page.number + 1)
            return ocr, True
        if report is not None:
            report.setdefault("scanned_pages", []).append(page.number + 1)
    return spans, False

def analyze(pdf_bytes, password="", pages=""):
    src = _open(pdf_bytes, password)
    idx = _page_indexes(pages, len(src))
    raw = "\n".join(src[i].get_text() for i in idx)
    fixed = fix_arabic(raw)
    return {
        "pages_total": len(src), "pages_selected": len(idx),
        "scanned_pages": [i + 1 for i in idx
                          if len(src[i].get_text().strip()) < 20],
        "images_total": sum(len(src[i].get_images()) for i in idx),
        "broken_lam_alef_before": sum(raw.count(x) for x in BROKEN_LAM_ALEF),
        "broken_lam_alef_after": sum(fixed.count(x) for x in BROKEN_LAM_ALEF),
        "presentation_forms": len(re.findall(r"[\ufb50-\ufdff\ufe70-\ufeff]", raw)),
        "ocr_available": bool(_tessdata()),
    }

def _spans(page):
    out = []
    for b in page.get_text("dict")["blocks"]:
        if b["type"] != 0:
            continue
        for l in b["lines"]:
            for s in l["spans"]:
                if s["text"].strip():
                    out.append((s, l["dir"]))
    return out

def _color_hex(c):
    return f"{c:06X}" if isinstance(c, int) else "000000"

def _est_width(text, size):
    # Arabic advance measured from real spans ~0.36-0.56em/char. The old
    # 0.66 estimate made text boxes far wider than their cells; LibreOffice
    # then pushed RTL text to the box edge, spilling over cell borders
    # (side/header colours looked broken). Keep boxes close to text width.
    return sum(0.25 if ch == " " else 0.50 for ch in text) * size

def _textbox(paragraph, cx, cy, w, h, text, size, bold, color, rot=0, vert="horz", jc="center", font=None):
    """Anchored textbox centered at (cx,cy) pt, page-relative. wrap=none so a
    single line never wraps/clips; box is widened to fit estimated text width."""
    if vert == "horz" and jc == "center":
        w = max(w, _est_width(text, size) * 1.18 + 8)
    x, y = cx - w / 2, cy - h / 2
    xml = f'''<w:r {nsdecls('w','wp','a')}
      xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
    <w:drawing><wp:anchor simplePos="0" relativeHeight="251659264" behindDoc="0" locked="0"
      layoutInCell="1" allowOverlap="1">
      <wp:simplePos x="0" y="0"/>
      <wp:positionH relativeFrom="page"><wp:posOffset>{int(x*EMU_PT)}</wp:posOffset></wp:positionH>
      <wp:positionV relativeFrom="page"><wp:posOffset>{int(y*EMU_PT)}</wp:posOffset></wp:positionV>
      <wp:extent cx="{int(w*EMU_PT)}" cy="{int(h*EMU_PT)}"/>
      <wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/>
      <wp:docPr id="{abs(hash((text,cx,cy)))%900000+10}" name="tb"/>
      <wp:cNvGraphicFramePr/>
      <a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
      <wps:wsp><wps:cNvSpPr txBox="1"/>
      <wps:spPr><a:xfrm rot="{int(rot*60000)}"><a:off x="0" y="0"/>
      <a:ext cx="{int(w*EMU_PT)}" cy="{int(h*EMU_PT)}"/></a:xfrm>
      <a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></wps:spPr>
      <wps:txbx><w:txbxContent><w:p>
        <w:pPr><w:bidi/><w:jc w:val="{jc}"/><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>
        <w:r><w:rPr><w:rFonts w:ascii="{font or FONT}" w:hAnsi="{font or FONT}" w:cs="{font or FONT}"/>
        {'<w:b/><w:bCs/>' if bold else ''}<w:color w:val="{color}"/>
        <w:sz w:val="{int(size*2)}"/><w:szCs w:val="{int(size*2)}"/><w:rtl/></w:rPr>
        <w:t xml:space="preserve">{html.escape(text)}</w:t></w:r></w:p></w:txbxContent></wps:txbx>
      <wps:bodyPr rot="{int(rot*60000)}" vert="{vert}" wrap="none" lIns="0" tIns="0" rIns="0" bIns="0" anchor="ctr" anchorCtr="1">
      <a:noAutofit/></wps:bodyPr></wps:wsp></a:graphicData></a:graphic>
    </wp:anchor></w:drawing></w:r>'''
    paragraph._p.append(parse_xml(xml))

def _text_free_png(page, spans, zoom=2.0):
    doc = pymupdf.open()
    doc.insert_pdf(page.parent, from_page=page.number, to_page=page.number)
    p = doc[0]
    for s, _ in spans:
        p.add_redact_annot(pymupdf.Rect(s["bbox"]))
    p.apply_redactions(images=pymupdf.PDF_REDACT_IMAGE_NONE,
                       graphics=pymupdf.PDF_REDACT_LINE_ART_NONE,
                       text=pymupdf.PDF_REDACT_TEXT_REMOVE)
    return p.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom)).tobytes("png")

def convert_design(pdf_bytes, password="", pages=""):
    src = _open(pdf_bytes, password)
    idx = _page_indexes(pages, len(src))
    d = Document()
    report = {"pages": len(idx), "spans": 0, "texts": [], "ocr_pages": [], "scanned_pages": []}
    for n, i in enumerate(idx):
        page = src[i]
        spans, _ocr = _page_spans(page, report)
        report["spans"] += len(spans)
        sec = d.sections[0] if n == 0 else d.add_section()
        W, H = page.rect.width, page.rect.height
        sec.orientation = WD_ORIENT.LANDSCAPE if W > H else WD_ORIENT.PORTRAIT
        sec.page_width, sec.page_height = Emu(int(W*EMU_PT)), Emu(int(H*EMU_PT))
        sec.top_margin = sec.bottom_margin = sec.left_margin = sec.right_margin = 0
        p = d.add_paragraph(); p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.space_before = Pt(0)
        run = p.add_run()
        run.add_picture(io.BytesIO(_text_free_png(page, spans)),
                        width=Emu(int(W*EMU_PT)), height=Emu(int(H*EMU_PT)))
        for s, dirv in spans:
            t = fix_arabic(s["text"]); report["texts"].append(t)
            x0, y0, x1, y1 = s["bbox"]
            bold = "Bold" in s["font"]
            color = _color_hex(s.get("color", 0))
            if abs(dirv[1]) > 0.5:  # vertical side title, ONE rotated line
                # Exact fix: eaVert body + Arabic cs font renders the full
                # phrase rotated bottom-to-top at near-original size, centred
                # in its filled column (verified bbox vs original span).
                # Stacked tiny words were the rejected defect.
                cx, colw = (x0+x1)/2, max(x1-x0, 30)
                for dr in page.get_drawings():
                    r = dr["rect"]
                    if dr.get("fill") and r.x0 <= cx <= r.x1 and r.y0 <= (y0+y1)/2 <= r.y1 \
                            and 20 < r.width < 120 and r.height > (y1-y0) \
                            and r.width > colw:
                        cx, colw = (r.x0+r.x1)/2, r.width
                size = min(s["size"] * 0.92, colw * 0.55)
                _textbox(p, cx, (y0+y1)/2, colw, (y1-y0) + 30,
                         t, size, bold, color, vert="eaVert", font=VERT_FONT)
            else:
                # Rendered (substituted) font is much wider than the PDF
                # span; at 0.85/0.78 text overflowed its cell on the side
                # (white words spilling onto neighbouring colours).
                size = s["size"] * 0.58
                est = _est_width(t, size)
                if est > (x1-x0) * 1.02:
                    size *= (x1-x0) * 1.02 / est
                _textbox(p, (x0+x1)/2, (y0+y1)/2, (x1-x0) + 30, (y1-y0) + 10,
                         t, size, bold, color)
    out = io.BytesIO(); d.save(out)
    return out.getvalue(), report

def _set_run(run, size, bold, color="000000", font=None, rtl=True, italic=False):
    # Build rPr in schema order (rFonts, b, color, sz, szCs, rtl): appending
    # out of order made LibreOffice ignore colour/RTL on some runs, so white
    # header text on blue came out black.
    rPr = run._element.get_or_add_rPr()
    for child in list(rPr):
        rPr.remove(child)
    rFonts = OxmlElement('w:rFonts')
    for a in ('w:ascii', 'w:hAnsi', 'w:cs', 'w:eastAsia'):
        rFonts.set(qn(a), font or FONT)
    rPr.append(rFonts)
    if bold:
        rPr.append(OxmlElement('w:b')); rPr.append(OxmlElement('w:bCs'))
    col = OxmlElement('w:color'); col.set(qn('w:val'), color); rPr.append(col)
    for tag in ('w:sz', 'w:szCs'):
        el = OxmlElement(tag); el.set(qn('w:val'), str(int(size*2))); rPr.append(el)
    if italic:
        rPr.append(OxmlElement('w:i')); rPr.append(OxmlElement('w:iCs'))
    if rtl:
        rPr.append(OxmlElement('w:rtl'))

def _para(doc_or_cell, text, size=14, bold=False, align=WD_ALIGN_PARAGRAPH.RIGHT,
          color="000000", shading=None, font=None):
    if type(doc_or_cell).__name__ == '_Cell':
        p = doc_or_cell.paragraphs[0]
    else:
        p = doc_or_cell.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.space_before = Pt(0)
    pPr = p._p.get_or_add_pPr()
    rtl = _is_arabic(text)
    if not rtl and align == WD_ALIGN_PARAGRAPH.RIGHT:
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    # w:bidi must precede w:jc in pPr schema order, else renderers ignore it
    jc = pPr.find(qn('w:jc'))
    bidi = OxmlElement('w:bidi')
    if rtl:
        if jc is not None:
            jc.addprevious(bidi)
        else:
            pPr.append(bidi)
    if shading:
        shd = OxmlElement('w:shd')
        shd.set(qn('w:val'), 'clear'); shd.set(qn('w:fill'), shading)
        bidi.addprevious(shd)
    _set_run(p.add_run(text), size, bold, color, font=font, rtl=rtl)
    return p

def _cluster(vals, tol=4.0):
    out = []
    for v in sorted(vals):
        if out and abs(v - out[-1][-1]) <= tol:
            out[-1].append(v)
        else:
            out.append([v])
    return [sum(g)/len(g) for g in out]

def _rect_grid(page, spans=None):
    """Fallback table detection for tables drawn as filled rectangles with
    thin filled borders (find_tables sees no ruled lines there). Returns
    grid edges, merged-cell spans, shading and per-cell span texts."""
    rects = []
    for dr in page.get_drawings():
        r = dr["rect"]
        if dr.get("fill") and r.width > 20 and r.height > 12:
            rects.append((r, dr["fill"]))
    maximal = [(r, f) for r, f in rects if not any(
        o is not r and o.x0 <= r.x0+1 and o.y0 <= r.y0+1 and
        o.x1 >= r.x1-1 and o.y1 >= r.y1-1 and o.get_area() > r.get_area()*1.05
        for o, _ in rects)]
    if len(maximal) < 8:
        return None
    # tol 8: header/body column edges can sit ~5pt apart; at tol 4 they
    # became duplicate 5pt columns (double gridlines in the white rows).
    xs = _cluster([v for r, _ in maximal for v in (r.x0, r.x1)], tol=8.0)
    ys = _cluster([v for r, _ in maximal for v in (r.y0, r.y1)], tol=8.0)
    if len(xs) < 4 or len(ys) < 4:
        return None
    def idx(vals, v):
        return min(range(len(vals)), key=lambda i: abs(vals[i]-v))
    merges, shade = [], {}
    for r, f in maximal:
        c0, c1 = idx(xs, r.x0), idx(xs, r.x1)-1
        r0, r1 = idx(ys, r.y0), idx(ys, r.y1)-1
        if c1 < c0 or r1 < r0:
            continue
        shade[(r0, c0)] = "".join(f"{int(round(v*255)):02X}" for v in f)
        if (r1, c1) != (r0, c0) and (r0, c0, r1, c1) not in merges:
            merges.append((r0, c0, r1, c1))
    # drop merges that contain / overlap another merge (outer border rect +
    # inner band rect): overlapping merges corrupt the Word table
    merges.sort(key=lambda m: (m[2]-m[0]+1)*(m[3]-m[1]+1))
    kept = []
    for m in merges:
        if not any(not (m[2] < k[0] or k[2] < m[0] or m[3] < k[1] or k[3] < m[1])
                   for k in kept):
            kept.append(m)
    merges = kept
    nrows, ncols = len(ys)-1, len(xs)-1
    # Sample the rendered colour inside every cell (inset from borders):
    # cream/white/pale rows are page background, not filled rects, so the
    # rect fills alone left side/row colours missing or wrong.
    pix = page.get_pixmap(matrix=pymupdf.Matrix(2, 2))
    def sample(x, y):
        px, py = int(x*2), int(y*2)
        if 0 <= px < pix.width and 0 <= py < pix.height:
            r, gch, b = pix.pixel(px, py)[:3]
            return f"{r:02X}{gch:02X}{b:02X}"
        return None
    for rr in range(nrows):
        for cc in range(ncols):
            if (rr, cc) not in shade:
                c = sample(xs[cc]+7, ys[rr]+7)
                if c:
                    shade[(rr, cc)] = c
    owner = {}
    for r0, c0, r1, c1 in merges:
        for rr in range(r0, r1+1):
            for cc in range(c0, c1+1):
                owner[(rr, cc)] = (r0, c0)
    cells, vertical = {}, set()
    for s, dirv in (spans if spans is not None else _spans(page)):
        x0, y0, x1, y1 = s["bbox"]
        cx, cy = (x0+x1)/2, (y0+y1)/2
        if not (xs[0]-2 <= cx <= xs[-1]+2 and ys[0]-2 <= cy <= ys[-1]+2):
            continue
        cc = next((i for i in range(ncols) if xs[i]-2 <= cx <= xs[i+1]+2), None)
        rr = next((i for i in range(nrows) if ys[i]-2 <= cy <= ys[i+1]+2), None)
        if cc is None or rr is None:
            continue
        key = owner.get((rr, cc), (rr, cc))
        cells.setdefault(key, []).append((y0, -x0, fix_arabic(s["text"]),
                                          "Bold" in s["font"], s["size"],
                                          _color_hex(s.get("color", 0))))
        if abs(dirv[1]) > 0.5:
            vertical.add(key)
    # a row band holding one wide label and no own cell rects = merged row
    for rr in range(nrows):
        row_cells = [k for k in cells if k[0] == rr]
        own = [m for m in merges if m[0] == rr and m[2] == rr]
        if len(row_cells) == 1 and not own:
            key = row_cells[0]
            if key in owner.values() and key[0] != rr:
                continue
            spanned = {cc for (r0, c0, r1, c1) in merges if r0 < rr <= r1
                       for cc in range(c0, c1+1)}
            free = [cc for cc in range(ncols) if cc not in spanned]
            if len(free) > 1 and key[1] in free:
                merges.append((rr, free[0], rr, free[-1]))
                cells[(rr, free[0])] = cells.pop(key)
                shade.setdefault((rr, free[0]), shade.pop(key, "FFFFFF"))
    return {"bbox": pymupdf.Rect(xs[0], ys[0], xs[-1], ys[-1]), "xs": xs,
            "ys": ys, "merges": merges, "shade": shade, "cells": cells,
            "vertical": vertical}

def _sample_color(page, x, y, pix=None):
    pix = pix or page.get_pixmap(matrix=pymupdf.Matrix(2, 2))
    px, py = int(x*2), int(y*2)
    if 0 <= px < pix.width and 0 <= py < pix.height:
        r, g, b = pix.pixel(px, py)[:3]
        return f"{r:02X}{g:02X}{b:02X}"
    return None

def _cell_shade(page, x0, y0, x1, y1, pix=None):
    """Cell background from several inset samples (never one point, which
    can land on a glyph and turn the cell black)."""
    pix = pix or page.get_pixmap(matrix=pymupdf.Matrix(2, 2))
    pts = [(x0+5, y0+4), (x1-5, y0+4), (x0+5, y1-4), (x1-5, y1-4),
           ((x0+x1)/2, y0+3), ((x0+x1)/2, y1-3),
           (x0+4, (y0+y1)/2), (x1-4, (y0+y1)/2)]
    vals = [c for c in (_sample_color(page, x, y, pix) for x, y in pts) if c]
    if not vals:
        return None
    from collections import Counter
    common = Counter(vals).most_common()
    # ignore a lone dark glyph sample when lighter background samples exist
    light = [(c, n) for c, n in common
             if sum(int(c[i:i+2], 16) for i in (0, 2, 4)) > 180]
    return (light or common)[0][0]

def _ruled_grid(page, spans=None):
    """Table detection from ruled lines (horizontal+vertical strokes).
    Shared by Word/PowerPoint/Excel so all formats get the same table
    strength even where find_tables is unavailable or misses the grid."""
    horiz, vert = [], []
    for dr in page.get_drawings():
        for item in dr.get("items", []):
            if item[0] == "l":
                p1, p2 = item[1], item[2]
                if abs(p1.y-p2.y) < 1.5 and abs(p2.x-p1.x) > 30:
                    horiz.append((min(p1.x, p2.x), max(p1.x, p2.x), (p1.y+p2.y)/2))
                elif abs(p1.x-p2.x) < 1.5 and abs(p2.y-p1.y) > 12:
                    vert.append(((p1.x+p2.x)/2, min(p1.y, p2.y), max(p1.y, p2.y)))
            elif item[0] == "re":
                r = item[1]
                if r.width > 30 and r.height < 3:
                    horiz.append((r.x0, r.x1, (r.y0+r.y1)/2))
                elif r.height > 12 and r.width < 3:
                    vert.append(((r.x0+r.x1)/2, r.y0, r.y1))
    if len(horiz) < 3 or len(vert) < 3:
        return None
    # dominant table = lines sharing the most common x/y extent
    ys = _cluster([h[2] for h in horiz], tol=3.0)
    xs = _cluster([v[0] for v in vert], tol=3.0)
    # keep only edges that span most of the grid
    x0, x1, y0, y1 = min(xs), max(xs), min(ys), max(ys)
    ys = [y for y in ys if any(h[0] <= x0+6 and h[1] >= x1-6 and abs(h[2]-y) < 3 for h in horiz)]
    xs = [x for x in xs if any(v[1] <= y0+6 and v[2] >= y1-6 and abs(v[0]-x) < 3 for v in vert)]
    if len(xs) < 3 or len(ys) < 3:
        return None
    xs, ys = sorted(xs), sorted(ys)
    # merged cells: interior edge missing across a cell span
    merges = []
    for ri in range(len(ys)-1):
        for ci in range(len(xs)-1):
            # vertical edge at xs[ci+1] present within this row?
            if ci+1 < len(xs)-1 and not any(abs(v[0]-xs[ci+1]) < 3 and v[1] <= ys[ri]+4 and v[2] >= ys[ri+1]-4 for v in vert):
                merges.append((ri, ci, ri, ci+1))
            if ri+1 < len(ys)-1 and not any(abs(h[2]-ys[ri+1]) < 3 and h[0] <= xs[ci]+4 and h[1] >= xs[ci+1]-4 for h in horiz):
                merges.append((ri, ci, ri+1, ci))
    # normalize overlapping simple merges (keep maximal horizontal runs)
    merges = sorted(set(merges))
    kept = []
    for m in merges:
        if not any(not (m[2] < k[0] or k[2] < m[0] or m[3] < k[1] or k[3] < m[1]) for k in kept):
            kept.append(m)
    merges = kept
    owner = {}
    for r0, c0, r1, c1 in merges:
        for rr in range(r0, r1+1):
            for cc in range(c0, c1+1):
                owner[(rr, cc)] = (r0, c0)
    nrows, ncols = len(ys)-1, len(xs)-1
    pix = page.get_pixmap(matrix=pymupdf.Matrix(2, 2))
    shade = {}
    for rr in range(nrows):
        for cc in range(ncols):
            c = _cell_shade(page, xs[cc], ys[rr], xs[cc+1], ys[rr+1], pix)
            if c:
                shade[(rr, cc)] = c
    cells, vertical = {}, set()
    for s, dirv in (spans if spans is not None else _spans(page)):
        bx0, by0, bx1, by1 = s["bbox"]
        cx, cy = (bx0+bx1)/2, (by0+by1)/2
        if not (xs[0]-2 <= cx <= xs[-1]+2 and ys[0]-2 <= cy <= ys[-1]+2):
            continue
        cc = next((i for i in range(ncols) if xs[i]-2 <= cx <= xs[i+1]+2), None)
        rr = next((i for i in range(nrows) if ys[i]-2 <= cy <= ys[i+1]+2), None)
        if cc is None or rr is None:
            continue
        key = owner.get((rr, cc), (rr, cc))
        cells.setdefault(key, []).append((by0, -bx0, fix_arabic(s["text"]),
                                          "Bold" in s["font"], s["size"],
                                          _color_hex(s.get("color", 0))))
        if abs(dirv[1]) > 0.5:
            vertical.add(key)
    if len(cells) < 3:
        return None
    return {"bbox": pymupdf.Rect(xs[0], ys[0], xs[-1], ys[-1]), "xs": xs,
            "ys": ys, "merges": merges, "shade": shade, "cells": cells,
            "vertical": vertical}

def _any_grid(page, spans=None):
    return _rect_grid(page, spans) or _ruled_grid(page, spans)

def _outside_lines(page, spans, exclude_rects):
    """Text lines outside tables, reading order, with style — titles and
    headings must survive in every format, not only in Word."""
    lines = {}
    for s, dirv in spans:
        r = pymupdf.Rect(s["bbox"])
        cx, cy = (r.x0+r.x1)/2, (r.y0+r.y1)/2
        if any(tr.x0-2 <= cx <= tr.x1+2 and tr.y0-2 <= cy <= tr.y1+2 for tr in exclude_rects):
            continue
        if abs(dirv[1]) > 0.5:
            key = ("v", round(cx/8))
        else:
            key = ("h", round(r.y0/8))
        lines.setdefault(key, []).append((s, dirv))
    out = []
    for key, parts in lines.items():
        parts.sort(key=lambda x: -x[0]["bbox"][0])
        txt = fix_arabic(" ".join(s["text"] for s, _ in parts))
        if not txt:
            continue
        x0 = min(s["bbox"][0] for s, _ in parts); x1 = max(s["bbox"][2] for s, _ in parts)
        y0 = min(s["bbox"][1] for s, _ in parts); y1 = max(s["bbox"][3] for s, _ in parts)
        size = max(s["size"] for s, _ in parts)
        out.append({"text": txt, "bbox": (x0, y0, x1, y1), "size": size,
                    "bold": any("Bold" in s["font"] or s.get("flags", 0) & 16 for s, _ in parts),
                    "italic": any("Italic" in s["font"] or "Oblique" in s["font"] or s.get("flags", 0) & 2 for s, _ in parts),
                    "color": _color_hex(parts[0][0].get("color", 0)),
                    "vertical": key[0] == "v"})
    return sorted(out, key=lambda l: (l["bbox"][1], -l["bbox"][0]))

def _render_rect_grid(d, g, report):
    nrows, ncols = len(g["ys"])-1, len(g["xs"])-1
    # Visual column order, no bidiVisual: Word+LibreOffice then render the
    # table exactly as in the PDF (RTL paragraphs inside cells).
    tb = d.add_table(rows=nrows, cols=ncols)
    tb.style = 'Table Grid'
    tb.autofit = False
    lay=OxmlElement('w:tblLayout'); lay.set(qn('w:type'),'fixed'); tb._tbl.tblPr.append(lay)
    ind=OxmlElement('w:tblInd'); ind.set(qn('w:w'),str(int(max(g["xs"][0]-36,0)*20))); ind.set(qn('w:type'),'dxa'); tb._tbl.tblPr.append(ind)
    widths = [g["xs"][i+1]-g["xs"][i] for i in range(ncols)]
    scale = min(1.0, 720.0/sum(widths))
    widths = [w*scale for w in widths]
    grid = tb._tbl.find(qn('w:tblGrid'))
    if grid is not None:
        for gc, w in zip(grid.findall(qn('w:gridCol')), widths):
            gc.set(qn('w:w'), str(int(w*20)))
    for ri in range(nrows):
        trPr = tb.rows[ri]._tr.get_or_add_trPr()
        th = OxmlElement('w:trHeight')
        th.set(qn('w:val'), str(int((g["ys"][ri+1]-g["ys"][ri])*20)))
        th.set(qn('w:hRule'), 'atLeast')
        trPr.append(th)
        for ci in range(ncols):
            tb.cell(ri, ci).width = Emu(int(widths[ci]*EMU_PT))
    for r0, c0, r1, c1 in g["merges"]:
        tb.cell(r0, c0).merge(tb.cell(r1, c1))
    covered = {(rr, cc) for r0, c0, r1, c1 in g["merges"]
               for rr in range(r0, r1+1) for cc in range(c0, c1+1)
               if (rr, cc) != (r0, c0)}
    for (ri, ci), fill in g["shade"].items():
        if (ri, ci) in covered:
            continue
        tcPr = tb.cell(ri, ci)._tc.get_or_add_tcPr()
        shd = OxmlElement('w:shd')
        shd.set(qn('w:val'), 'clear'); shd.set(qn('w:fill'), fill)
        # tcPr schema order: shd before tcMar/vAlign; append is tolerated
        # by Word but LibreOffice dropped some fills -> insert early
        tcPr.insert(0, shd)
        va = OxmlElement('w:vAlign'); va.set(qn('w:val'), 'center')
        tcPr.append(va)
    for (ri, ci), parts in g["cells"].items():
        parts.sort()
        txt = " ".join(p[2] for p in parts).strip()
        if not txt:
            continue
        report["texts"].append(txt)
        cell = tb.cell(ri, ci)
        cell.text = ""
        # merged-cell width for sizing (wide band label stays big, like original)
        span_w = widths[ci]
        for r0, c0, r1, c1 in g["merges"]:
            if (r0, c0) == (ri, ci):
                span_w = sum(widths[c0:c1+1])
        size = min(max(parts[0][4]*0.66, 11), 28 if span_w > 300 else 16)
        bold = any(p[3] for p in parts)
        color = parts[0][5] if len(parts[0]) > 5 else "000000"
        if (ri, ci) in g["vertical"]:
            # Exact fix: real vertical cell text (tbRl = bottom-to-top, as in
            # the original), one line at near-original size, Arabic cs font.
            # Stacked tiny words were the rejected defect.
            tcPr = cell._tc.get_or_add_tcPr()
            mar = OxmlElement('w:tcMar')
            for side in ('left','right','top','bottom'):
                m = OxmlElement(f'w:{side}'); m.set(qn('w:w'),'0'); m.set(qn('w:type'),'dxa'); mar.append(m)
            tcPr.append(mar)
            td = OxmlElement('w:textDirection'); td.set(qn('w:val'), 'tbRl')
            tcPr.append(td)
            vsize = min(parts[0][4] * 0.92, widths[ci] * 0.55)
            _para(cell, txt, vsize, bold=bold, color=color,
                  align=WD_ALIGN_PARAGRAPH.CENTER, font=VERT_FONT)
        else:
            _para(cell, txt, size, bold=bold, color=color,
                  align=WD_ALIGN_PARAGRAPH.CENTER)
    report["tables"] += 1

def convert_editable(pdf_bytes, password="", pages=""):
    src = _open(pdf_bytes, password)
    idx = _page_indexes(pages, len(src))
    d = Document()
    report = {"pages": len(idx), "tables": 0, "texts": [], "ocr_pages": [], "scanned_pages": [], "images": 0}
    for n, i in enumerate(idx):
        page = src[i]
        if n:
            sec = d.add_section()
            sec.orientation = WD_ORIENT.LANDSCAPE if page.rect.width > page.rect.height else WD_ORIENT.PORTRAIT
            sec.page_width, sec.page_height = Emu(int(page.rect.width*EMU_PT)), Emu(int(page.rect.height*EMU_PT))
            sec.left_margin = sec.right_margin = sec.top_margin = sec.bottom_margin = Emu(int(36*EMU_PT))
        sec = d.sections[-1]
        W, H = page.rect.width, page.rect.height
        if n == 0:
            sec.orientation = WD_ORIENT.LANDSCAPE if W > H else WD_ORIENT.PORTRAIT
            sec.page_width, sec.page_height = Emu(int(W*EMU_PT)), Emu(int(H*EMU_PT))
            sec.left_margin = sec.right_margin = Emu(int(36*EMU_PT))
            sec.top_margin = sec.bottom_margin = Emu(int(36*EMU_PT))
            # page side colour sampled from the PDF corner (pastel wash in
            # the original) instead of plain white
            pix = page.get_pixmap(matrix=pymupdf.Matrix(1, 1))
            # lighten toward white: corner sample alone is the saturated
            # end of the gradient, the page wash overall is pastel
            r_, g_, b_ = [int(v + (255-v)*0.65) for v in pix.pixel(6, 6)[:3]]
            if (r_, g_, b_) != (255, 255, 255):
                bg = OxmlElement('w:background')
                bg.set(qn('w:color'), f"{r_:02X}{g_:02X}{b_:02X}")
                d.element.insert(0, bg)
                settings = d.settings.element
                disp = OxmlElement('w:displayBackgroundShape')
                disp.set(qn('w:val'), '1')
                settings.append(disp)
        _sp, _is_ocr = _page_spans(page, report)
        if _is_ocr:
            for s_, _d in sorted(_sp, key=lambda x: (round(x[0]["bbox"][1]/6), -x[0]["bbox"][0])):
                t_ = fix_arabic(s_["text"])
                if t_:
                    report["texts"].append(t_)
                    _para(d, t_, min(max(s_["size"], 11), 20))
            continue
        if len(page.get_text().strip()) < 20:
            # scanned page without OCR in a mixed document: keep the page
            # image so nothing is silently lost, and warn in the report
            png = page.get_pixmap(matrix=pymupdf.Matrix(2, 2)).tobytes("png")
            d.add_picture(io.BytesIO(png), width=Emu(int((W-72)*EMU_PT)))
            report["images"] += 1
            continue
        tables = []
        try:
            tables = page.find_tables().tables
        except Exception:
            _sp, _is_ocr = _page_spans(page, report)
        if _is_ocr:
            for s_, _d in sorted(_sp, key=lambda x: (round(x[0]["bbox"][1]/6), -x[0]["bbox"][0])):
                t_ = fix_arabic(s_["text"])
                if t_:
                    report["texts"].append(t_)
                    _para(d, t_, min(max(s_["size"], 11), 20))
            continue
        if len(page.get_text().strip()) < 20:
            # scanned page without OCR in a mixed document: keep the page
            # image so nothing is silently lost, and warn in the report
            png = page.get_pixmap(matrix=pymupdf.Matrix(2, 2)).tobytes("png")
            d.add_picture(io.BytesIO(png), width=Emu(int((W-72)*EMU_PT)))
            report["images"] += 1
            continue
        tables = []
        grid = None if tables else _any_grid(page, _sp)
        table_rects = [pymupdf.Rect(t.bbox) for t in tables]
        if grid:
            table_rects.append(grid["bbox"])
        # text lines outside tables, top-to-bottom
        lines = []
        for b in page.get_text("dict")["blocks"]:
            if b["type"] != 0:
                continue
            for l in b["lines"]:
                txt = fix_arabic(" ".join(s["text"] for s in l["spans"]))
                if not txt:
                    continue
                r = pymupdf.Rect(l["bbox"])
                if any(r.intersects(tr) and (r & tr).get_area() > 0.6*r.get_area()
                       for tr in table_rects):
                    continue
                size = max(s["size"] for s in l["spans"])
                color = _color_hex(l["spans"][0].get("color", 0))
                # enclosing filled shape (e.g. blue title box) -> paragraph
                # shading, so white title text is not black-on-white and the
                # side/title colours survive in editable mode
                cx, cy = (r.x0+r.x1)/2, (r.y0+r.y1)/2
                shading = None; ind_l = ind_r = 0
                for dr in page.get_drawings():
                    dr_r = dr["rect"]
                    if dr.get("fill") and dr_r.x0 <= cx <= dr_r.x1 \
                            and dr_r.y0 <= cy <= dr_r.y1 \
                            and dr_r.width > r.width and dr_r.height > r.height:
                        shading = "".join(f"{int(round(v*255)):02X}"
                                          for v in dr["fill"])
                        ind_l, ind_r = max(dr_r.x0-36,0), max(W-dr_r.x1-36,0)
                if shading is None and color.upper() in ("FFFFFF", "FFFFFE"):
                    # coloured title box may be an image, not a drawing:
                    # sample the pixels just beside the white text
                    pix = page.get_pixmap(matrix=pymupdf.Matrix(2, 2))
                    pts = [(r.x0-10, cy), (r.x1+10, cy),
                           (cx, r.y0-8), (cx, r.y1+8)]
                    samples = []
                    for px, py in pts:
                        ix, iy = int(px*2), int(py*2)
                        if 0 <= ix < pix.width and 0 <= iy < pix.height:
                            samples.append(pix.pixel(ix, iy)[:3])
                    dark = [s for s in samples if sum(s) < 600]
                    if dark:
                        s = min(dark, key=sum)
                        shading = f"{s[0]:02X}{s[1]:02X}{s[2]:02X}"
                        # scan the row for the coloured box extent so the
                        # shaded title paragraph matches its original width
                        row = int(cy*2)
                        def is_box(px):
                            r_,g_,b_ = pix.pixel(px,row)[:3]
                            return abs(r_-s[0])+abs(g_-s[1])+abs(b_-s[2]) < 90
                        lx = int(r.x0*2)
                        while lx > 0 and is_box(lx-2): lx -= 2
                        rx = int(r.x1*2)
                        while rx < pix.width-2 and is_box(rx+2): rx += 2
                        if rx-lx > r.width*2:
                            ind_l = max(lx/2-36, 0); ind_r = max(W-rx/2-36, 0)
                lines.append((l["bbox"][1], txt, size, color, shading, ind_l, ind_r, pymupdf.Rect(l["bbox"])))
        for _, txt, size, color, shading, ind_l, ind_r, _lr in sorted(lines):
            report["texts"].append(txt)
            p = _para(d, txt, min(max(size*0.88 if shading else size, 11), 22), bold=size >= 15,
                      color=color, shading=shading,
                      align=WD_ALIGN_PARAGRAPH.CENTER if shading
                      else WD_ALIGN_PARAGRAPH.RIGHT)
            try:
                if re.match(r"^[•·\-–]\s", txt):
                    p.style = d.styles['List Bullet']
                elif re.match(r"^\d+[.)]\s", txt):
                    p.style = d.styles['List Number']
                elif size >= 18 and not shading:
                    p.style = d.styles['Heading 2']
            except Exception:
                pass
            if shading:
                # RTL paragraph: renderers swap visual sides of indents
                p.paragraph_format.left_indent = Emu(int(max(ind_r-12,0)*EMU_PT))
                p.paragraph_format.right_indent = Emu(int(max(ind_l-12,0)*EMU_PT))
        for img in page.get_image_info(xrefs=True):
            r = pymupdf.Rect(img["bbox"])
            if r.width < 40 or r.height < 40 or not img.get("xref"):
                continue
            if r.get_area() > 0.5 * W * H:
                continue  # page background, already sampled as page colour
            if any(r.contains(pymupdf.Point((lr.x0+lr.x1)/2, (lr.y0+lr.y1)/2))
                   for *_, lr in lines):
                continue  # decorative box behind text, shading already kept
            if any(r.intersects(tr) and (r & tr).get_area() > 0.6*r.get_area() for tr in table_rects):
                continue
            try:
                pix = pymupdf.Pixmap(src, img["xref"])
                if pix.n > 4:
                    pix = pymupdf.Pixmap(pymupdf.csRGB, pix)
                d.add_picture(io.BytesIO(pix.tobytes("png")),
                              width=Emu(int(min(r.width, W-72, 110*r.width/max(r.height,1))*EMU_PT)))
                report["images"] += 1
            except Exception:
                pass
        if grid:
            _render_rect_grid(d, grid, report)
        for t in tables:
            rows = t.extract()
            if not rows:
                continue
            report["tables"] += 1
            tb = d.add_table(rows=len(rows), cols=max(len(r) for r in rows))
            tb.style = 'Table Grid'
            # RTL table direction
            tblPr = tb._tbl.tblPr
            bidi = OxmlElement('w:bidiVisual'); tblPr.append(bidi)
            for ri, row in enumerate(rows):
                # extract() is LTR visual order; reverse for RTL logical order
                cells = list(reversed(row))
                for ci, val in enumerate(cells):
                    txt = fix_arabic((val or "").replace("\n", " "))
                    if txt:
                        report["texts"].append(txt)
                    cell = tb.cell(ri, ci)
                    cell.text = ""
                    _para(cell, txt, 12, bold=(ri == 0),
                          align=WD_ALIGN_PARAGRAPH.CENTER)
    out = io.BytesIO(); d.save(out)
    return out.getvalue(), report

def preview_pngs(pdf_bytes, max_pages=3, zoom=1.2):
    src = pymupdf.open(stream=pdf_bytes, filetype="pdf")
    return [src[i].get_pixmap(matrix=pymupdf.Matrix(zoom, zoom)).tobytes("png")
            for i in range(min(len(src), max_pages))], len(src)

def convert(pdf_bytes, mode, password="", pages=""):
    info = analyze(pdf_bytes, password, pages)
    if info["scanned_pages"] and len(info["scanned_pages"]) == info["pages_selected"] \
            and not info["ocr_available"] and mode != "design":
        raise ValueError("الملف ممسوح ضوئيًا (صورة بلا نص) وOCR غير متاح على هذا الخادم — جرّب وضع نفس التصميم أو ملفًا بنص مدمج")
    fn = convert_design if mode == "design" else convert_editable
    docx, report = fn(pdf_bytes, password=password, pages=pages)
    report.update(info)
    report["warnings"] = []
    if report.get("scanned_pages"):
        report["warnings"].append("صفحات ممسوحة بلا OCR: " + "، ".join(map(str, report["scanned_pages"])))
    if report.get("ocr_pages"):
        report["warnings"].append("صفحات قُرئت بـOCR (راجع الأرقام والأسماء): " + "، ".join(map(str, report["ocr_pages"])))
    if info["broken_lam_alef_after"]:
        report["warnings"].append("تبقّت أشكال لام ألف تحتاج مراجعة يدوية")
    # reopen proof: never report success on a corrupt DOCX
    Document(io.BytesIO(docx))
    return docx, report

# ---------- PowerPoint / Excel (same extraction strength as Word) ----------
def _fit_font_size(text, size, box_w, scale=0.92):
    """Shrink like Word design mode so substituted fonts never overflow."""
    size = max(size * scale, 7)
    est = _est_width(text, size)
    if box_w and est > box_w * 1.12:
        size *= box_w * 1.12 / est
    return max(size, 7)

def _pptx_set_run(run, text, size, bold, italic, color_hex, font=FONT):
    from pptx.util import Pt as PPt
    from pptx.dml.color import RGBColor as PRGB
    run.text = text
    f = run.font
    f.size = PPt(size); f.bold = bold; f.italic = italic; f.name = font
    c = (color_hex or "000000").rjust(6, "0")[-6:]
    try:
        f.color.rgb = PRGB(int(c[0:2], 16), int(c[2:4], 16), int(c[4:6], 16))
    except Exception:
        pass
    rPr = run._r.get_or_add_rPr()
    for tag in ('a:latin', 'a:cs'):
        el = rPr.find(qn(tag))
        if el is None:
            el = OxmlElement(tag); rPr.append(el)
        el.set('typeface', font)

def _pptx_textbox(slide, x, y, w, h, text, size, bold, italic, color,
                  align_center=True, rotation=0, font=FONT):
    from pptx.util import Emu as PEmu
    from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
    tb = slide.shapes.add_textbox(PEmu(int(x*EMU_PT)), PEmu(int(y*EMU_PT)),
                                  PEmu(int(max(w, 10)*EMU_PT)),
                                  PEmu(int(max(h, 10)*EMU_PT)))
    tb.name = "مربع نص"
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER if align_center else (
        PP_ALIGN.RIGHT if _is_arabic(text) else PP_ALIGN.LEFT)
    _pptx_set_run(p.add_run(), text, size, bold, italic, color, font)
    pPr = p._p.get_or_add_pPr(); pPr.set('rtl', '1' if _is_arabic(text) else '0')
    if rotation:
        tb.rotation = rotation
    return tb

# ---- grouped native text: one text frame per visual text block ----
# A slide whose design has 4 text boxes must come out with ~4 text boxes,
# each holding several paragraphs/runs — never one box per span/line and
# never text rendered inside a picture.

def _frag_style(s):
    return {"size": s["size"],
            "bold": "Bold" in s["font"] or bool(s.get("flags", 0) & 16),
            "italic": ("Italic" in s["font"] or "Oblique" in s["font"]
                       or bool(s.get("flags", 0) & 2)),
            "color": _color_hex(s.get("color", 0))}

def _pptx_lines(page, exclude_rects, ocr_spans=None):
    """Visual text lines with styled runs, block id and enclosing shape.

    PDF span fragments sitting on the same visual row (a heading split
    into '3' + '-' + words) are merged back into one line; separate
    columns on the same row stay separate lines.
    """
    frags = []
    if ocr_spans is not None:
        for s, dirv in ocr_spans:
            frags.append({"text": s["text"], "bbox": tuple(s["bbox"]),
                          "dir": dirv, "block": -1, "line_id": None,
                          **_frag_style(s)})
    else:
        for bi, b in enumerate(page.get_text("dict")["blocks"]):
            if b["type"] != 0:
                continue
            for li, l in enumerate(b["lines"]):
                for s in l["spans"]:
                    if s["text"].strip():
                        frags.append({"text": s["text"],
                                      "bbox": tuple(s["bbox"]),
                                      "dir": l["dir"], "block": bi,
                                      "line_id": (bi, li),
                                      **_frag_style(s)})
    frags = [f for f in frags if not any(
        tr.x0-2 <= (f["bbox"][0]+f["bbox"][2])/2 <= tr.x1+2 and
        tr.y0-2 <= (f["bbox"][1]+f["bbox"][3])/2 <= tr.y1+2
        for tr in exclude_rects)]
    drawings = page.get_drawings()
    page_area = page.rect.width * page.rect.height
    def enclosing(cx, cy, lw):
        best = None
        for dr in drawings:
            r = dr["rect"]
            if not dr.get("fill"):
                continue
            if r.x0-2 <= cx <= r.x1+2 and r.y0-2 <= cy <= r.y1+2 \
                    and r.width >= lw*0.92 and r.height >= 14 \
                    and r.get_area() < 0.55*page_area:
                if best is None or r.get_area() < best.get_area():
                    best = r
        if best is None:
            return None
        return tuple(round(v) for v in (best.x0, best.y0, best.x1, best.y1))
    for f in frags:
        fx0, fy0, fx1, fy1 = f["bbox"]
        f["shape"] = enclosing((fx0+fx1)/2, (fy0+fy1)/2, fx1-fx0)
    horiz = [f for f in frags if abs(f["dir"][1]) <= 0.5]
    vert = [f for f in frags if abs(f["dir"][1]) > 0.5]
    rows = []
    for f in sorted(horiz, key=lambda f: ((f["bbox"][1]+f["bbox"][3])/2,
                                          -f["bbox"][0])):
        placed = False
        for row in rows:
            y0 = min(x["bbox"][1] for x in row)
            y1 = max(x["bbox"][3] for x in row)
            ov = min(y1, f["bbox"][3]) - max(y0, f["bbox"][1])
            if ov < 0.45 * min(y1-y0, f["bbox"][3]-f["bbox"][1]):
                continue
            if f["shape"] is not None and any(
                    x["shape"] is not None and x["shape"] != f["shape"]
                    for x in row):
                continue  # neighbouring cards/columns on the same row
            gap = min(abs(f["bbox"][0]-x["bbox"][2]) if f["bbox"][0] >= x["bbox"][2]
                      else abs(x["bbox"][0]-f["bbox"][2]) if x["bbox"][0] >= f["bbox"][2]
                      else 0 for x in row)
            same_pdf_line = f.get("line_id") is not None and any(
                x.get("line_id") == f["line_id"] for x in row)
            if same_pdf_line or gap <= max(20.0, 1.5*f["size"]):
                row.append(f); placed = True; break
        if not placed:
            rows.append([f])
    lines = []
    for row in rows:
        x0 = min(f["bbox"][0] for f in row); x1 = max(f["bbox"][2] for f in row)
        y0 = min(f["bbox"][1] for f in row); y1 = max(f["bbox"][3] for f in row)
        raw = " ".join(f["text"] for f in row)
        rtl = _is_arabic(raw)
        ordered = sorted(row, key=lambda f: -f["bbox"][0] if rtl else f["bbox"][0])
        runs = []
        for i, f in enumerate(ordered):
            t = fix_arabic(f["text"])
            if not t:
                continue
            if i and runs:
                prev = ordered[i-1]
                gap = (prev["bbox"][0]-f["bbox"][2]) if rtl else \
                      (f["bbox"][0]-prev["bbox"][2])
                if gap > 0.16*f["size"] and not runs[-1]["text"].endswith(" ") \
                        and not t.startswith(("،", ".", "؛", ":", ")", "٪", "%")):
                    runs[-1]["text"] += " "
            runs.append({"text": t, "size": f["size"], "bold": f["bold"],
                         "italic": f["italic"], "color": f["color"]})
        if not runs:
            continue
        text = fix_arabic("".join(r["text"] for r in runs))
        lines.append({
            "runs": runs, "text": text, "bbox": (x0, y0, x1, y1),
            "size": max(f["size"] for f in row),
            "bold": any(f["bold"] for f in row),
            "color": max(row, key=lambda f: len(f["text"]))["color"],
            "block": row[0]["block"] if len({f["block"] for f in row}) == 1 else -2,
            "shape": (row[0]["shape"] if len({f["shape"] for f in row}) == 1
                      else enclosing((x0+x1)/2, (y0+y1)/2, x1-x0)),
            "vertical": False, "rtl": rtl})
    for f in vert:
        t = fix_arabic(f["text"])
        if not t:
            continue
        x0, y0, x1, y1 = f["bbox"]
        lines.append({
            "runs": [{"text": t, "size": f["size"], "bold": f["bold"],
                      "italic": f["italic"], "color": f["color"]}],
            "text": t, "bbox": f["bbox"], "size": f["size"],
            "bold": f["bold"], "color": f["color"], "block": f["block"],
            "shape": enclosing((x0+x1)/2, (y0+y1)/2, 10),
            "vertical": True, "rtl": _is_arabic(t)})
    return sorted(lines, key=lambda l: (l["bbox"][1], -l["bbox"][0]))

_HEADING_START = re.compile(
    r"^[:.)\-]?\s*(س\s?\d+|\d+\s*س)\b|^\d+\s*[-.)]\s|"
    r"^\(\s*\d+\s*\)|^(السؤال|المحور|الدرس|الوحدة|الفصل|الباب)\b")

def _group_lines(lines, separators=()):
    """Greedy column-aware grouping of lines into text blocks.

    Lines join the nearest open group above them when they are close
    vertically, overlap or share an edge horizontally, and have a
    compatible size — or when they sit in the same filled card / PDF
    block. A large gap, a heading start, a big size jump or a different
    enclosing card starts a new box. Columns never merge through a
    full-width line: overlap is judged against the group's last line.
    """
    groups = []
    for line in lines:
        if line["vertical"]:
            groups.append({"lines": [line], "bbox": line["bbox"],
                           "shape": line["shape"], "vertical": True})
            continue
        x0, y0, x1, y1 = line["bbox"]
        best, best_score = None, None
        for g in groups:
            if g["vertical"]:
                continue
            last = g["lines"][-1]
            lx0, ly0, lx1, ly1 = last["bbox"]
            if y0 < ly0 - 2:
                continue
            gap = y0 - ly1
            size = max(line["size"], last["size"])
            same_shape = line["shape"] is not None and \
                line["shape"] == g["shape"]
            # stacked cells of one column (same card x-range) still form
            # one column text box; side-by-side cards never merge
            column_cells = (
                line["shape"] is not None and g["shape"] is not None
                and abs(line["shape"][0]-g["shape"][0]) <= 14
                and abs(line["shape"][2]-g["shape"][2]) <= 14
                and line["shape"][1] >= g["shape"][3] - 4)
            if line["shape"] is not None and g["shape"] is not None \
                    and not same_shape and not column_cells:
                continue
            if any(ly1 - 2 <= sy <= y0 + 2 and sx0 < x1 and sx1 > x0
                   for sx0, sy, sx1 in separators):
                continue  # a ruled separator starts a new block
            same_block = line["block"] >= 0 and line["block"] == last["block"]
            bullet = bool(re.match(r"^[•·▪◦\-–—*]\s", line["text"])) or \
                bool(re.match(r"^[•·▪◦\-–—*]\s", last["text"]))
            max_gap = size * (1.6 if same_shape else
                              1.35 if (same_block or bullet) else 0.92)
            if gap > max_gap or gap < -0.6*size:
                continue
            if column_cells and not same_shape and gap > 1.25*size:
                continue
            overlap = min(x1, lx1) - max(x0, lx0)
            ratio = overlap / max(min(x1-x0, lx1-lx0), 1)
            edge = min(abs(x1-lx1), abs(x0-lx0),
                       abs((x0+x1)/2-(lx0+lx1)/2))
            if ratio < 0.16 and edge > max(16.0, 0.9*size) and not same_shape:
                continue
            sratio = max(line["size"], last["size"]) / \
                max(min(line["size"], last["size"]), 1)
            if sratio > (2.3 if (same_shape or same_block) else 1.5):
                continue
            if sratio >= 1.38 and line["bold"] != last["bold"] \
                    and not (same_shape or same_block):
                continue  # title band vs body text: separate boxes
            if _HEADING_START.match(line["text"]) and gap > 0.3*size \
                    and not (same_shape or same_block):
                continue  # new numbered question / section
            score = abs(gap) + 0.35*edge + (0 if same_shape else 6) \
                + (0 if same_block else 3)
            if best_score is None or score < best_score:
                best, best_score = g, score
        if best is None:
            groups.append({"lines": [line], "bbox": line["bbox"],
                           "shape": line["shape"], "vertical": False})
        else:
            best["lines"].append(line)
            bx0, by0, bx1, by1 = best["bbox"]
            best["bbox"] = (min(bx0, x0), min(by0, y0),
                            max(bx1, x1), max(by1, y1))
            if best["shape"] is None or line["shape"] is not None:
                best["shape"] = line["shape"] or best["shape"]
    return groups

def _pptx_group_box(slide, group, tx, ty, scale, report, page_w=10**9):
    """One native text frame for a whole block: a paragraph per visual
    line, styled runs inside, RTL. The box is expanded into free space
    and each paragraph gets a one-sided inset, so a substituted wider
    font extends into the expansion instead of wrapping/overlapping,
    while its anchored edge (right for Arabic, centre for titles)
    stays exactly where the PDF put it."""
    from pptx.util import Emu as PEmu, Pt as PPt
    from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
    lines = group["lines"]
    if group["vertical"]:
        line = lines[0]
        x0, y0, x1, y1 = line["bbox"]
        colw = max(x1-x0, 30)
        if group["shape"]:
            colw = max(colw, group["shape"][2]-group["shape"][0])
            cx = (group["shape"][0]+group["shape"][2])/2
        else:
            cx = (x0+x1)/2
        run = line["runs"][0]
        _pptx_textbox(slide, tx(cx)-(y1-y0)*scale/2,
                      ty((y0+y1)/2)-colw*scale/2,
                      (y1-y0+30)*scale, colw*scale, line["text"],
                      min(line["size"]*0.92, colw*0.55)*scale,
                      run["bold"], run["italic"], run["color"],
                      rotation=270, font=VERT_FONT)
        report["texts"].append(line["text"])
        return
    gx0, gy0, gx1, gy1 = group["bbox"]
    # expand: to the enclosing card when there is one, else into the
    # surrounding free space; never past the page edge
    bx0, bx1 = gx0, gx1
    if group["shape"] and group["shape"][2]-group["shape"][0] > gx1-gx0:
        bx0, bx1 = group["shape"][0], group["shape"][2]
    expand = 0.30*(gx1-gx0) + 18
    bx0 = max(0.0, min(bx0, gx0-expand))
    bx1 = min(page_w, max(bx1, gx1+expand))
    max_line_w = max(l["bbox"][2]-l["bbox"][0] for l in lines)
    if bx1-bx0 < 1.35*max_line_w:  # room for a wider substituted font
        need = 1.35*max_line_w - (bx1-bx0)
        bx0 = max(0.0, bx0-need/2); bx1 = min(page_w, bx1+need/2)
    tb = slide.shapes.add_textbox(
        PEmu(int(tx(bx0)*EMU_PT)), PEmu(int(ty(gy0-3)*EMU_PT)),
        PEmu(int((bx1-bx0)*scale*EMU_PT)),
        PEmu(int((gy1-gy0+10)*scale*EMU_PT)))
    tb.name = "مربع نص"
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.TOP
    for i, line in enumerate(lines):
        x0, y0, x1, y1 = line["bbox"]
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        left_in, right_in = x0-gx0, gx1-x1
        centered = abs(left_in-right_in) < max(18, 0.12*(gx1-gx0)) \
            and left_in > 14
        if centered:
            p.alignment = PP_ALIGN.CENTER
            diff = (bx0+bx1)/2 - (x0+x1)/2
            mar_l, mar_r = (0.0, 2*diff) if diff > 0 else (-2*diff, 0.0)
            if line["rtl"]:
                mar_l, mar_r = mar_r, mar_l
        elif line["rtl"]:
            p.alignment = PP_ALIGN.RIGHT
            # marL is the leading margin: on the right for RTL text
            mar_l, mar_r = max(bx1-x1, 0.0), 0.0
        else:
            p.alignment = PP_ALIGN.LEFT
            mar_l, mar_r = max(x0-bx0, 0.0), 0.0
        pPr = p._p.get_or_add_pPr()
        pPr.set('rtl', '1' if line["rtl"] else '0')
        pPr.set('marL', str(int(mar_l*scale*EMU_PT)))
        pPr.set('marR', str(int(mar_r*scale*EMU_PT)))
        # Arial/Liberation Arabic renders ~12% wider than most PDF
        # fonts (bold ~35% wider); these factors keep the rendered
        # width at the original width instead of wrapping.
        shrink = 0.74 if line["bold"] else 0.88
        avail = (bx1-bx0-mar_l-mar_r)
        est = sum(0.22 if ch == " " else 0.44 for ch in line["text"]) \
            * line["size"] * shrink
        if est > avail and avail > 20:
            shrink *= avail/est
        shrink = max(shrink, 0.62)
        if i+1 < len(lines):
            pitch = lines[i+1]["bbox"][1] - y0
            if pitch > 2:
                # rendered pitch = 1.17 * font * spacing; solve for
                # spacing so paragraphs land on their PDF rows
                p.line_spacing = min(max(
                    pitch/(1.17*line["size"]*shrink), 0.85), 1.9)
            p.space_after = PPt(0)
        for r in line["runs"]:
            _pptx_set_run(p.add_run(), r["text"],
                          max(r["size"]*shrink*scale, 6),
                          r["bold"], r["italic"], r["color"])
        report["texts"].append(line["text"])

def _rgb_hex(rgb):
    return "".join(f"{int(round(max(0, min(1, v))*255)):02X}" for v in rgb[:3])

def _set_fill_alpha(shape, opacity):
    try:
        clr = shape.fill.fore_color._xFill.find(qn('a:solidFill')) \
            .find(qn('a:srgbClr'))
        alpha = OxmlElement('a:alpha')
        alpha.set('val', str(int(opacity*100000)))
        clr.append(alpha)
    except Exception:
        pass

def _pptx_native_shapes(slide, page, tx, ty, scale, exclude_rects, report, lines=()):
    """Vector art as native PowerPoint shapes (rect / rounded / oval /
    line / freeform) with fill, stroke, width and dash preserved.
    Nothing is rasterised; only unusable micro-detail is dropped."""
    from pptx.util import Emu as PEmu, Pt as PPt
    from pptx.dml.color import RGBColor as PRGB
    from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
    from pptx.enum.dml import MSO_LINE_DASH_STYLE as MSO_LINE
    page_area = page.rect.width * page.rect.height
    cands, seen = [], set()
    for dr in page.get_drawings():
        r = dr["rect"]
        if r.get_area() > 0.92*page_area:
            continue  # page background -> slide background fill
        if r.width < 3 and r.height < 3:
            continue
        if (r.width < 1.6 or r.height < 1.6) and max(r.width, r.height) < 18:
            continue
        if any(r.intersects(tr) and (r & tr).get_area() > 0.6*r.get_area()
               for tr in exclude_rects):
            continue  # table grid: the native table draws it
        if (r.width < 3 or r.height < 3) and any(
                tr.x0-3 <= (r.x0+r.x1)/2 <= tr.x1+3 and
                tr.y0-3 <= (r.y0+r.y1)/2 <= tr.y1+3
                for tr in exclude_rects):
            continue  # table border line
        if not dr.get("fill") and not dr.get("color"):
            continue
        key = (round(r.x0), round(r.y0), round(r.x1), round(r.y1),
               str(dr.get("fill")), str(dr.get("color")),
               tuple(it[0] for it in dr.get("items", []))[:6])
        if key in seen:
            continue
        seen.add(key)
        cands.append(dr)
    if len(cands) > 280:  # dense vector pattern: keep the visible mass
        keep = sorted(cands, key=lambda d: -d["rect"].get_area())[:280]
        report["skipped_shapes"] = report.get("skipped_shapes", 0) + \
            len(cands) - len(keep)
        keep_ids = {id(d) for d in keep}
        cands = [d for d in cands if id(d) in keep_ids]
    pix = page.get_pixmap(matrix=pymupdf.Matrix(2, 2))
    def fill_visibility(r, hexcol):
        """(border_matches, interior_matches) of the fill colour in the
        rendered page. A shape hidden under a background image matches
        nowhere; a ring/outline path matches only at its border."""
        target = tuple(int(hexcol[i:i+2], 16) for i in (0, 2, 4))
        border = interior = 0
        for fy in (0.06, 0.28, 0.5, 0.72, 0.94):
            for fx in (0.06, 0.28, 0.5, 0.72, 0.94):
                c = _sample_color(page, r.x0+fx*r.width,
                                  r.y0+fy*r.height, pix)
                if not c:
                    continue
                rgb = tuple(int(c[i:i+2], 16) for i in (0, 2, 4))
                if sum(abs(a-b) for a, b in zip(rgb, target)) < 110:
                    if fx in (0.06, 0.94) or fy in (0.06, 0.94):
                        border += 1
                    else:
                        interior += 1
        return border, interior
    made = 0
    for dr in cands:
        r = dr["rect"]
        items = dr.get("items", [])
        kinds = [it[0] for it in items]
        outline_only = False
        if dr.get("fill") and r.width > 14 and r.height > 8:
            border_m, interior_m = fill_visibility(r, _rgb_hex(dr["fill"]))
            if border_m == 0 and interior_m == 0:
                report["skipped_shapes"] = \
                    report.get("skipped_shapes", 0) + 1
                continue  # hidden under a background layer in the PDF
            if interior_m == 0 and border_m >= 2:
                outline_only = True  # ring around text, not a panel
            fill_hex = _rgb_hex(dr["fill"])
            for l in lines:
                if l["bbox"][0] < r.x1 and l["bbox"][2] > r.x0 and \
                        l["bbox"][1] < r.y1 and l["bbox"][3] > r.y0 and any(
                        sum(abs(int(fill_hex[i:i+2], 16)
                                - int(run["color"][i:i+2], 16))
                            for i in (0, 2, 4)) < 90
                        for run in l["runs"]):
                    # text in the fill colour would be invisible on a
                    # solid panel: this path is its outline ring
                    outline_only = True
                    break
        try:
            if (r.height < 3 or r.width < 3) and dr.get("fill") \
                    and not dr.get("color"):
                shp = slide.shapes.add_connector(
                    MSO_CONNECTOR.STRAIGHT,
                    PEmu(int(tx(r.x0)*EMU_PT)),
                    PEmu(int(ty((r.y0+r.y1)/2)*EMU_PT)),
                    PEmu(int(tx(r.x1)*EMU_PT)),
                    PEmu(int(ty((r.y0+r.y1)/2)*EMU_PT)))
                hexcol = _rgb_hex(dr["fill"])
                shp.line.color.rgb = PRGB(int(hexcol[0:2], 16),
                                          int(hexcol[2:4], 16),
                                          int(hexcol[4:6], 16))
                shp.line.width = PPt(0.9*scale)
                if len(items) > 2:
                    shp.line.dash_style = MSO_LINE.DASH
                shp.name = "شكل"
                made += 1
                continue
            if kinds and all(k == "l" for k in kinds) and len(items) == 1:
                p1, p2 = items[0][1], items[0][2]
                shp = slide.shapes.add_connector(
                    MSO_CONNECTOR.STRAIGHT,
                    PEmu(int(tx(p1.x)*EMU_PT)), PEmu(int(ty(p1.y)*EMU_PT)),
                    PEmu(int(tx(p2.x)*EMU_PT)), PEmu(int(ty(p2.y)*EMU_PT)))
            elif kinds and all(k == "l" for k in kinds) and len(items) <= 40 \
                    and dr.get("fill"):
                pts = [(items[0][1].x*scale, items[0][1].y*scale)]
                pts += [(it[2].x*scale, it[2].y*scale) for it in items]
                fb = slide.shapes.build_freeform(
                    PEmu(int(tx(pts[0][0]/scale)*EMU_PT)),
                    PEmu(int(ty(pts[0][1]/scale)*EMU_PT)), scale=EMU_PT)
                fb.add_line_segments(
                    [(PEmu(int(tx(px/scale)*EMU_PT)),
                      PEmu(int(ty(py/scale)*EMU_PT))) for px, py in pts[1:]],
                    close=True)
                shp = fb.convert_to_shape()
            else:
                if "c" in kinds and 0.62 < r.width/max(r.height, 1) < 1.6 \
                        and "re" not in kinds and "l" not in kinds:
                    kind = MSO_SHAPE.OVAL
                elif "c" in kinds and "re" not in kinds:
                    kind = MSO_SHAPE.ROUNDED_RECTANGLE
                else:
                    kind = MSO_SHAPE.RECTANGLE
                shp = slide.shapes.add_shape(
                    kind, PEmu(int(tx(r.x0)*EMU_PT)),
                    PEmu(int(ty(r.y0)*EMU_PT)),
                    PEmu(int(max(r.width, 1)*scale*EMU_PT)),
                    PEmu(int(max(r.height, 1)*scale*EMU_PT)))
                if kind == MSO_SHAPE.ROUNDED_RECTANGLE:
                    try:
                        shp.adjustments[0] = 0.5 if outline_only else 0.08
                    except Exception:
                        pass
            shp.name = "شكل"
            made += 1
            if outline_only:
                shp.fill.background()
                hexcol = _rgb_hex(dr["fill"])
                shp.line.color.rgb = PRGB(int(hexcol[0:2], 16),
                                          int(hexcol[2:4], 16),
                                          int(hexcol[4:6], 16))
                shp.line.width = PPt(1.6*scale)
            elif dr.get("fill"):
                hexcol = _rgb_hex(dr["fill"])
                shp.fill.solid()
                shp.fill.fore_color.rgb = PRGB(int(hexcol[0:2], 16),
                                               int(hexcol[2:4], 16),
                                               int(hexcol[4:6], 16))
                op = dr.get("fill_opacity")
                if op is not None and op < 0.98:
                    _set_fill_alpha(shp, op)
            else:
                shp.fill.background()
            if outline_only:
                pass
            elif dr.get("color"):
                hexcol = _rgb_hex(dr["color"])
                shp.line.color.rgb = PRGB(int(hexcol[0:2], 16),
                                          int(hexcol[2:4], 16),
                                          int(hexcol[4:6], 16))
                shp.line.width = PPt(max((dr.get("width") or 0.75)*scale, 0.4))
                if dr.get("dashes") and dr["dashes"] not in ("[] 0", "[]0"):
                    shp.line.dash_style = MSO_LINE.DASH
            else:
                shp.line.fill.background()
            try:
                shp.shadow.inherit = False
            except Exception:
                pass
            if shp.has_text_frame:
                shp.text_frame.word_wrap = True
        except Exception:
            report["skipped_shapes"] = report.get("skipped_shapes", 0) + 1
    return made

def _dominant_color(page, rect):
    """Dominant colour + coverage of a region: a flat panel behind text
    is ~one colour, a real photo is not."""
    try:
        clip = pymupdf.Rect(rect) & page.rect
        if clip.is_empty:
            return None, 0.0
        zoom = min(64/max(clip.width, 1), 64/max(clip.height, 1), 2.0)
        pix = page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), clip=clip)
        from collections import Counter
        counts = Counter()
        step = max(1, pix.width//32)
        for yy in range(0, pix.height, step):
            for xx in range(0, pix.width, step):
                px = pix.pixel(xx, yy)[:3]
                counts[tuple(v//24*24 for v in px)] += 1
        total = sum(counts.values()) or 1
        (r, g, b), n = counts.most_common(1)[0]
        return f"{r:02X}{g:02X}{b:02X}", n/total
    except Exception:
        return None, 0.0

def _pptx_images(slide, src, page, tx, ty, scale, lines, exclude_rects,
                 report, scanned_fallback=False):
    """Only real photos/logos stay pictures. Full-page backgrounds and
    flat panels behind text become slide background / native rectangles,
    so no text ever sits inside (or on top of) a rendered image."""
    from pptx.util import Emu as PEmu
    from pptx.dml.color import RGBColor as PRGB
    from pptx.enum.shapes import MSO_SHAPE
    page_area = page.rect.width * page.rect.height
    pics = panels = skipped = 0
    seen = set()
    for img in page.get_image_info(xrefs=True):
        r = pymupdf.Rect(img["bbox"])
        key = (img.get("xref"), round(r.x0), round(r.y0),
               round(r.x1), round(r.y1))
        if key in seen:
            continue
        seen.add(key)
        if not img.get("xref"):
            skipped += 1  # inline background layer, replaced natively
            continue
        if r.width < 12 or r.height < 12:
            skipped += 1
            continue
        if any(r.intersects(tr) and (r & tr).get_area() > 0.6*r.get_area()
               for tr in exclude_rects):
            skipped += 1
            continue
        inside = [l for l in lines
                  if r.x0-2 <= (l["bbox"][0]+l["bbox"][2])/2 <= r.x1+2
                  and r.y0-2 <= (l["bbox"][1]+l["bbox"][3])/2 <= r.y1+2]
        is_bg = r.get_area() > 0.5*page_area
        if (is_bg or inside) and not scanned_fallback:
            color, coverage = _dominant_color(page, r)
            if is_bg or coverage > 0.62:
                skipped += 1
                if not is_bg and color:
                    shp = slide.shapes.add_shape(
                        MSO_SHAPE.RECTANGLE, PEmu(int(tx(r.x0)*EMU_PT)),
                        PEmu(int(ty(r.y0)*EMU_PT)),
                        PEmu(int(r.width*scale*EMU_PT)),
                        PEmu(int(r.height*scale*EMU_PT)))
                    shp.name = "لوحة"
                    shp.fill.solid()
                    shp.fill.fore_color.rgb = PRGB(int(color[0:2], 16),
                                                   int(color[2:4], 16),
                                                   int(color[4:6], 16))
                    shp.line.fill.background()
                    shp.shadow.inherit = False
                    panels += 1
                continue
        try:
            info = src.extract_image(img["xref"])
            data = info["image"]
            if info.get("smask"):
                # raw extracted JPEG loses the transparency mask and
                # shows a black box; recombine base + mask as PNG
                base = pymupdf.Pixmap(src, img["xref"])
                if base.n > 4:
                    base = pymupdf.Pixmap(pymupdf.csRGB, base)
                if base.alpha:
                    base = pymupdf.Pixmap(base, 0)
                mask = pymupdf.Pixmap(src, info["smask"])
                data = pymupdf.Pixmap(base, mask).tobytes("png")
            elif info.get("ext") not in ("png", "jpeg", "jpg", "gif", "bmp"):
                pix = pymupdf.Pixmap(src, img["xref"])
                if pix.n > 4:
                    pix = pymupdf.Pixmap(pymupdf.csRGB, pix)
                data = pix.tobytes("png")
            pic = slide.shapes.add_picture(
                io.BytesIO(data), PEmu(int(tx(r.x0)*EMU_PT)),
                PEmu(int(ty(r.y0)*EMU_PT)),
                width=PEmu(int(r.width*scale*EMU_PT)),
                height=PEmu(int(r.height*scale*EMU_PT)))
            pic.name = "صورة"
            pics += 1
        except Exception:
            skipped += 1
    report["skipped_images"] = report.get("skipped_images", 0) + skipped
    return pics, panels


def _pptx_cell_grid(page, spans):
    """Table drawn as tiled filled cell rectangles (common in slides):
    the shared grid detector misses it when a big panel contains the
    cells. Detect the tiling directly; native table, not 12 boxes."""
    page_area = page.rect.width * page.rect.height
    rects = []
    for dr in page.get_drawings():
        r = dr["rect"]
        if dr.get("fill") and r.width > 50 and r.height > 20 \
                and r.get_area() < 0.12*page_area \
                and any(it[0] == "re" for it in dr.get("items", [])):
            rects.append((r, dr["fill"]))
    if len(rects) < 6:
        return None
    xs = _cluster([v for r, _ in rects for v in (r.x0, r.x1)], tol=6.0)
    ys = _cluster([v for r, _ in rects for v in (r.y0, r.y1)], tol=6.0)
    if len(xs) < 3 or len(ys) < 3:
        return None
    def idx(vals, v):
        return min(range(len(vals)), key=lambda i: abs(vals[i]-v))
    nrows, ncols = len(ys)-1, len(xs)-1
    if nrows*ncols > 400:
        return None
    shade, merges, matched = {}, [], set()
    for r, f in rects:
        c0, c1 = idx(xs, r.x0), idx(xs, r.x1)-1
        r0, r1 = idx(ys, r.y0), idx(ys, r.y1)-1
        if c1 < c0 or r1 < r0:
            continue
        if abs(xs[c0]-r.x0) > 7 or abs(xs[c1+1]-r.x1) > 7 \
                or abs(ys[r0]-r.y0) > 7 or abs(ys[r1+1]-r.y1) > 7:
            continue
        shade[(r0, c0)] = _rgb_hex(f)
        for rr in range(r0, r1+1):
            for cc in range(c0, c1+1):
                matched.add((rr, cc))
        if (r1, c1) != (r0, c0) and (r0, c0, r1, c1) not in merges:
            merges.append((r0, c0, r1, c1))
    if len(matched) < 6 or len(matched) < 0.6*nrows*ncols:
        return None
    bbox = pymupdf.Rect(xs[0], ys[0], xs[-1], ys[-1])
    if bbox.get_area() < 0.12*page_area:
        return None
    owner = {}
    for r0, c0, r1, c1 in merges:
        for rr in range(r0, r1+1):
            for cc in range(c0, c1+1):
                owner[(rr, cc)] = (r0, c0)
    cells, vertical = {}, set()
    # words, not spans: one span can carry two columns' text in a
    # single string, words land in their own cell by position
    for w in page.get_text("words"):
        wx0, wy0, wx1, wy1, wtext = w[:5]
        if not wtext.strip():
            continue
        cy = (wy0+wy1)/2
        cc = max(range(ncols), key=lambda k: min(xs[k+1], wx1)
                 - max(xs[k], wx0), default=None)
        if cc is not None and min(xs[cc+1], wx1) - max(xs[cc], wx0) <= 0:
            cc = None
        rr = next((k for k in range(nrows) if ys[k]-2 <= cy <= ys[k+1]+2), None)
        if cc is None or rr is None:
            continue
        # style from the span containing the word centre
        cx = (wx0+wx1)/2
        style = next((sp for sp, _d in spans
                      if sp["bbox"][0]-2 <= cx <= sp["bbox"][2]+2
                      and sp["bbox"][1]-2 <= cy <= sp["bbox"][3]+2), None)
        key = owner.get((rr, cc), (rr, cc))
        cells.setdefault(key, []).append(
            (wy0, -wx0, fix_arabic(wtext),
             bool(style and "Bold" in style["font"]),
             style["size"] if style else 14,
             _color_hex(style.get("color", 0)) if style else "000000"))
    if len(cells) < 4:
        return None
    return {"bbox": bbox, "xs": xs, "ys": ys, "merges": merges,
            "shade": shade, "cells": cells, "vertical": vertical}

def _pptx_native_table(slide, g, tx, ty, scale, report):
    """Native editable PowerPoint table from the shared grid detection:
    real cells, merges, shading, column widths and row heights. Cell
    text is grouped paragraphs (one per visual line), not one blob."""
    from pptx.util import Emu as PEmu
    from pptx.dml.color import RGBColor as PRGB
    from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
    xs, ys = g["xs"], g["ys"]
    nrows, ncols = len(ys)-1, len(xs)-1
    row_h = [max(ys[r+1]-ys[r], 24) for r in range(nrows)]
    shape = slide.shapes.add_table(
        nrows, ncols,
        PEmu(int(tx(xs[0])*EMU_PT)), PEmu(int(ty(ys[0])*EMU_PT)),
        PEmu(int((xs[-1]-xs[0])*scale*EMU_PT)),
        PEmu(int(sum(row_h)*scale*EMU_PT)))
    shape.name = "جدول"
    table = shape.table
    try:
        table.first_row = False; table.horz_banding = False
    except Exception:
        pass
    for ci in range(ncols):
        table.columns[ci].width = PEmu(int((xs[ci+1]-xs[ci])*scale*EMU_PT))
    for ri in range(nrows):
        table.rows[ri].height = PEmu(int(row_h[ri]*scale*EMU_PT))
    covered = set()
    for r0, c0, r1, c1 in g["merges"]:
        try:
            table.cell(r0, c0).merge(table.cell(r1, c1))
            for rr in range(r0, r1+1):
                for cc in range(c0, c1+1):
                    if (rr, cc) != (r0, c0):
                        covered.add((rr, cc))
        except Exception:
            pass
    for ri in range(nrows):
        for ci in range(ncols):
            if (ri, ci) in covered:
                continue
            cell = table.cell(ri, ci)
            cell.margin_left = cell.margin_right = PEmu(int(3*EMU_PT))
            cell.margin_top = cell.margin_bottom = PEmu(int(1*EMU_PT))
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            tcPr = cell._tc.get_or_add_tcPr()
            for edge in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
                ln = OxmlElement(edge)
                ln.set('w', '9525'); ln.set('cap', 'flat')
                fill_el = OxmlElement('a:solidFill')
                clr = OxmlElement('a:srgbClr'); clr.set('val', 'B8B2A2')
                fill_el.append(clr); ln.append(fill_el)
                tcPr.insert(0, ln)
            fill = g["shade"].get((ri, ci))
            if fill:
                try:
                    cell.fill.solid()
                    cell.fill.fore_color.rgb = PRGB(
                        int(fill[0:2], 16), int(fill[2:4], 16), int(fill[4:6], 16))
                except Exception:
                    pass
            parts = sorted(g["cells"].get((ri, ci), []))
            if not parts:
                continue
            # group cell fragments into visual lines (paragraphs)
            cell_lines = []
            for part in parts:
                if cell_lines and abs(part[0]-cell_lines[-1][0][0]) < 4:
                    cell_lines[-1].append(part)
                else:
                    cell_lines.append([part])
            span_w = xs[ci+1]-xs[ci]
            for r0, c0, r1, c1 in g["merges"]:
                if (r0, c0) == (ri, ci):
                    span_w = xs[c1+1]-xs[c0]
            tf = cell.text_frame; tf.word_wrap = True
            for li, lparts in enumerate(cell_lines):
                txt = " ".join(p[2] for p in lparts).strip()
                if not txt:
                    continue
                report["texts"].append(txt)
                size = _fit_font_size(txt, lparts[0][4], span_w*scale, 0.92)
                p = tf.paragraphs[0] if li == 0 else tf.add_paragraph()
                p.alignment = PP_ALIGN.CENTER
                _pptx_set_run(p.add_run(), txt,
                              size*scale if scale < 1 else size,
                              any(p_[3] for p_ in lparts), False,
                              lparts[0][5] if len(lparts[0]) > 5 else "000000",
                              VERT_FONT if (ri, ci) in g["vertical"] else FONT)
                pPr = p._p.get_or_add_pPr(); pPr.set('rtl', '1')
    report["tables"] += 1
    return shape

def convert_pptx(pdf_bytes, password="", pages="", mode="design"):
    """Native grouped PowerPoint for BOTH modes: slide background +
    native shapes + real photos only + native tables + one grouped
    text frame per visual text block. No full-page picture, no text
    inside a picture, no box-per-span/line (the old design mode did
    exactly that and was rejected)."""
    from pptx import Presentation
    from pptx.util import Emu as PEmu
    from pptx.dml.color import RGBColor as PRGB
    src = _open(pdf_bytes, password); idx = _page_indexes(pages, len(src))
    prs = Presentation()
    W0, H0 = src[idx[0]].rect.width, src[idx[0]].rect.height
    prs.slide_width = PEmu(int(W0*EMU_PT)); prs.slide_height = PEmu(int(H0*EMU_PT))
    blank = prs.slide_layouts[6]
    report = {"pages": len(idx), "spans": 0, "texts": [], "ocr_pages": [],
              "scanned_pages": [], "tables": 0, "images": 0, "pictures": 0,
              "text_boxes": 0, "shapes": 0, "lines": 0, "grouped": True,
              "skipped_images": 0, "skipped_shapes": 0,
              "format": "pptx", "mode": mode, "per_slide": []}
    for i in idx:
        page = src[i]
        spans, is_ocr = _page_spans(page, report)
        report["spans"] += len(spans)
        slide = prs.slides.add_slide(blank)
        scale = min(W0/page.rect.width, H0/page.rect.height)
        ox = (W0 - page.rect.width*scale)/2
        oy = (H0 - page.rect.height*scale)/2
        tx = lambda x: ox + x*scale
        ty = lambda y: oy + y*scale
        # slide background: covering filled shape, else dominant edge
        # colour of a background image / page corner (never the image)
        bg = None
        for dr in page.get_drawings():
            r = dr["rect"]
            if dr.get("fill") and r.get_area() > 0.8*page.rect.width*page.rect.height:
                bg = _rgb_hex(dr["fill"])
        if not bg:
            for img in page.get_image_info(xrefs=True):
                r = pymupdf.Rect(img["bbox"])
                if r.get_area() > 0.5*page.rect.width*page.rect.height:
                    bg, _cov = _dominant_color(page, r)
                    break
        if not bg:
            bg = _sample_color(page, 6, 6)
        if bg and bg.upper() != "FFFFFF":
            try:
                fill = slide.background.fill
                fill.solid()
                fill.fore_color.rgb = PRGB(int(bg[0:2], 16),
                                           int(bg[2:4], 16),
                                           int(bg[4:6], 16))
            except Exception:
                pass
        scanned_fallback = (not is_ocr
                            and len(page.get_text().strip()) < 20)
        grid = None if (is_ocr or scanned_fallback) else \
            (_any_grid(page, spans) or _pptx_cell_grid(page, spans))
        tables = []
        if not grid and not is_ocr and not scanned_fallback:
            try:
                tables = page.find_tables().tables
            except Exception:
                tables = []
        exclude = []
        if grid:
            exclude.append(grid["bbox"])
        exclude += [pymupdf.Rect(t.bbox) for t in tables]
        lines = [] if scanned_fallback else _pptx_lines(
            page, exclude, ocr_spans=spans if is_ocr else None)
        separators = []
        for dr in page.get_drawings():
            r = dr["rect"]
            if r.height < 3 and r.width > 0.35*page.rect.width:
                separators.append((r.x0, (r.y0+r.y1)/2, r.x1))
        groups = _group_lines(lines, separators)
        n_shapes = _pptx_native_shapes(slide, page, tx, ty, scale,
                                       exclude, report, lines)
        pics, panels = _pptx_images(slide, src, page, tx, ty, scale,
                                    lines, exclude, report,
                                    scanned_fallback=scanned_fallback)
        n_tables_before = report["tables"]
        if grid:
            _pptx_native_table(slide, grid, tx, ty, scale, report)
        for t in tables:
            xs = sorted({round(c[0], 1) for row in t.rows for c in row.cells if c} |
                        {round(c[2], 1) for row in t.rows for c in row.cells if c})
            ys = sorted({round(c[1], 1) for row in t.rows for c in row.cells if c} |
                        {round(c[3], 1) for row in t.rows for c in row.cells if c})
            if len(xs) < 2 or len(ys) < 2:
                continue
            g = {"xs": xs, "ys": ys, "merges": [], "shade": {},
                 "cells": {}, "vertical": set()}
            pix = page.get_pixmap(matrix=pymupdf.Matrix(2, 2))
            for ri in range(len(ys)-1):
                for ci in range(len(xs)-1):
                    c = _cell_shade(page, xs[ci], ys[ri], xs[ci+1], ys[ri+1], pix)
                    if c:
                        g["shade"][(ri, ci)] = c
            for s, dirv in spans:
                cx = (s["bbox"][0]+s["bbox"][2])/2
                cy = (s["bbox"][1]+s["bbox"][3])/2
                ci = next((k for k in range(len(xs)-1)
                           if xs[k]-2 <= cx <= xs[k+1]+2), None)
                ri = next((k for k in range(len(ys)-1)
                           if ys[k]-2 <= cy <= ys[k+1]+2), None)
                if ci is None or ri is None:
                    continue
                g["cells"].setdefault((ri, ci), []).append(
                    (s["bbox"][1], -s["bbox"][0], fix_arabic(s["text"]),
                     "Bold" in s["font"], s["size"],
                     _color_hex(s.get("color", 0))))
            _pptx_native_table(slide, g, tx, ty, scale, report)
        for group in groups:
            _pptx_group_box(slide, group, tx, ty, scale, report,
                            page_w=page.rect.width)
        report["text_boxes"] += len(groups)
        report["lines"] += len(lines)
        report["pictures"] += pics
        report["images"] += pics
        report["shapes"] += n_shapes + panels
        report["per_slide"].append({
            "slide": i+1, "text_boxes": len(groups), "lines": len(lines),
            "pictures": pics, "shapes": n_shapes + panels,
            "tables": report["tables"] - n_tables_before})
        try:
            notes = slide.notes_slide.notes_text_frame
            notes.text = "\n".join(l["text"] for l in lines)
        except Exception:
            pass
    out = io.BytesIO(); prs.save(out); return out.getvalue(), report

_AR_DIGITS = str.maketrans("٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹", "01234567890123456789")

def _typed_value(t):
    """Excel typed value: Arabic-Indic/Western numbers, percent, dates.
    Returns (value, number_format). Text stays exact otherwise."""
    s = (t or "").strip()
    if not s:
        return t, None
    norm = s.translate(_AR_DIGITS).replace("٫", ".").replace("٬", ",")
    core = norm.replace(",", "").replace("٪", "%").replace(" ", "")
    try:
        if core.endswith("%"):
            return float(core[:-1])/100, '0.00%'
        if re.fullmatch(r"-?\d+", core):
            return int(core), '#,##0'
        if re.fullmatch(r"-?\d+\.\d+", core):
            return float(core), '#,##0.00'
    except Exception:
        pass
    m = re.fullmatch(r"(\d{1,2})[/-](\d{1,2})[/-](\d{4})", norm)
    if m:
        try:
            import datetime
            return datetime.date(int(m.group(3)), int(m.group(2)),
                                 int(m.group(1))), 'yyyy-mm-dd'
        except Exception:
            pass
    return t, None

def _cell_value(t):
    return _typed_value(t)[0]

def convert_xlsx(pdf_bytes, password="", pages="", mode="editable"):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    from openpyxl.drawing.image import Image as XLImage
    src = _open(pdf_bytes, password); idx = _page_indexes(pages, len(src))
    wb = Workbook(); wb.remove(wb.active)
    report = {"pages": len(idx), "tables": 0, "texts": [], "ocr_pages": [],
              "scanned_pages": [], "images": 0, "format": "xlsx", "cells": 0,
              "mode": mode}
    thin = Border(*[Side(style="thin", color="D8D2C2")]*4)
    for n, i in enumerate(idx):
        page = src[i]
        spans, is_ocr = _page_spans(page, report)
        ws = wb.create_sheet(f"صفحة {i+1}"[:31])
        ws.sheet_view.rightToLeft = True
        ws.sheet_properties.tabColor = "217346"
        ws.page_setup.orientation = "landscape" if page.rect.width > page.rect.height else "portrait"
        ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.print_options.horizontalCentered = True
        grid = None if is_ocr else _any_grid(page, spans)
        tables = []
        if not grid and not is_ocr:
            try:
                tables = page.find_tables().tables
            except Exception:
                tables = []
        exclude = []
        if grid:
            exclude.append(grid["bbox"])
        exclude += [pymupdf.Rect(t.bbox) for t in tables]
        outside = _outside_lines(page, spans, exclude)
        # titles above the table keep their rows; notes below follow it
        table_top = min([r.y0 for r in exclude], default=10**9)
        table_bottom = max([r.y1 for r in exclude], default=-1)
        above = [l for l in outside if l["bbox"][1] < table_top]
        below = [l for l in outside if l["bbox"][1] >= table_bottom] if exclude else []
        ncols_hint = (len(grid["xs"])-1) if grid else (
            max([t.col_count for t in tables], default=1))
        row = 1
        def write_outside(lines, row):
            for line in lines:
                report["texts"].append(line["text"]); report["cells"] += 1
                cell = ws.cell(row=row, column=1); cell.value = line["text"]
                cell.font = Font(name=FONT,
                                 size=min(max(line["size"], 11), 22),
                                 bold=line["bold"] or line["size"] >= 15,
                                 italic=line["italic"], color=line["color"])
                cell.alignment = Alignment(horizontal="right",
                                           vertical="center", wrap_text=True)
                if ncols_hint > 1:
                    try:
                        ws.merge_cells(start_row=row, start_column=1,
                                       end_row=row, end_column=ncols_hint)
                    except Exception:
                        pass
                ws.row_dimensions[row].height = max(line["size"]*1.6, 22)
                row += 1
            return row
        if exclude:
            row = write_outside(above, row)
        header_row = row
        if grid:
            report["tables"] += 1
            xs, ys = grid["xs"], grid["ys"]
            for c in range(len(xs)-1):
                ws.column_dimensions[get_column_letter(c+1)].width = max((xs[c+1]-xs[c])/7, 6)
            for r in range(len(ys)-1):
                ws.row_dimensions[row+r].height = max((ys[r+1]-ys[r])*0.9, 18)
            for (r, c), fill in grid["shade"].items():
                cell = ws.cell(row=row+r, column=c+1)
                if fill and fill.upper() != "FFFFFF":
                    cell.fill = PatternFill("solid", fgColor=fill)
                cell.border = thin
                cell.alignment = Alignment(horizontal="center",
                                           vertical="center", wrap_text=True)
            for r0, c0, r1, c1 in grid["merges"]:
                if (r1, c1) != (r0, c0):
                    try:
                        ws.merge_cells(start_row=row+r0, start_column=c0+1,
                                       end_row=row+r1, end_column=c1+1)
                    except Exception:
                        pass
            for (r, c), parts in grid["cells"].items():
                parts.sort()
                txt = " ".join(p[2] for p in parts).strip()
                if not txt:
                    continue
                report["texts"].append(txt); report["cells"] += 1
                cell = ws.cell(row=row+r, column=c+1)
                cell.value, fmt = _typed_value(txt)
                if fmt:
                    cell.number_format = fmt
                cell.font = Font(
                    name=VERT_FONT if (r, c) in grid["vertical"] else FONT,
                    size=min(max(parts[0][4]*0.8, 11), 20),
                    bold=any(p[3] for p in parts),
                    color=parts[0][5] if len(parts[0]) > 5 else "000000")
                cell.alignment = Alignment(
                    horizontal="center", vertical="center", wrap_text=True,
                    text_rotation=255 if (r, c) in grid["vertical"] else 0)
                cell.border = thin
            last = row + len(ys) - 2
            ws.freeze_panes = ws.cell(row=header_row+1, column=1).coordinate
            ws.auto_filter.ref = (f"A{header_row}:"
                                  f"{get_column_letter(len(xs)-1)}{last}")
            ws.print_title_rows = f"{header_row}:{header_row}"
            ws.print_area = f"A1:{get_column_letter(len(xs)-1)}{max(last, row)}"
            row = last + 2
        elif tables:
            pix = page.get_pixmap(matrix=pymupdf.Matrix(2, 2))
            for t in tables:
                report["tables"] += 1
                celltxt = {}
                for ri, trow in enumerate(t.rows):
                    for ci, bbox in enumerate(trow.cells):
                        if not bbox:
                            continue
                        parts = []
                        for sp, _d in spans:
                            cx = (sp["bbox"][0]+sp["bbox"][2])/2
                            cy = (sp["bbox"][1]+sp["bbox"][3])/2
                            if bbox[0]-2 <= cx <= bbox[2]+2 and bbox[1]-2 <= cy <= bbox[3]+2:
                                parts.append((sp["bbox"][1], -sp["bbox"][0],
                                              fix_arabic(sp["text"]),
                                              "Bold" in sp["font"], sp["size"],
                                              _color_hex(sp.get("color", 0))))
                        parts.sort(); celltxt[(ri, ci)] = parts
                for ci in range(t.col_count):
                    cells_ci = [t.rows[r].cells[ci] for r in range(t.row_count)
                                if t.rows[r].cells[ci]]
                    w = max([c[2]-c[0] for c in cells_ci], default=84)
                    ws.column_dimensions[get_column_letter(ci+1)].width = max(w/7, 12)
                for ri in range(t.row_count):
                    for ci in range(t.col_count):
                        parts = celltxt.get((ri, ci), [])
                        txt = " ".join(x[2] for x in parts).strip()
                        if txt:
                            report["texts"].append(txt); report["cells"] += 1
                        cell = ws.cell(row=row+ri, column=ci+1)
                        cell.value, fmt = _typed_value(txt)
                        if fmt:
                            cell.number_format = fmt
                        cell.border = thin
                        cell.font = Font(
                            name=FONT, size=12,
                            bold=(ri == 0 or any(x[3] for x in parts)),
                            color=parts[0][5] if parts else "000000")
                        cell.alignment = Alignment(horizontal="center",
                                                   vertical="center",
                                                   wrap_text=True)
                        bbox = t.rows[ri].cells[ci]
                        if bbox:
                            shade = _cell_shade(
                                page, bbox[0], bbox[1], bbox[2], bbox[3], pix)
                            if shade and shade.upper() != "FFFFFF":
                                cell.fill = PatternFill("solid", fgColor=shade)
                    ws.row_dimensions[row+ri].height = 26
                last = row + t.row_count - 1
                ws.freeze_panes = ws.cell(row=row+1, column=1).coordinate
                ws.auto_filter.ref = (f"A{row}:"
                                      f"{get_column_letter(t.col_count)}{last}")
                ws.print_title_rows = f"{row}:{row}"
                row = last + 2
        else:
            # no table: full reading-order lines, styled, one wide column
            ws.column_dimensions["A"].width = 110
            row = write_outside(outside, row)
            report.setdefault("warnings", []).append(
                f"صفحة {i+1}: لا جدول مكتشف، حُفظ النص سطرًا سطرًا")
            row += 1
        if exclude and below:
            row = write_outside(below, row)
        # real images anchored near their page position
        for img in page.get_image_info(xrefs=True):
            r = pymupdf.Rect(img["bbox"])
            if r.width < 40 or r.height < 40 or not img.get("xref"):
                continue
            if r.get_area() > 0.5*page.rect.width*page.rect.height:
                continue
            try:
                pix = pymupdf.Pixmap(src, img["xref"])
                if pix.n > 4:
                    pix = pymupdf.Pixmap(pymupdf.csRGB, pix)
                xl = XLImage(io.BytesIO(pix.tobytes("png")))
                xl.width = int(min(r.width, 420)); xl.height = int(
                    xl.width * r.height / max(r.width, 1))
                col = 1
                if grid:
                    col = next((k+1 for k in range(len(grid["xs"])-1)
                                if grid["xs"][k] <= r.x0 <= grid["xs"][k+1]), 1)
                ws.add_image(xl, f"{get_column_letter(col)}{row}")
                ws.row_dimensions[row].height = max(xl.height*0.75, 30)
                report["images"] += 1
                row += 1
            except Exception:
                pass
        if mode == "design":
            # design twin: full page as a reference sheet, like Word design
            ds = wb.create_sheet(f"تصميم {i+1}"[:31])
            ds.sheet_view.rightToLeft = True
            ds.sheet_properties.tabColor = "B7791F"
            png = page.get_pixmap(matrix=pymupdf.Matrix(1.6, 1.6)).tobytes("png")
            xl = XLImage(io.BytesIO(png))
            xl.width = int(min(page.rect.width*1.4, 1100))
            xl.height = int(xl.width*page.rect.height/page.rect.width)
            ds.add_image(xl, "A1")
            ds.column_dimensions["A"].width = 160
    out = io.BytesIO(); wb.save(out); return out.getvalue(), report

def convert_format(pdf_bytes, fmt="word", mode="design", password="", pages=""):
    fmt = (fmt or "word").lower()
    if fmt in ("word", "docx"):
        data, report = convert(pdf_bytes, mode, password=password, pages=pages)
        report["format"] = "word"; return data, report, "docx"
    info = analyze(pdf_bytes, password, pages)
    if fmt in ("powerpoint", "pptx"):
        data, report = convert_pptx(pdf_bytes, password=password,
                                    pages=pages, mode=mode)
        ext = "pptx"
    elif fmt in ("excel", "xlsx"):
        data, report = convert_xlsx(pdf_bytes, password=password,
                                    pages=pages, mode=mode)
        ext = "xlsx"
    else:
        raise ValueError("صيغة غير مدعومة")
    report.update(info)
    report.setdefault("warnings", [])
    if report.get("ocr_pages"):
        report["warnings"].append(
            "صفحات قُرئت بـOCR (راجع الأرقام والأسماء): " +
            "، ".join(map(str, report["ocr_pages"])))
    if report.get("scanned_pages"):
        report["warnings"].append(
            "صفحات ممسوحة بلا OCR: " +
            "، ".join(map(str, report["scanned_pages"])))
    # reopen proof
    if ext == "pptx":
        from pptx import Presentation; Presentation(io.BytesIO(data))
    else:
        from openpyxl import load_workbook; load_workbook(io.BytesIO(data))
    return data, report, ext
