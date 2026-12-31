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

def _rect_grid(page):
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
    for s, dirv in _spans(page):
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
        grid = None if tables else _rect_grid(page)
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

# ---------- PowerPoint / Excel (format-accurate outputs) ----------
def convert_pptx(pdf_bytes, password="", pages=""):
    from pptx import Presentation
    from pptx.util import Emu as PEmu, Pt as PPt
    from pptx.dml.color import RGBColor as PRGB
    from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
    src=_open(pdf_bytes,password); idx=_page_indexes(pages,len(src))
    prs=Presentation(); prs.slide_width=PEmu(int(src[idx[0]].rect.width*EMU_PT)); prs.slide_height=PEmu(int(src[idx[0]].rect.height*EMU_PT))
    blank=prs.slide_layouts[6]; report={"pages":len(idx),"spans":0,"texts":[],"ocr_pages":[],"scanned_pages":[],"tables":0,"images":0,"format":"pptx"}
    for i in idx:
        page=src[i]; spans,_=_page_spans(page,report); report["spans"]+=len(spans)
        slide=prs.slides.add_slide(blank)
        slide.shapes.add_picture(io.BytesIO(_text_free_png(page,spans)),0,0,width=prs.slide_width,height=prs.slide_height)
        for s,dirv in spans:
            t=fix_arabic(s["text"]); report["texts"].append(t)
            x0,y0,x1,y1=s["bbox"]; w=max(x1-x0,20); h=max(y1-y0,12)
            # widen box around centre so Arabic never clips/wraps
            w=max(w,_est_width(t,s["size"])*1.25+10); x=(x0+x1)/2-w/2
            tb=slide.shapes.add_textbox(PEmu(int(x*EMU_PT)),PEmu(int(y0*EMU_PT)),PEmu(int(w*EMU_PT)),PEmu(int((h+8)*EMU_PT)))
            tf=tb.text_frame; tf.word_wrap=False; tf.margin_left=tf.margin_right=tf.margin_top=tf.margin_bottom=0
            tf.vertical_anchor=MSO_ANCHOR.MIDDLE
            p=tf.paragraphs[0]; p.alignment=PP_ALIGN.CENTER
            run=p.add_run(); run.text=t; f=run.font; f.size=PPt(max(s["size"]*0.92,8)); f.bold="Bold" in s["font"]; f.name=FONT
            c=_color_hex(s.get("color",0)); f.color.rgb=PRGB(int(c[0:2],16),int(c[2:4],16),int(c[4:6],16))
            # RTL paragraph + complex-script font
            pPr=p._pPr if p._pPr is not None else p.get_or_add_pPr(); pPr.set('rtl','1')
            rPr=run._r.get_or_add_rPr()
            for tag in ('a:latin','a:cs'):
                el=rPr.find(qn(tag))
                if el is None:
                    el=OxmlElement(tag); rPr.append(el)
                el.set('typeface',FONT)
            if abs(dirv[1])>0.5: tb.rotation=270
    out=io.BytesIO(); prs.save(out); return out.getvalue(),report

def _cell_value(t):
    s=(t or "").strip().replace(",","").replace("٪","%")
    try:
        if s.endswith("%"): return float(s[:-1])/100
        return int(s) if re.fullmatch(r"-?\d+",s) else float(s)
    except Exception: return t

def convert_xlsx(pdf_bytes, password="", pages=""):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    src=_open(pdf_bytes,password); idx=_page_indexes(pages,len(src))
    wb=Workbook(); wb.remove(wb.active)
    report={"pages":len(idx),"tables":0,"texts":[],"ocr_pages":[],"scanned_pages":[],"images":0,"format":"xlsx","cells":0}
    thin=Border(*[Side(style="thin",color="D8D2C2")]*4)
    for n,i in enumerate(idx):
        page=src[i]; ws=wb.create_sheet(f"صفحة {i+1}"[:31]); ws.sheet_view.rightToLeft=True
        grid=_rect_grid(page)
        tables=[]
        try: tables=page.find_tables().tables
        except Exception: pass
        if grid:
            report["tables"]+=1; xs,ys=grid["xs"],grid["ys"]
            for c in range(len(xs)-1): ws.column_dimensions[get_column_letter(c+1)].width=max((xs[c+1]-xs[c])/7,6)
            for r in range(len(ys)-1): ws.row_dimensions[r+1].height=max((ys[r+1]-ys[r])*0.9,18)
            for (r,c),fill in grid["shade"].items():
                cell=ws.cell(row=r+1,column=c+1)
                if fill and fill.upper()!="FFFFFF": cell.fill=PatternFill("solid",fgColor=fill)
                cell.border=thin; cell.alignment=Alignment(horizontal="center",vertical="center",wrap_text=True)
            for r0,c0,r1,c1 in grid["merges"]:
                if (r1,c1)!=(r0,c0):
                    try: ws.merge_cells(start_row=r0+1,start_column=c0+1,end_row=r1+1,end_column=c1+1)
                    except Exception: pass
            for (r,c),parts in grid["cells"].items():
                parts.sort(); txt=" ".join(p[2] for p in parts).strip()
                if not txt: continue
                report["texts"].append(txt); report["cells"]+=1
                cell=ws.cell(row=r+1,column=c+1); cell.value=_cell_value(txt)
                if isinstance(cell.value,float) and txt.strip().endswith(("٪","%")): cell.number_format='0.00%'
                cell.font=Font(name=FONT,size=min(max(parts[0][4]*0.8,11),20),bold=any(p[3] for p in parts),color=parts[0][5] if len(parts[0])>5 else "000000")
                cell.alignment=Alignment(horizontal="center",vertical="center",wrap_text=True); cell.border=thin
            ws.freeze_panes="A2"; ws.sheet_properties.pageSetUpPr.fitToPage=True
            ws.page_setup.orientation="landscape" if page.rect.width>page.rect.height else "portrait"; ws.page_setup.fitToWidth=1; ws.page_setup.fitToHeight=0
            continue
        if tables:
            row0=1; spans_all,_=_page_spans(page,report)
            for t in tables:
                report["tables"]+=1
                # geometry + real spans (extract() reverses Arabic glyphs)
                celltxt={}
                for ri,row in enumerate(t.rows):
                    for ci,bbox in enumerate(row.cells):
                        if not bbox: continue
                        parts=[]
                        for sp,_d in spans_all:
                            cx=(sp["bbox"][0]+sp["bbox"][2])/2; cy=(sp["bbox"][1]+sp["bbox"][3])/2
                            if bbox[0]-2<=cx<=bbox[2]+2 and bbox[1]-2<=cy<=bbox[3]+2:
                                parts.append((sp["bbox"][1],-sp["bbox"][0],fix_arabic(sp["text"]),"Bold" in sp["font"],sp["size"],_color_hex(sp.get("color",0))))
                        parts.sort(); celltxt[(ri,ci)]=parts
                for ci in range(t.col_count):
                    w=t.rows[0].cells[ci][2]-t.rows[0].cells[ci][0]
                    ws.column_dimensions[get_column_letter(ci+1)].width=max(w/7,12)
                for ri in range(t.row_count):
                    for ci in range(t.col_count):
                        parts=celltxt.get((ri,ci),[]); txt=" ".join(x[2] for x in parts).strip()
                        # Arabic-Indic digits -> numeric value
                        txt_num=txt  # Arabic-Indic digits keep exact displayed form (extraction order is visual)
                        if txt: report["texts"].append(txt); report["cells"]+=1
                        cell=ws.cell(row=row0+ri,column=ci+1); cell.value=_cell_value(txt_num); cell.border=thin
                        cell.font=Font(name=FONT,size=12,bold=(ri==0 or any(x[3] for x in parts)),color="FFFFFF" if ri==0 else (parts[0][5] if parts else "000000"))
                        cell.alignment=Alignment(horizontal="center",vertical="center",wrap_text=True)
                        if ri==0: cell.fill=PatternFill("solid",fgColor="155EEF")
                    ws.row_dimensions[row0+ri].height=26
                row0+=t.row_count+2
            ws.freeze_panes="A2"; continue
        # no table: preserve reading order lines in one wide RTL column + note
        spans,_=_page_spans(page,report); ws.column_dimensions["A"].width=110
        lines={}
        for s,_d in spans: lines.setdefault(round(s["bbox"][1]/8),[]).append(s)
        r=1
        for k in sorted(lines):
            txt=fix_arabic(" ".join(s["text"] for s in sorted(lines[k],key=lambda s:-s["bbox"][0])))
            if not txt: continue
            report["texts"].append(txt); report["cells"]+=1
            cell=ws.cell(row=r,column=1); cell.value=txt
            cell.font=Font(name=FONT,size=min(max(max(s["size"] for s in lines[k]),11),20),bold=any("Bold" in s["font"] for s in lines[k]))
            cell.alignment=Alignment(horizontal="right",vertical="center",wrap_text=True); ws.row_dimensions[r].height=26; r+=1
        report.setdefault("warnings",[]).append(f"صفحة {i+1}: لا جدول مكتشف، حُفظ النص سطرًا سطرًا")
    out=io.BytesIO(); wb.save(out); return out.getvalue(),report

def convert_format(pdf_bytes, fmt="word", mode="design", password="", pages=""):
    fmt=(fmt or "word").lower()
    if fmt in ("word","docx"):
        data,report=convert(pdf_bytes,mode,password=password,pages=pages); report["format"]="word"; return data,report,"docx"
    info=analyze(pdf_bytes,password,pages)
    fn=convert_pptx if fmt in ("powerpoint","pptx") else convert_xlsx if fmt in ("excel","xlsx") else None
    if fn is None: raise ValueError("صيغة غير مدعومة")
    data,report=fn(pdf_bytes,password=password,pages=pages); report.update(info)
    report.setdefault("warnings",[])
    if report.get("ocr_pages"): report["warnings"].append("صفحات قُرئت بـOCR (راجع الأرقام والأسماء): "+"، ".join(map(str,report["ocr_pages"])))
    # reopen proof
    if fmt in ("powerpoint","pptx"):
        from pptx import Presentation; Presentation(io.BytesIO(data)); return data,report,"pptx"
    from openpyxl import load_workbook; load_workbook(io.BytesIO(data)); return data,report,"xlsx"
