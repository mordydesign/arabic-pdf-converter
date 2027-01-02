#!/usr/bin/env python3
"""Arabic PDF -> DOCX engine (generalized).

Modes (both native flowing Word, no page image, no text boxes):
  design   - grouped paragraphs + native tables, design colours/panels/
             page tint kept.
  editable - same grouped paragraphs + native tables, clean white page.
Arabic reading order is rebuilt from glyph geometry (extraction order
scrambles words and reverses Arabic-Indic digits); lam-alef repaired.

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
           .replace("اآل", "الآ"))
    # اال -> الا, but never inside a correct الال word (الالتزام): the
    # repair must be idempotent, it runs on runs and again on the line
    t = re.sub(r"(?<!ل)اال", "الا", t)
    t = (t.replace("\ufefb", "لا").replace("\ufef7", "لأ")
           .replace("\ufef9", "لإ").replace("\ufef5", "لآ")
           .replace("\ufefc", "لا").replace("\ufef8", "لأ")
           .replace("\ufefa", "لإ").replace("\ufef6", "لآ"))
    # LibreOffice PDFs reverse the ligature glyph order: لا->ال، لأ->أل، إلا->إال
    t = t.replace("إال", "إلا")
    t = re.sub(r"(?<![\w])ال(?=[\s،.؛:!?؟]|$)", "لا", t)
    t = re.sub(r"(?<![\w])أل(?=[\s،.؛:!?؟]|$)", "لأ", t)
    t = re.sub(r"(?<![\w])إل(?=[\s،.؛:!?؟]|$)", "لإ", t)
    t = re.sub(r"(?<!\w)لال(?=[^ا\s])", "للا", t)  # لالختبار -> للاختبار, not الالتزام
    # geometry-reconstructed order (chars sorted right-to-left) turns
    # الألف/الأول/الإسلام into أاللف/أالول/إالسالم-style forms:
    t = t.replace("أال", "الأ").replace("آال", "الآ")
    t = re.sub(r"إال(?=[^\s،.؛:!?؟])", "الإ", t)  # إالسالم -> الإسلام
    t = re.sub(r"(?<![\w])ألن(?=[\s،.؛:!?؟]|$)", "لأن", t)
    t = re.sub(r"(\w)\s+ا(?=[\s،.؛:!?؟]|$)", r"\1ا", t)  # قادر ا -> قادرا
    t = t.replace("اإل", "إلا")  # إلا rebuilt from glyph geometry
    # tanwin cluster splits the word: قاد را / إتقا نا / ج دا / تا مًا
    t = re.sub(r"(\w)\s+(دا|رًا|مًا)(?=[\s،.؛:!?؟]|$)", r"\1\2", t)
    t = re.sub(r"(\w{3,})\s+(را|نا)(?=[\s،.؛:!?؟]|$)", r"\1\2", t)
    t = re.sub(r"(?<![\w])[وف]\s+(?=ال|الأ|الإ|الآ)", lambda m: m.group(0).strip(), t)
    t = re.sub(r"\.\s*([٠-٩]+)(?=\s|$)", r"\1.", t)  # صفحة .١٢ -> صفحة ١٢.
    t = re.sub(r"(\w)\s+ً(را|دا|ما|نا)(?=[\s،.؛:!?؟]|$)", r"\1\2", t)
    t = re.sub(r"ا:\s*ل(?=\s)", ": لا", t)  # مهم:ا ل -> مهم: لا
    m = re.match(r"^\)\s*(.+?)\s*\(\s*(.+)$", t.strip())
    if m:
        t = f"{m.group(1)} ({m.group(2)})"
    # common extraction noise: space before punctuation, doubled spaces
    # LibreOffice visual-order لا inside words: المالحظة/ثالث مرات/بال اجتهاد
    t = t.replace("المالحظة", "الملاحظة").replace("مالحظة", "ملاحظة")
    t = re.sub(r"ثالث(?=\s+مرات)", "ثلاث", t)
    t = re.sub(r"(?<!\w)بال(?=\s+\w)", "بلا", t)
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
        tp = page.get_textpage_ocr(language="ara+eng", dpi=max(120,min(300,int(2400/max(page.rect.width,1)*72))), tessdata=td)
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

def _image_coverage(page):
    area=page.rect.width*page.rect.height or 1
    return max([pymupdf.Rect(i["bbox"]).get_area()/area for i in page.get_image_info(xrefs=True)] or [0])

def _is_flattened(page):
    """Flattened slide PDF (PowerPoint export): one full-page raster
    carries the whole design, native text sits on top, and panel/photo
    images repeat inside it. Re-adding those images/shapes duplicates
    everything (System_Unit.pdf, 2027-01-02)."""
    area=page.rect.width*page.rect.height or 1
    return any(pymupdf.Rect(i["bbox"]).get_area()>0.9*area
               for i in page.get_image_info(xrefs=True))

def _ocr_text_color(page,bbox):
    """Glyph colour = cluster farthest from dominant background in OCR box."""
    try:
        from collections import Counter
        r=pymupdf.Rect(bbox)&page.rect
        pix=page.get_pixmap(matrix=pymupdf.Matrix(1,1),clip=r)
        counts=Counter()
        for y in range(0,pix.height,2):
            for x in range(0,pix.width,2):
                px=pix.pixel(x,y)[:3]; counts[tuple(v//32*32 for v in px)]+=1
        if not counts: return 0
        bg=counts.most_common(1)[0][0]
        cand=[c for c,n in counts.items() if n>=max(3,sum(counts.values())*.01)]
        best=max(cand,key=lambda c:sum((a-b)**2 for a,b in zip(c,bg)))
        if sum((a-b)**2 for a,b in zip(best,bg))<2500: return 0
        return (best[0]<<16)|(best[1]<<8)|best[2]
    except Exception: return 0

def _page_spans(page, report=None):
    """Native spans + OCR for text baked into designed images.
    Old rule OCR'd only <20 native chars, so a designed slide image with
    a tiny native footer lost ALL baked text in PPTX/DOCX (or kept it
    only as a picture). Large image + sparse native text now OCRs and
    merges, deduped against native spans."""
    spans = _spans(page)
    chars = sum(len(s["text"].strip()) for s, _ in spans)
    designed = _image_coverage(page) > 0.40 and chars < 400 and not (_is_flattened(page) and chars >= 20)
    if chars < 20 or designed:
        ocr = _ocr_spans(page)
        if ocr:
            native_rects=[pymupdf.Rect(s["bbox"]) for s,_ in spans]
            added=[]
            for s,dirv in ocr:
                if s.get("font") != "GlyphLessFont":
                    continue  # OCR copy of native text
                r=pymupdf.Rect(s["bbox"]); cx,cy=(r.x0+r.x1)/2,(r.y0+r.y1)/2
                if any(n.x0-3<=cx<=n.x1+3 and n.y0-3<=cy<=n.y1+3 for n in native_rects):
                    continue
                s=dict(s); s["color"]=_ocr_text_color(page,s["bbox"]); s["ocr"]=True
                added.append((s,dirv))
            if added or chars < 20:
                if report is not None:
                    report.setdefault("ocr_pages", []).append(page.number + 1)
                    report["ocr_spans_added"]=report.get("ocr_spans_added",0)+len(added)
                return spans+added, True
        if chars < 20 and report is not None:
            report.setdefault("scanned_pages", []).append(page.number + 1)
    return spans, False

def _text_free_clip(page, rect, spans, zoom=2.0):
    """Render a region with native+OCR text removed: designed background
    stays a picture, its words become native editable text above it —
    never duplicated as baked text inside the picture."""
    doc=pymupdf.open(); doc.insert_pdf(page.parent,from_page=page.number,to_page=page.number)
    p=doc[0]
    pix=page.get_pixmap(matrix=pymupdf.Matrix(1,1))
    for s,_ in spans:
        r=pymupdf.Rect(s["bbox"])
        r=pymupdf.Rect(r.x0-2,r.y0-r.height*0.22,r.x1+2,r.y1+r.height*0.12)
        if r.intersects(rect):
            # fill with local background, not white bars over dark design
            from collections import Counter
            cols=Counter()
            for fx in [i/12 for i in range(13)]:
                for px,py in [(r.x0+fx*r.width,r.y0-4),(r.x0+fx*r.width,r.y1+4)]:
                    if 0<=px<pix.width and 0<=py<pix.height: cols[tuple(v//16*16 for v in pix.pixel(int(px),int(py))[:3])]+=1
            for fy in [i/6 for i in range(7)]:
                for px,py in [(r.x0-4,r.y0+fy*r.height),(r.x1+4,r.y0+fy*r.height)]:
                    if 0<=px<pix.width and 0<=py<pix.height: cols[tuple(v//16*16 for v in pix.pixel(int(px),int(py))[:3])]+=1
            fill=tuple(v/255 for v in cols.most_common(1)[0][0]) if cols else (1,1,1)
            p.add_redact_annot(r,fill=fill)
    try:
        p.apply_redactions(images=pymupdf.PDF_REDACT_IMAGE_PIXELS,
            graphics=pymupdf.PDF_REDACT_LINE_ART_NONE,
            text=pymupdf.PDF_REDACT_TEXT_REMOVE)
    except Exception:
        p.apply_redactions(images=pymupdf.PDF_REDACT_IMAGE_NONE,
            graphics=pymupdf.PDF_REDACT_LINE_ART_NONE,
            text=pymupdf.PDF_REDACT_TEXT_REMOVE)
    return p.get_pixmap(matrix=pymupdf.Matrix(zoom,zoom),clip=rect&p.rect).tobytes("png")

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

# ---------- DOCX: native flowing document (both modes) ----------
# Old design mode = text-free page image + one anchored text box per span
# (tables were only lines in the picture). Old editable mode let a
# page-wide filled-rectangle "grid" swallow both tables, the panel and
# the headings into one broken table, put the table after all the text,
# and made every visual line its own paragraph. Both modes now build a
# real Word document: grouped flowing paragraphs (one paragraph per
# visual text block / idea), native tables in reading position, real
# images only, coloured panels as shaded paragraphs. Design mode also
# keeps the page background tint; editable mode is clean white.

_PPR_ORDER = ["w:pStyle", "w:keepNext", "w:keepLines", "w:pageBreakBefore",
              "w:framePr", "w:widowControl", "w:numPr", "w:suppressLineNumbers",
              "w:pBdr", "w:shd", "w:tabs", "w:suppressAutoHyphens",
              "w:kinsoku", "w:wordWrap", "w:overflowPunct", "w:topLinePunct",
              "w:autoSpaceDE", "w:autoSpaceDN", "w:bidi", "w:adjustRightInd",
              "w:snapToGrid", "w:spacing", "w:ind", "w:contextualSpacing",
              "w:mirrorIndents", "w:suppressOverlap", "w:jc",
              "w:textDirection", "w:textAlignment", "w:textboxTightWrap",
              "w:outlineLvl", "w:divId", "w:cnfStyle", "w:rPr", "w:sectPr"]
_TBLPR_ORDER = ["w:tblStyle", "w:tblpPr", "w:tblOverlap", "w:bidiVisual",
                "w:tblStyleRowBandSize", "w:tblStyleColBandSize", "w:tblW",
                "w:jc", "w:tblCellSpacing", "w:tblInd", "w:tblBorders",
                "w:shd", "w:tblLayout", "w:tblCellMar", "w:tblLook"]
_TCPR_ORDER = ["w:cnfStyle", "w:tcW", "w:gridSpan", "w:hMerge", "w:vMerge",
               "w:tcBorders", "w:shd", "w:noWrap", "w:tcMar",
               "w:textDirection", "w:vAlign", "w:hideMark"]

def _insert_ordered(parent, el, order):
    tag = el.tag.split("}")[-1]
    idx = order.index("w:" + tag) if "w:" + tag in order else len(order)
    for child in parent:
        ctag = "w:" + child.tag.split("}")[-1]
        if ctag in order and order.index(ctag) > idx:
            child.addprevious(el)
            return el
    parent.append(el)
    return el

def _docx_chars(page):
    """Every glyph with position + style. Geometry, not extraction order,
    decides reading order — Word/LibreOffice PDFs scramble Arabic word
    order and reverse Arabic-Indic digits in the embedded text."""
    chars = []
    for bi, b in enumerate(page.get_text("rawdict")["blocks"]):
        if b["type"] != 0:
            continue
        for li, l in enumerate(b["lines"]):
            for s in l["spans"]:
                style = _frag_style(s)
                for c in s["chars"]:
                    if c["c"] == "\u00ad":
                        continue
                    chars.append({"c": c["c"], "bbox": tuple(c["bbox"]),
                                  "block": bi, "line_id": (bi, li),
                                  "dir": l["dir"], **style})
    return chars

_LTR_RUN = set("ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz"
               "0123456789٠١٢٣٤٥٦٧٨٩%.,/$€£+-:;@_()[]")

def _line_from_chars(chars, drawings, page_area):
    x0 = min(c["bbox"][0] for c in chars); x1 = max(c["bbox"][2] for c in chars)
    y0 = min(c["bbox"][1] for c in chars); y1 = max(c["bbox"][3] for c in chars)
    raw = "".join(c["c"] for c in chars)
    rtl = _is_arabic(raw)
    ordered = sorted(chars, key=lambda c: -c["bbox"][0] if rtl else c["bbox"][0])
    if rtl:
        # لا ligature: the alef glyph is zero-width at the lam's right
        # edge, so x-order puts it before the lam (المالحظة). It belongs
        # after the lam: move it past the next real glyph.
        moved, i = [], 0
        while i < len(ordered):
            c = ordered[i]
            if c["c"] in "اأإآ" and c["bbox"][2]-c["bbox"][0] < 0.6:
                j = i+1
                while j < len(ordered) and ordered[j]["c"] == " ":
                    j += 1
                prev = next((x["c"] for x in reversed(moved)
                             if x["c"] != " "), "")
                if j < len(ordered) and ordered[j]["c"] == "ل" and prev != "ل":
                    moved.extend(ordered[i+1:j+1]); moved.append(c)
                    i = j+1; continue
            moved.append(c); i += 1
        ordered = moved
    # insert a space where geometry shows a word gap and none was stored
    seq = []
    for i, c in enumerate(ordered):
        if i:
            prev = ordered[i-1]
            gap = (prev["bbox"][0] - c["bbox"][2]) if rtl else \
                  (c["bbox"][0] - prev["bbox"][2])
            if gap > 0.24 * c["size"] and prev["c"] not in " \t" \
                    and prev["bbox"][2]-prev["bbox"][0] >= 0.6 \
                    and c["bbox"][2]-c["bbox"][0] >= 0.6 \
                    and c["c"] not in " \t،.؛:!؟%)]" \
                    and prev["c"] not in "([«":
                seq.append({"c": " ", "bbox": c["bbox"], **{
                    k: c[k] for k in ("size", "bold", "italic", "color")}})
        seq.append(c)
    if rtl:
        # Latin words / numbers / % sit left-to-right inside the RTL line;
        # reading the line right-to-left reversed them — reverse them back
        out, i = [], 0
        while i < len(seq):
            if seq[i]["c"] in _LTR_RUN:
                j = i
                while j < len(seq) and (seq[j]["c"] in _LTR_RUN or
                        (seq[j]["c"] == " " and j + 1 < len(seq)
                         and seq[j+1]["c"] in _LTR_RUN)):
                    j += 1
                out.extend(reversed(seq[i:j])); i = j
            else:
                out.append(seq[i]); i += 1
        seq = out
    runs = []
    for c in seq:
        ch = "•" if c["c"] in "\uf0b7\uf0a7\uf0d8" else c["c"]
        key = (round(c["size"], 1), c["bold"], c["italic"], c["color"])
        if runs and runs[-1]["_key"] == key:
            runs[-1]["text"] += ch
        else:
            runs.append({"text": ch, "size": c["size"], "bold": c["bold"],
                         "italic": c["italic"], "color": c["color"],
                         "_key": key})
    for r in runs:
        fixed = fix_arabic(r["text"])
        if fixed:
            lead = " " if r["text"][:1] == " " else ""
            trail = " " if r["text"][-1:] == " " else ""
            r["text"] = lead + fixed + trail
        del r["_key"]
    text = fix_arabic("".join(r["text"] for r in runs))
    if not text:
        return None
    if len(runs) == 1:
        runs[0]["text"] = text
    # enclosing filled shape (panel / title band) for shading
    cx, cy = (x0+x1)/2, (y0+y1)/2
    shape = fill = stroke = None
    best = None
    for dr in drawings:
        r = dr["rect"]
        if dr.get("fill") and r.x0-2 <= cx <= r.x1+2 and r.y0-2 <= cy <= r.y1+2 \
                and r.width >= (x1-x0)*0.92 and r.height >= 12 \
                and r.get_area() < 0.55*page_area:
            if best is None or r.get_area() < best.get_area():
                best, fill, stroke = r, _rgb_hex(dr["fill"]), \
                    _rgb_hex(dr["color"]) if dr.get("color") else None
    if best is not None:
        shape = tuple(round(v) for v in (best.x0, best.y0, best.x1, best.y1))
    return {"runs": runs, "text": text, "bbox": (x0, y0, x1, y1),
            "size": max(c["size"] for c in chars),
            "bold": any(c["bold"] for c in chars),
            "color": max(chars, key=lambda c: c["size"])["color"],
            "block": chars[0]["block"] if len({c["block"] for c in chars}) == 1 else -2,
            "shape": shape, "shape_fill": fill, "shape_stroke": stroke,
            "vertical": False, "rtl": rtl}

_DRAWINGS_CACHE = {}
def _page_drawings(page):
    key = (id(page.parent), page.number)
    if key not in _DRAWINGS_CACHE:
        if len(_DRAWINGS_CACHE) > 6:
            _DRAWINGS_CACHE.clear()
        _DRAWINGS_CACHE[key] = page.get_drawings()
    return _DRAWINGS_CACHE[key]

def _chars_to_lines(chars, page):
    drawings = _page_drawings(page)
    page_area = page.rect.width * page.rect.height
    horiz = [c for c in chars if abs(c["dir"][1]) <= 0.5]
    vert = [c for c in chars if abs(c["dir"][1]) > 0.5]
    rows = []
    for c in sorted(horiz, key=lambda c: (c["bbox"][1]+c["bbox"][3])/2):
        cy = (c["bbox"][1]+c["bbox"][3])/2
        placed = False
        for row in rows:
            ry0 = min(x["bbox"][1] for x in row)
            ry1 = max(x["bbox"][3] for x in row)
            ov = min(ry1, c["bbox"][3]) - max(ry0, c["bbox"][1])
            if ov > 0.4 * min(ry1-ry0, c["bbox"][3]-c["bbox"][1]):
                row.append(c); placed = True; break
        if not placed:
            rows.append([c])
    lines = []
    for row in rows:
        # split a visual row into columns at large horizontal gaps
        row.sort(key=lambda c: c["bbox"][0])
        segments, cur = [], [row[0]]
        for c in row[1:]:
            gap = c["bbox"][0] - max(x["bbox"][2] for x in cur[-6:])
            if gap > max(30.0, 2.4*c["size"]):
                segments.append(cur); cur = [c]
            else:
                cur.append(c)
        segments.append(cur)
        for seg in segments:
            if any(c["c"].strip() for c in seg):
                line = _line_from_chars(seg, drawings, page_area)
                if line:
                    lines.append(line)
    # vertical text: one line per column, original glyph order
    vcols = {}
    for c in vert:
        vcols.setdefault(round((c["bbox"][0]+c["bbox"][2])/8), []).append(c)
    for col in vcols.values():
        col.sort(key=lambda c: -c["bbox"][1])
        text = fix_arabic("".join(c["c"] for c in col))
        if not text:
            continue
        x0 = min(c["bbox"][0] for c in col); x1 = max(c["bbox"][2] for c in col)
        y0 = min(c["bbox"][1] for c in col); y1 = max(c["bbox"][3] for c in col)
        c0 = col[0]
        lines.append({"runs": [{"text": text, "size": c0["size"],
                                "bold": c0["bold"], "italic": c0["italic"],
                                "color": c0["color"]}],
                      "text": text, "bbox": (x0, y0, x1, y1),
                      "size": c0["size"], "bold": c0["bold"],
                      "color": c0["color"], "block": c0["block"],
                      "shape": None, "shape_fill": None, "shape_stroke": None,
                      "vertical": True, "rtl": _is_arabic(text)})
    return sorted(lines, key=lambda l: (l["bbox"][1], l["bbox"][0]))

def _docx_lines(page, exclude_rects, chars=None):
    chars = _docx_chars(page) if chars is None else chars
    kept = [c for c in chars if not any(
        tr.x0-2 <= (c["bbox"][0]+c["bbox"][2])/2 <= tr.x1+2 and
        tr.y0-2 <= (c["bbox"][1]+c["bbox"][3])/2 <= tr.y1+2
        for tr in exclude_rects)]
    return _chars_to_lines(kept, page)

# ---- table detection: ruled components, filled-cell tiling, h-rules ----
def _segments(page):
    horiz, vert = [], []
    for dr in _page_drawings(page):
        col = _rgb_hex(dr["color"]) if dr.get("color") else \
            (_rgb_hex(dr["fill"]) if dr.get("fill") else "BFBFBF")
        for item in dr.get("items", []):
            if item[0] == "l":
                p1, p2 = item[1], item[2]
                if abs(p1.y-p2.y) < 1.5 and abs(p2.x-p1.x) > 24:
                    horiz.append((min(p1.x, p2.x), max(p1.x, p2.x),
                                  (p1.y+p2.y)/2, col))
                elif abs(p1.x-p2.x) < 1.5 and abs(p2.y-p1.y) > 10:
                    vert.append(((p1.x+p2.x)/2, min(p1.y, p2.y),
                                 max(p1.y, p2.y), col))
            elif item[0] == "re":
                r = item[1]
                if r.width > 24 and r.height < 3:
                    horiz.append((r.x0, r.x1, (r.y0+r.y1)/2, col))
                elif r.height > 10 and r.width < 3:
                    vert.append(((r.x0+r.x1)/2, r.y0, r.y1, col))
    return horiz, vert

def _coverage(intervals, lo, hi):
    total, cur_lo, cur_hi = 0.0, None, None
    for a, b in sorted(intervals):
        a, b = max(a, lo), min(b, hi)
        if b <= a:
            continue
        if cur_lo is None:
            cur_lo, cur_hi = a, b
        elif a <= cur_hi + 2:
            cur_hi = max(cur_hi, b)
        else:
            total += cur_hi - cur_lo; cur_lo, cur_hi = a, b
    if cur_lo is not None:
        total += cur_hi - cur_lo
    return total / max(hi-lo, 1)

def _grid_from_edges(page, chars, xs, ys, horiz, vert, borders="all"):
    nrows, ncols = len(ys)-1, len(xs)-1
    if not (1 <= nrows <= 90 and 2 <= ncols <= 14):
        return None
    if any(ys[i+1]-ys[i] < 9 for i in range(nrows)) or \
            any(xs[i+1]-xs[i] < 20 for i in range(ncols)):
        return None
    def vedge(ci, ri):  # vertical edge xs[ci] present across row ri?
        return _coverage([(v[1], v[2]) for v in vert
                          if abs(v[0]-xs[ci]) < 3.5],
                         ys[ri], ys[ri+1]) > 0.65
    def hedge(ri, ci):
        return _coverage([(h[0], h[1]) for h in horiz
                          if abs(h[2]-ys[ri]) < 3.5],
                         xs[ci], xs[ci+1]) > 0.65
    merges, covered = [], set()
    for ri in range(nrows):
        for ci in range(ncols):
            if (ri, ci) in covered:
                continue
            c1 = ci
            while c1+1 < ncols and borders == "all" and not vedge(c1+1, ri):
                c1 += 1
            r1 = ri
            while r1+1 < nrows and borders == "all" and \
                    all(not hedge(r1+1, cc) for cc in range(ci, c1+1)):
                r1 += 1
            if (r1, c1) != (ri, ci):
                merges.append((ri, ci, r1, c1))
                for rr in range(ri, r1+1):
                    for cc in range(ci, c1+1):
                        if (rr, cc) != (ri, ci):
                            covered.add((rr, cc))
    owner = {}
    for r0, c0, r1, c1 in merges:
        for rr in range(r0, r1+1):
            for cc in range(c0, c1+1):
                owner[(rr, cc)] = (r0, c0)
    bbox_rect = pymupdf.Rect(xs[0], ys[0], xs[-1], ys[-1])
    chars = [c for c in chars
             if bbox_rect.x0-3 <= (c["bbox"][0]+c["bbox"][2])/2 <= bbox_rect.x1+3
             and bbox_rect.y0-3 <= (c["bbox"][1]+c["bbox"][3])/2 <= bbox_rect.y1+3]
    cells, vertical = {}, set()
    for ri in range(nrows):
        for ci in range(ncols):
            if (ri, ci) in covered:
                continue
            r0, c0, r1, c1 = ri, ci, ri, ci
            for m in merges:
                if m[:2] == (ri, ci):
                    r0, c0, r1, c1 = m
            rect = pymupdf.Rect(xs[c0], ys[r0], xs[c1+1], ys[r1+1])
            cell_chars = [c for c in chars
                          if rect.x0-2 <= (c["bbox"][0]+c["bbox"][2])/2 <= rect.x1+2
                          and rect.y0-2 <= (c["bbox"][1]+c["bbox"][3])/2 <= rect.y1+2]
            if any(abs(c["dir"][1]) > 0.5 for c in cell_chars):
                vertical.add((ri, ci))
            lines = _chars_to_lines(cell_chars, page) if cell_chars else []
            if lines:
                cells[(ri, ci)] = lines
    text_cells = len(cells)
    rows_with = len({r for r, _ in cells}); cols_with = len({c for _, c in cells})
    if text_cells < 4 or rows_with < 2 or cols_with < 2:
        return None
    if text_cells < 0.28 * max(nrows*ncols - len(covered), 1):
        return None
    total_chars = sum(len(l["text"]) for ls in cells.values() for l in ls)
    biggest = max((sum(len(l["text"]) for l in ls) for ls in cells.values()),
                  default=0)
    if nrows > 2 and total_chars and biggest > 0.62*total_chars:
        return None  # a panel wearing a grid, not a table
    pix = page.get_pixmap(matrix=pymupdf.Matrix(2, 2))
    shade = {}
    for ri in range(nrows):
        for ci in range(ncols):
            if (ri, ci) in covered:
                continue
            c = _cell_shade(page, xs[ci], ys[ri], xs[ci+1], ys[ri+1], pix)
            if c and not all(int(c[i:i+2], 16) > 242 for i in (0, 2, 4)):
                shade[(ri, ci)] = c
    from collections import Counter
    cols = Counter([h[3] for h in horiz] + [v[3] for v in vert])
    return {"bbox": pymupdf.Rect(xs[0], ys[0], xs[-1], ys[-1]),
            "xs": xs, "ys": ys, "merges": merges, "shade": shade,
            "cells": cells, "vertical": vertical, "borders": borders,
            "border_color": cols.most_common(1)[0][0] if cols else "BFBFBF",
            "kind": "ruled" if borders == "all" else "hrule",
            "score": (xs[-1]-xs[0])*(ys[-1]-ys[0]) *
                     (0.4 + 0.6*text_cells/max(nrows*ncols, 1))}

def _ruled_candidates(page, chars):
    horiz, vert = _segments(page)
    segs = [("h", h) for h in horiz] + [("v", v) for v in vert]
    parent = list(range(len(segs)))
    def find(a):
        while parent[a] != a:
            parent[a] = parent[parent[a]]; a = parent[a]
        return a
    def union(a, b):
        parent[find(a)] = find(b)
    for i, (ki, si) in enumerate(segs):
        for j in range(i+1, len(segs)):
            kj, sj = segs[j]
            if ki == "h" and kj == "v":
                if si[0]-4 <= sj[0] <= si[1]+4 and sj[1]-4 <= si[2] <= sj[2]+4:
                    union(i, j)
            elif ki == "v" and kj == "h":
                if sj[0]-4 <= si[0] <= sj[1]+4 and si[1]-4 <= sj[2] <= si[2]+4:
                    union(i, j)
            elif ki == kj == "h" and abs(si[2]-sj[2]) < 3 and \
                    min(si[1], sj[1]) - max(si[0], sj[0]) > -8:
                union(i, j)
            elif ki == kj == "v" and abs(si[0]-sj[0]) < 3 and \
                    min(si[2], sj[2]) - max(si[1], sj[1]) > -8:
                union(i, j)
    comps = {}
    for i, s in enumerate(segs):
        comps.setdefault(find(i), []).append(s)
    out = []
    for comp in comps.values():
        hs = [s for k, s in comp if k == "h"]
        vs = [s for k, s in comp if k == "v"]
        if len(hs) < 3 or len(vs) < 3:
            continue
        ys = _cluster([h[2] for h in hs], tol=3.0)
        xs = _cluster([v[0] for v in vs], tol=3.0)
        if len(xs) < 3 or len(ys) < 3:
            continue
        x0, x1, y0, y1 = xs[0], xs[-1], ys[0], ys[-1]
        if x1-x0 < 90 or y1-y0 < 34:
            continue
        ys = [y for y in ys if _coverage(
            [(h[0], h[1]) for h in hs if abs(h[2]-y) < 3.5], x0, x1) > 0.45]
        xs = [x for x in xs if _coverage(
            [(v[1], v[2]) for v in vs if abs(v[0]-x) < 3.5], y0, y1) > 0.32]
        if len(xs) < 3 or len(ys) < 3:
            continue
        g = _grid_from_edges(page, chars, sorted(xs), sorted(ys), hs, vs)
        if g:
            out.append(g)
    return out

def _rect_candidates(page, chars):
    page_area = page.rect.width * page.rect.height
    rects = []
    for dr in _page_drawings(page):
        r = dr["rect"]
        if dr.get("fill") and r.width >= 28 and r.height >= 12 \
                and r.get_area() < 0.35*page_area \
                and any(it[0] == "re" for it in dr.get("items", [])):
            rects.append(r)
    rects = [r for r in rects if not any(
        o is not r and o.x0 <= r.x0+1 and o.y0 <= r.y0+1 and
        o.x1 >= r.x1-1 and o.y1 >= r.y1-1 and o.get_area() > r.get_area()*1.05
        for o in rects)]
    parent = list(range(len(rects)))
    def find(a):
        while parent[a] != a:
            parent[a] = parent[parent[a]]; a = parent[a]
        return a
    for i, r in enumerate(rects):
        for j in range(i+1, len(rects)):
            o = rects[j]
            near_x = min(abs(r.x0-o.x0), abs(r.x1-o.x1), abs(r.x0-o.x1),
                         abs(r.x1-o.x0)) <= 7
            near_y = min(abs(r.y0-o.y0), abs(r.y1-o.y1), abs(r.y0-o.y1),
                         abs(r.y1-o.y0)) <= 7
            overlap_x = min(r.x1, o.x1) - max(r.x0, o.x0) > 8
            overlap_y = min(r.y1, o.y1) - max(r.y0, o.y0) > 8
            if (near_x and overlap_y) or (near_y and overlap_x):
                parent[find(i)] = find(j)
    comps = {}
    for i, r in enumerate(rects):
        comps.setdefault(find(i), []).append(r)
    out = []
    for comp in comps.values():
        if len(comp) < 6:
            continue
        xs = _cluster([v for r in comp for v in (r.x0, r.x1)], tol=6.0)
        ys = _cluster([v for r in comp for v in (r.y0, r.y1)], tol=6.0)
        if len(xs) < 3 or len(ys) < 4:  # >=3 rows: a coloured header alone
            continue                     # must not become a fake table
        # synthetic edges so merge detection sees the tiling
        horiz, vert = [], []
        for r in comp:
            horiz += [(r.x0, r.x1, r.y0, "BFBFBF"), (r.x0, r.x1, r.y1, "BFBFBF")]
            vert += [(r.x0, r.y0, r.y1, "BFBFBF"), (r.x1, r.y0, r.y1, "BFBFBF")]
        g = _grid_from_edges(page, chars, sorted(xs), sorted(ys), horiz, vert)
        if g:
            g["score"] *= 0.8; g["kind"] = "rect"
            out.append(g)
    return out

def _hrule_candidates(page, chars):
    """Booktabs-style table: horizontal rules only, columns from gutters."""
    horiz, _vert = _segments(page)
    rules = []
    for y in _cluster([h[2] for h in horiz], tol=3.0):
        segs = [h for h in horiz if abs(h[2]-y) < 3.5]
        x0 = min(h[0] for h in segs); x1 = max(h[1] for h in segs)
        if x1-x0 > 0.45*page.rect.width and \
                _coverage([(h[0], h[1]) for h in segs], x0, x1) > 0.8:
            rules.append((y, x0, x1))
    if len(rules) < 3:
        return []
    rules.sort()
    out = []
    _h, vert_segs = _segments(page)
    for a in range(len(rules)):
        for b in range(a+2, min(a+5, len(rules))):  # booktabs: 3-5 rules
            y0, y1 = rules[a][0], rules[b][0]
            x0 = max(rules[a][1], rules[b][1]); x1 = min(rules[a][2], rules[b][2])
            if y1-y0 < 40 or x1-x0 < 0.4*page.rect.width:
                continue
            if any(x0+6 < v[0] < x1-6 and v[1] < y1-8 and v[2] > y0+8
                   and min(v[2], y1)-max(v[1], y0) > 0.5*(y1-y0)
                   for v in vert_segs):
                continue  # vertical rules inside: it is a ruled table
            inside = [c for c in chars if x0-2 <= (c["bbox"][0]+c["bbox"][2])/2 <= x1+2
                      and y0 < (c["bbox"][1]+c["bbox"][3])/2 < y1]
            lines = _chars_to_lines(inside, page)
            if len(lines) < 3:
                continue
            # gutters: x bands no glyph crosses, inside the table extent
            occupied = [(c["bbox"][0], c["bbox"][2]) for c in inside
                        if c["c"].strip()]
            gutters, cur = [], x0
            for lo, hi in sorted(occupied):
                if lo - cur >= 16 and cur > x0+24 and lo < x1-24:
                    gutters.append((cur+lo)/2)
                cur = max(cur, hi)
            xs = [x0] + _cluster(gutters, tol=10.0) + [x1]
            if len(xs) < 3 or len(xs) > 8:
                continue
            row_ys = [y0]
            text_rows = _cluster([(l["bbox"][1]+l["bbox"][3])/2 for l in lines],
                                 tol=6.0)
            for i in range(len(text_rows)-1):
                row_ys.append((text_rows[i]+text_rows[i+1])/2)
            row_ys.append(y1)
            if len(row_ys) < 3:
                continue
            hs = [(x0, x1, r[0], "BFBFBF") for r in rules[a:b+1]]
            g = _grid_from_edges(page, chars, xs, sorted(row_ys), hs, [],
                                 borders="h")
            if g:
                g["score"] *= 0.35
                out.append(g)
    return out

def _docx_tables(page, chars):
    cands = _ruled_candidates(page, chars) + _rect_candidates(page, chars) \
        + _hrule_candidates(page, chars)
    if not cands and str(getattr(pymupdf, "__version__", "1")).startswith("1"):
        try:
            for t in page.find_tables().tables:
                xs = sorted({round(c[0], 1) for row in t.rows
                             for c in row.cells if c} |
                            {round(c[2], 1) for row in t.rows
                             for c in row.cells if c})
                ys = sorted({round(c[1], 1) for row in t.rows
                             for c in row.cells if c} |
                            {round(c[3], 1) for row in t.rows
                             for c in row.cells if c})
                if len(xs) >= 3 and len(ys) >= 3:
                    g = _grid_from_edges(page, chars, xs, ys, [], [])
                    if g:
                        cands.append(g)
        except Exception:
            pass
    # Reject page-layout "grids": a designed slide/panel page tiled by
    # filled rectangles is not a table. Real tables have most cells
    # filled and do not swallow nearly the whole page in <=2 columns.
    page_area = page.rect.width * page.rect.height
    sane = []
    for g in cands:
        cells = g.get("cells", {})
        rows = max(1, len(g.get("ys", [])) - 1)
        cols = max(1, len(g.get("xs", [])) - 1)
        filled = sum(1 for v in cells.values() if v)
        area_ratio = g["bbox"].get_area() / page_area if page_area else 0
        if cols <= 2 and area_ratio > 0.45:
            continue
        if rows * cols >= 6 and filled / (rows * cols) < 0.45:
            continue
        sane.append(g)
    cands = sane
    accepted = []
    for g in sorted(cands, key=lambda g: -g["score"]):
        overlap = False
        for a in accepted:
            inter = pymupdf.Rect(g["bbox"]) & pymupdf.Rect(a["bbox"])
            limit = 0.25 if g.get("kind") == "ruled" else 0.04
            if not inter.is_empty and \
                    inter.get_area() > limit*g["bbox"].get_area():
                overlap = True; break
        if not overlap:
            accepted.append(g)
    return sorted(accepted, key=lambda g: g["bbox"].y0)

# ---- paragraph writing ----
def _write_para(doc_or_cell, lines, body_size=12, page_w=612, margin=36,
                shading=None, space_after=6, space_before=0, style=None,
                align=None, indent_box=None, first_existing=False,
                max_size=28, in_table=False, min_size=0):
    if hasattr(doc_or_cell, "_tc"):
        p = doc_or_cell.paragraphs[0] if first_existing else \
            doc_or_cell.add_paragraph()
    else:
        p = doc_or_cell.add_paragraph(style=style) if style else \
            doc_or_cell.add_paragraph()
    text_all = " ".join(l["text"] for l in lines)
    rtl = _is_arabic(text_all)
    gx0 = min(l["bbox"][0] for l in lines); gx1 = max(l["bbox"][2] for l in lines)
    if align is None:
        left_in, right_in = gx0-margin, page_w-margin-gx1
        centered = left_in > 26 and right_in > 26 and \
            abs(left_in-right_in) < max(30, 0.16*(page_w-2*margin)) and \
            len(lines) <= 3
        if centered:
            align = WD_ALIGN_PARAGRAPH.CENTER
        elif len(lines) > 1 and not in_table:
            align = WD_ALIGN_PARAGRAPH.JUSTIFY
        else:
            align = WD_ALIGN_PARAGRAPH.RIGHT if rtl else WD_ALIGN_PARAGRAPH.LEFT
    p.alignment = align
    pf = p.paragraph_format
    pf.space_after = Pt(space_after); pf.space_before = Pt(space_before)
    pf.line_spacing = 1.0 if in_table else (1.12 if rtl else 1.05)
    pf.widow_control = True
    if indent_box and align != WD_ALIGN_PARAGRAPH.CENTER:
        bx0, bx1 = indent_box
        pf.left_indent = Emu(int(max(min(bx0-margin, 90), 0)*EMU_PT))
        pf.right_indent = Emu(int(max(min(page_w-margin-bx1, 90), 0)*EMU_PT))
    pPr = p._p.get_or_add_pPr()
    if rtl:
        _insert_ordered(pPr, OxmlElement('w:bidi'), _PPR_ORDER)
    if shading:
        shd = OxmlElement('w:shd')
        shd.set(qn('w:val'), 'clear'); shd.set(qn('w:fill'), shading)
        _insert_ordered(pPr, shd, _PPR_ORDER)
    # join visual lines into one flowing paragraph, runs preserved
    merged = []
    for li, line in enumerate(lines):
        if li:
            prev_text = lines[li-1]["text"]
            if prev_text.endswith("-") and line["text"][:1].islower():
                if merged:
                    merged[-1]["text"] = merged[-1]["text"].rstrip("-")
            elif merged and not merged[-1]["text"].endswith(" "):
                merged[-1]["text"] += " "
        for r in line["runs"]:
            if merged and (round(merged[-1]["size"], 1), merged[-1]["bold"],
                           merged[-1]["italic"], merged[-1]["color"]) == \
                    (round(r["size"], 1), r["bold"], r["italic"], r["color"]):
                merged[-1]["text"] += r["text"]
            else:
                merged.append(dict(r))
    heading = max(l["size"] for l in lines) >= body_size + 2.5
    for r in merged:
        r["text"] = r["text"].lstrip()
        if r["text"]:
            break
    for r in merged:
        txt = r["text"]
        if not txt:
            continue
        size = min(max(r["size"], 8, min_size), max_size)
        color = r["color"]
        if color.upper() in ("FFFFFF", "FFFFFE") and not shading:
            color = "000000"
        _set_run(p.add_run(txt), size, r["bold"] or heading, color,
                 rtl=_is_arabic(txt) or (rtl and not re.search(r"[A-Za-z]", txt)),
                 italic=r["italic"])
    return p

_BULLET = re.compile(r"^[•·▪◦\-–—*]\s*")
_NUMBERED = re.compile(r"^(\d+|[٠-٩]+)[.)\-–]\s|^[أ-ي][.)]\s")

def _split_paragraphs(group, body_size):
    """Visual lines of one block -> flowing paragraphs. A paragraph is
    one idea: wrapped lines merge; headings, list items, labels, big
    gaps and style jumps start a new paragraph."""
    lines = group["lines"]
    if group["vertical"]:
        return [lines]
    paras, cur = [], []
    gx0, _gy0, gx1, _gy1 = group["bbox"]
    gwidth = max(gx1-gx0, 1)
    def is_heading(l):
        return l["size"] >= body_size + 2.5 or \
            (l["bold"] and l["size"] >= body_size + 1.5 and len(l["text"]) < 90)
    for i, line in enumerate(lines):
        start_new = False
        if cur:
            prev = cur[-1]
            gap = line["bbox"][1] - prev["bbox"][3]
            if is_heading(line) or is_heading(prev):
                start_new = True
            elif _BULLET.match(line["text"]) or _NUMBERED.match(line["text"]):
                start_new = True
            elif line.get("shape_fill") != prev.get("shape_fill"):
                start_new = True  # coloured panel starts its own paragraph
            elif gap > 1.45*max(line["size"], prev["size"]):
                start_new = True
            elif max(line["size"], prev["size"]) / \
                    max(min(line["size"], prev["size"]), 1) > 1.3:
                start_new = True
            elif line["bold"] != prev["bold"] and len(line["text"]) < 70 \
                    and line["text"].rstrip().endswith((":", "：")):
                start_new = True
            elif (prev["bbox"][2]-prev["bbox"][0]) < 0.88*gwidth and \
                    prev["text"].rstrip().endswith((".", "!", "?", "؟", ":")) \
                    and gap > 0.28*prev["size"] and \
                    not _BULLET.match(prev["text"]):
                start_new = True
        if start_new:
            paras.append(cur); cur = []
        cur.append(line)
    if cur:
        paras.append(cur)
    return paras

def _render_docx_table(d, g, page_w, margin, body_size, report):
    xs, ys = g["xs"], g["ys"]
    nrows, ncols = len(ys)-1, len(xs)-1
    all_text = " ".join(l["text"] for ls in g["cells"].values() for l in ls)
    rtl_table = _is_arabic(all_text)
    avail = page_w - 2*margin
    widths_v = [xs[i+1]-xs[i] for i in range(ncols)]
    scale = min(1.0, avail/sum(widths_v))
    widths_v = [w*scale for w in widths_v]
    # RTL: bidiVisual mirrors the grid, so store columns in logical
    # (rightmost-first) order — visual order stays as in the PDF and
    # editing/Tab moves right-to-left like a native Arabic table.
    # LibreOffice breaks bidiVisual + vertical (tbRl) cells: such tables
    # keep visual column order without bidiVisual (cell text stays RTL)
    mirror = rtl_table and not g["vertical"]
    def lc(ci):
        return ncols-1-ci if mirror else ci
    widths = [widths_v[lc(ci)] for ci in range(ncols)]
    tb = d.add_table(rows=nrows, cols=ncols)
    tb.style = 'Table Grid'
    tb.autofit = False
    tblPr = tb._tbl.tblPr
    for tag in ('w:tblW', 'w:tblLayout', 'w:jc', 'w:bidiVisual'):
        for el in tblPr.findall(qn(tag)):
            tblPr.remove(el)
    if mirror:
        _insert_ordered(tblPr, OxmlElement('w:bidiVisual'), _TBLPR_ORDER)
    tblW = OxmlElement('w:tblW')
    tblW.set(qn('w:w'), str(int(sum(widths)*20))); tblW.set(qn('w:type'), 'dxa')
    _insert_ordered(tblPr, tblW, _TBLPR_ORDER)
    jc = OxmlElement('w:jc')
    jc.set(qn('w:val'), 'center' if sum(widths) < avail-24 else 'left')
    _insert_ordered(tblPr, jc, _TBLPR_ORDER)
    borders = OxmlElement('w:tblBorders')
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f'w:{edge}')
        if g.get("borders") == "h" and edge in ("left", "right", "insideV"):
            el.set(qn('w:val'), 'nil')
        else:
            el.set(qn('w:val'), 'single'); el.set(qn('w:sz'), '4')
            el.set(qn('w:space'), '0')
            el.set(qn('w:color'), g.get("border_color") or "BFBFBF")
        borders.append(el)
    _insert_ordered(tblPr, borders, _TBLPR_ORDER)
    lay = OxmlElement('w:tblLayout'); lay.set(qn('w:type'), 'fixed')
    _insert_ordered(tblPr, lay, _TBLPR_ORDER)
    mar = OxmlElement('w:tblCellMar')
    for side, val in (("top", 0), ("left", 90), ("bottom", 0), ("right", 90)):
        m = OxmlElement(f'w:{side}')
        m.set(qn('w:w'), str(val)); m.set(qn('w:type'), 'dxa'); mar.append(m)
    _insert_ordered(tblPr, mar, _TBLPR_ORDER)
    grid = tb._tbl.find(qn('w:tblGrid'))
    if grid is not None:
        for gc, w in zip(grid.findall(qn('w:gridCol')), widths):
            gc.set(qn('w:w'), str(int(w*20)))
    header_like = any(g["shade"].get((0, ci)) for ci in range(ncols)) or \
        all(any(l["bold"] for l in g["cells"].get((0, ci), []))
            for ci in range(ncols) if g["cells"].get((0, ci)))
    for ri in range(nrows):
        trPr = tb.rows[ri]._tr.get_or_add_trPr()
        th = OxmlElement('w:trHeight')
        th.set(qn('w:val'), str(int(max((ys[ri+1]-ys[ri])*0.92, 13)*20)))
        th.set(qn('w:hRule'), 'atLeast'); trPr.append(th)
        if ri == 0 and header_like and nrows > 2:
            trPr.append(OxmlElement('w:tblHeader'))
        for ci in range(ncols):
            tb.cell(ri, ci).width = Emu(int(widths[ci]*EMU_PT))
    covered = set()
    for r0, c0, r1, c1 in g["merges"]:
        a, b = sorted((lc(c0), lc(c1)))
        try:
            tb.cell(r0, a).merge(tb.cell(r1, b))
        except Exception:
            pass
        for rr in range(r0, r1+1):
            for cc in range(c0, c1+1):
                if (rr, cc) != (r0, c0):
                    covered.add((rr, cc))
    for ri in range(nrows):
        for ci in range(ncols):
            if (ri, ci) in covered:
                continue
            cell = tb.cell(ri, lc(ci))
            fill = g["shade"].get((ri, ci))
            tcPr = cell._tc.get_or_add_tcPr()
            if fill:
                shd = OxmlElement('w:shd')
                shd.set(qn('w:val'), 'clear'); shd.set(qn('w:fill'), fill)
                _insert_ordered(tcPr, shd, _TCPR_ORDER)
            va = OxmlElement('w:vAlign'); va.set(qn('w:val'), 'center')
            _insert_ordered(tcPr, va, _TCPR_ORDER)
            lines = g["cells"].get((ri, ci), [])
            if not lines:
                continue
            if (ri, ci) in g["vertical"]:
                td = OxmlElement('w:textDirection')
                td.set(qn('w:val'), 'tbRl')
                _insert_ordered(tcPr, td, _TCPR_ORDER)
                for li, line in enumerate(lines):
                    report["texts"].append(line["text"])
                    p = _write_para(cell, [line], body_size, page_w, margin,
                                    shading=fill, space_after=0,
                                    align=WD_ALIGN_PARAGRAPH.CENTER,
                                    first_existing=(li == 0), in_table=True)
                    for r in p.runs:
                        rPr = r._element.get_or_add_rPr()
                        rf = rPr.find(qn('w:rFonts'))
                        if rf is not None:
                            for a in ('w:ascii', 'w:hAnsi', 'w:cs'):
                                rf.set(qn(a), VERT_FONT)
                continue
            cell_w = xs[ci+1]-xs[ci]
            for r0, c0, r1, c1 in g["merges"]:
                if (r0, c0) == (ri, ci):
                    cell_w = xs[c1+1]-xs[c0]
            group = {"lines": lines,
                     "bbox": (xs[ci], ys[ri], xs[ci]+cell_w, ys[ri+1]),
                     "vertical": False, "shape": None}
            paras = _split_paragraphs(group, body_size)
            for pi, plines in enumerate(paras):
                txt = " ".join(l["text"] for l in plines)
                report["texts"].append(txt)
                lx0 = min(l["bbox"][0] for l in plines)
                lx1 = max(l["bbox"][2] for l in plines)
                cell_x0 = xs[ci]
                for r0, c0, r1, c1 in g["merges"]:
                    if (r0, c0) == (ri, ci):
                        cell_x0 = xs[c0]
                left_in, right_in = lx0-cell_x0, cell_x0+cell_w-lx1
                if len(txt) <= 60 and left_in > 8 and right_in > 8 and \
                        abs(left_in-right_in) < max(26, 0.3*cell_w):
                    align = WD_ALIGN_PARAGRAPH.CENTER
                elif len(plines) > 1 and len(txt) > 90:
                    align = WD_ALIGN_PARAGRAPH.JUSTIFY
                else:
                    align = WD_ALIGN_PARAGRAPH.RIGHT if _is_arabic(txt) \
                        else WD_ALIGN_PARAGRAPH.LEFT
                _write_para(cell, plines, body_size, page_w, margin,
                            shading=fill, space_after=0, align=align,
                            first_existing=(pi == 0), max_size=18,
                            in_table=True)
    report["tables"] += 1
    report.setdefault("table_dims", []).append([nrows, ncols])

def _order_items(items, page_w, margin, rtl_doc):
    """Reading order by horizontal bands: items whose y-ranges overlap
    form a band; a band of narrow side-by-side columns reads column by
    column (right column first for Arabic), anything else top-to-bottom.
    Full-width headings/tables naturally form their own bands."""
    avail = page_w - 2*margin
    bands = []
    for it in sorted(items, key=lambda it: it["bbox"][1]):
        if bands and it["bbox"][1] < max(b["bbox"][3] for b in bands[-1]) - 4:
            bands[-1].append(it)
        else:
            bands.append([it])
    out = []
    for band in bands:
        if len(band) >= 2 and all(
                it["bbox"][2]-it["bbox"][0] < 0.58*avail for it in band):
            left = [it for it in band
                    if (it["bbox"][0]+it["bbox"][2])/2 < page_w/2]
            right = [it for it in band
                     if (it["bbox"][0]+it["bbox"][2])/2 >= page_w/2]
            if left and right:
                cols = [right, left] if rtl_doc else [left, right]
                out += [it for col in cols for it in
                        sorted(col, key=lambda it: it["bbox"][1])]
                continue
        out += sorted(band, key=lambda it: it["bbox"][1])
    return out


def _page_frame(page):
    """Decorative page frame (إطار الصفحة) -> native Word page border.
    Detects a large stroked rectangle near the page edges, a nested
    double frame, or four long edge lines forming the frame. Returns
    {color,width,inset,double} or None. Table/panel borders are far
    from at least two page edges, so they never match."""
    W, H = page.rect.width, page.rect.height
    rects = []
    for dr in _page_drawings(page):
        r = dr["rect"]
        if not dr.get("color") or dr.get("fill"):
            continue
        if r.width < 0.72*W or r.height < 0.72*H:
            continue
        insets = (r.x0, r.y0, W-r.x1, H-r.y1)
        if max(insets) > 64 or min(insets) < 2:
            continue
        if max(insets) - min(insets) > 26:
            continue  # lopsided: a panel, not a page frame
        rects.append({"rect": r, "color": _rgb_hex(dr["color"]),
                      "width": float(dr.get("width") or 1.0),
                      "inset": sum(insets)/4})
    if rects:
        rects.sort(key=lambda f: -f["rect"].get_area())
        outer = rects[0]
        double = any(abs(f["inset"]-outer["inset"]) >= 3 and
                     abs(f["inset"]-outer["inset"]) <= 16
                     for f in rects[1:])
        return {"color": outer["color"], "width": outer["width"],
                "inset": outer["inset"], "double": double}
    # four separate edge lines (common in memoranda templates)
    edges = {"top": [], "bottom": [], "left": [], "right": []}
    for dr in _page_drawings(page):
        if not dr.get("color"):
            continue
        r = dr["rect"]
        if r.height < 3 and r.width > 0.8*W:
            if r.y0 < 64: edges["top"].append(dr)
            if H-r.y1 < 64: edges["bottom"].append(dr)
        if r.width < 3 and r.height > 0.8*H:
            if r.x0 < 64: edges["left"].append(dr)
            if W-r.x1 < 64: edges["right"].append(dr)
    if all(edges.values()):
        top = min(edges["top"], key=lambda d: d["rect"].y0)
        inset = top["rect"].y0
        double = len(edges["top"]) > 1 or len(edges["left"]) > 1
        return {"color": _rgb_hex(top["color"]),
                "width": float(top.get("width") or 1.0),
                "inset": inset, "double": double}
    return None

def _apply_page_frame(sec, frame, margin=36):
    """Write the frame as a real Word page border (قابل للتعديل من
    تصميم > حدود الصفحة), never as a picture."""
    sectPr = sec._sectPr
    for el in sectPr.findall(qn('w:pgBorders')):
        sectPr.remove(el)
    if not frame:
        return
    inset = frame["inset"]
    if inset <= 31:
        offset, space = "page", max(1, round(inset))
    else:
        offset, space = "text", max(0, min(31, round(inset-margin)))
    borders = OxmlElement('w:pgBorders')
    borders.set(qn('w:offsetFrom'), offset)
    val = 'double' if frame["double"] else 'single'
    sz = str(max(4, min(36, round(frame["width"]*8))))
    for edge in ("top", "left", "bottom", "right"):
        el = OxmlElement(f'w:{edge}')
        el.set(qn('w:val'), val); el.set(qn('w:sz'), sz)
        el.set(qn('w:space'), str(space))
        el.set(qn('w:color'), frame["color"])
        borders.append(el)
    # pgBorders sits after pgMar in sectPr schema order
    pgMar = sectPr.find(qn('w:pgMar'))
    if pgMar is not None:
        pgMar.addnext(borders)
    else:
        sectPr.append(borders)

def _style_headings(d):
    """Beautiful native heading styles: Arabic font, keep-with-next so a
    heading never strands at a page bottom, calm spacing. Run-level
    size/colour from the PDF still win, so the design is preserved."""
    try:
        normal = d.styles['Normal']
        normal.font.name = FONT
        normal.font.size = Pt(12)
        rPr = normal.element.get_or_add_rPr()
        rf = rPr.find(qn('w:rFonts'))
        if rf is None:
            rf = OxmlElement('w:rFonts'); rPr.insert(0, rf)
        for a in ('w:ascii', 'w:hAnsi', 'w:cs', 'w:eastAsia'):
            rf.set(qn(a), FONT)
    except Exception:
        pass
    for name, size, before, after in (('Heading 1', 20, 14, 6),
                                      ('Heading 2', 16, 12, 4),
                                      ('Heading 3', 14, 10, 3)):
        try:
            st = d.styles[name]
        except Exception:
            continue
        st.font.name = FONT
        st.font.bold = True
        st.font.size = Pt(size)
        st.font.color.rgb = RGBColor(0x0B, 0x4F, 0x43)
        pf = st.paragraph_format
        pf.keep_with_next = True
        pf.keep_together = True
        pf.widow_control = True
        pf.space_before = Pt(before)
        pf.space_after = Pt(after)
        pf.line_spacing = 1.12
        rPr = st.element.get_or_add_rPr()
        rf = rPr.find(qn('w:rFonts'))
        if rf is None:
            rf = OxmlElement('w:rFonts'); rPr.insert(0, rf)
        for a in ('w:ascii', 'w:hAnsi', 'w:cs', 'w:eastAsia'):
            rf.set(qn(a), FONT)

def _image_bytes(src, xref):
    """Original embedded image with transparency mask recombined.
    Huge images are capped at 2400px (print-sharp, phone/memory safe)
    instead of being dropped or bloating the output."""
    info=src.extract_image(xref)
    if info.get("smask"):
        base=pymupdf.Pixmap(src,xref)
        if base.n>4: base=pymupdf.Pixmap(pymupdf.csRGB,base)
        if base.alpha: base=pymupdf.Pixmap(base,0)
        data=pymupdf.Pixmap(base,pymupdf.Pixmap(src,info["smask"])).tobytes("png")
    elif info.get("ext") in ("png","jpeg","jpg","gif","bmp"):
        data=info["image"]
    else:
        pix=pymupdf.Pixmap(src,xref)
        if pix.n>4: pix=pymupdf.Pixmap(pymupdf.csRGB,pix)
        data=pix.tobytes("png")
    try:
        from PIL import Image
        im=Image.open(io.BytesIO(data))
        if max(im.size)>2400:
            im.thumbnail((2400,2400),Image.LANCZOS)
            buf=io.BytesIO(); im.save(buf,"PNG" if im.mode in ("RGBA","LA","P") else "JPEG",quality=90)
            data=buf.getvalue()
    except Exception: pass
    return data

def _pdfplumber_tables(pdf_bytes, page_index):
    """Second-opinion table engine (pdfplumber/pdfminer geometry) for
    borderless tables MuPDF misses. Optional dependency, fail-soft."""
    try:
        import pdfplumber
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            page=pdf.pages[page_index]
            out=[]
            for settings in ({"vertical_strategy":"lines","horizontal_strategy":"lines"},
                             {"vertical_strategy":"text","horizontal_strategy":"text","snap_tolerance":4}):
                for t in page.extract_tables(settings) or []:
                    rows=[[fix_arabic((c or "").strip()) for c in r] for r in t]
                    rows=[r for r in rows if any(r)]
                    if len(rows)>=2 and max(len(r) for r in rows)>=2:
                        key=(len(rows),max(len(r) for r in rows),rows[0][0] if rows[0] else "")
                        if key not in [x[0] for x in out]: out.append((key,rows))
                if out: break
            return [r for _k,r in out]
    except Exception:
        return []


def convert_docx_native(pdf_bytes, password="", pages="", mode="design"):
    _DRAWINGS_CACHE.clear()
    src = _open(pdf_bytes, password)
    idx = _page_indexes(pages, len(src))
    d = Document()
    _style_headings(d)
    report = {"pages": len(idx), "tables": 0, "texts": [], "ocr_pages": [],
              "scanned_pages": [], "images": 0, "paragraphs": 0,
              "text_boxes": 0, "grouped": True, "mode": mode,
              "format": "word", "table_dims": [], "page_frames": 0,
              "headings": 0}
    prev_frame_sig = None
    margin = 36
    for n, i in enumerate(idx):
        page = src[i]
        W, H = page.rect.width, page.rect.height
        frame = _page_frame(page)
        frame_sig = None if not frame else (
            frame["color"], round(frame["inset"]), frame["double"],
            round(frame["width"], 1))
        if n == 0:
            sec = d.sections[0]
        else:
            prev = d.sections[-1]
            if abs(prev.page_width.pt - W) > 2 or abs(prev.page_height.pt - H) > 2 \
                    or frame_sig != prev_frame_sig:
                sec = d.add_section()
            else:
                sec = prev
                d.add_page_break()
        prev_frame_sig = frame_sig
        if frame:
            report["page_frames"] += 1
        sec.orientation = WD_ORIENT.LANDSCAPE if W > H else WD_ORIENT.PORTRAIT
        sec.page_width, sec.page_height = Emu(int(W*EMU_PT)), Emu(int(H*EMU_PT))
        sec.left_margin = sec.right_margin = Emu(int(margin*EMU_PT))
        sec.top_margin = sec.bottom_margin = Emu(int(margin*EMU_PT))
        _apply_page_frame(sec, frame, margin)
        if n == 0 and mode == "design":
            _bgc = _page_bg_color(page)
            r_, g_, b_ = [int(int(_bgc[i:i+2],16) + (255-int(_bgc[i:i+2],16))*0.65) for i in (0,2,4)]
            if (r_, g_, b_) != (255, 255, 255):
                bg = OxmlElement('w:background')
                bg.set(qn('w:color'), f"{r_:02X}{g_:02X}{b_:02X}")
                d.element.insert(0, bg)
                disp = OxmlElement('w:displayBackgroundShape')
                disp.set(qn('w:val'), '1')
                d.settings.element.append(disp)
        spans, is_ocr = _page_spans(page, report)
        if is_ocr and len(page.get_text().strip()) < 20:
            lines = _pptx_lines(page, [], ocr_spans=spans)
            for group in _group_lines(lines):
                for plines in _split_paragraphs(group, 12):
                    report["texts"].append(" ".join(l["text"] for l in plines))
                    _write_para(d, plines, 12, W, margin)
                    report["paragraphs"] += 1
            continue
        if len(page.get_text().strip()) < 20:
            # scanned page, no OCR: keep the page image so nothing is
            # silently lost — the only image-fallback case left
            png = page.get_pixmap(matrix=pymupdf.Matrix(2, 2)).tobytes("png")
            p = d.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.add_run().add_picture(io.BytesIO(png),
                                    width=Emu(int((W-2*margin)*EMU_PT)))
            report["images"] += 1
            continue
        chars = _docx_chars(page)
        tables = _docx_tables(page, chars)
        exclude = [g["bbox"] for g in tables]
        lines = _docx_lines(page, exclude, chars)
        separators = []
        for dr in _page_drawings(page):
            r = dr["rect"]
            if r.height < 3 and r.width > 0.35*W:
                separators.append((r.x0, (r.y0+r.y1)/2, r.x1,
                                   _rgb_hex(dr["color"]) if dr.get("color")
                                   else None))
        groups = _group_lines(lines, separators)
        ocr_only=[(s,d) for s,d in spans if s.get("ocr")]
        if ocr_only:
            # baked-in-image words join native flow as editable paragraphs
            groups += _group_lines(_pptx_lines(page, exclude, ocr_spans=ocr_only), separators)
            lines = lines + _pptx_lines(page, exclude, ocr_spans=ocr_only)
        # body size = char-weighted median line size
        sizes = sorted((l["size"], len(l["text"])) for l in lines)
        body_size, acc = 12, 0
        total = sum(w for _, w in sizes) or 1
        for size, w in sizes:
            acc += w
            if acc >= total/2:
                body_size = size; break
        body_size = min(max(body_size, 10), 14)
        items = []
        for group in groups:
            items.append({"kind": "group", "bbox": group["bbox"],
                          "group": group})
        for g in tables:
            items.append({"kind": "table",
                          "bbox": (g["bbox"].x0, g["bbox"].y0,
                                   g["bbox"].x1, g["bbox"].y1), "grid": g})
        _flat = _is_flattened(page)
        _seen_boxes = set()
        for img in page.get_image_info(xrefs=True):
            if _flat:
                continue  # flattened slide: panels/photos already in design raster; keep Word text clean, no duplicates
            if _is_shadow_image(img):
                continue
            r = pymupdf.Rect(img["bbox"])
            _bk = (round(r.x0), round(r.y0), round(r.x1), round(r.y1))
            if _bk in _seen_boxes:
                continue
            _seen_boxes.add(_bk)
            if r.width < 24 or r.height < 24:
                continue
            if r.get_area() > 0.92*W*H and not any(s.get("ocr") for s,_ in spans):
                continue  # plain full-page background only; designed art kept text-free
            # photo/panel behind text is KEPT (was dropped >50% area,
            # losing designed pages); text remains native above in flow
            if any(r.intersects(tr) and
                   (r & tr).get_area() > 0.5*r.get_area() for tr in exclude):
                continue
            items.append({"kind": "image", "bbox": (r.x0, r.y0, r.x1, r.y1),
                          "xref": img.get("xref"), "rect": r, "spans": spans})
        rtl_doc = _is_arabic(" ".join(l["text"] for l in lines))
        for it in _order_items(items, W, margin, rtl_doc):
            if it["kind"] == "table":
                _render_docx_table(d, it["grid"], W, margin, body_size, report)
                report["paragraphs"] += 1
                sp = d.add_paragraph()
                sp.paragraph_format.space_after = Pt(0)
                sp.paragraph_format.space_before = Pt(0)
                if sp.runs:
                    pass
                r0 = sp.add_run(""); _set_run(r0, 2, False)
                continue
            if it["kind"] == "image":
                r = it["rect"]
                try:
                    inside=[s for s,_ in it.get("spans",()) if r.x0-2 <= (s["bbox"][0]+s["bbox"][2])/2 <= r.x1+2 and r.y0-2 <= (s["bbox"][1]+s["bbox"][3])/2 <= r.y1+2]
                    clip_spans=list(it.get("spans",())) if any(s.get('ocr') for s,_ in it.get('spans',())) or not it.get('xref') else []
                    data = (_text_free_clip(page,r,clip_spans,min(2.0,1800/max(r.width,1)))
                            if clip_spans or not it.get("xref") else _image_bytes(src, it["xref"]))
                    p = d.add_paragraph()
                    p.paragraph_format.space_after = Pt(2)
                    left_in, right_in = r.x0-margin, W-margin-r.x1
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER if \
                        abs(left_in-right_in) < 40 else WD_ALIGN_PARAGRAPH.LEFT
                    iw=min(r.width,W-2*margin,(H-2*margin)*r.width/max(r.height,1))
                    p.paragraph_format.left_indent=Emu(int(max(0,min(r.x0-margin,W-2*margin-iw))*EMU_PT))
                    p.add_run().add_picture(io.BytesIO(data),width=Emu(int(iw*EMU_PT)))
                    report["images"] += 1
                    report["paragraphs"] += 1
                except Exception:
                    pass
                continue
            group = it["group"]
            if group["vertical"]:
                line = group["lines"][0]
                report["texts"].append(line["text"])
                p = _write_para(d, [line], body_size, W, margin,
                                align=WD_ALIGN_PARAGRAPH.CENTER)
                for r in p.runs:
                    rf = r._element.get_or_add_rPr().find(qn('w:rFonts'))
                    if rf is not None:
                        for a in ('w:ascii', 'w:hAnsi', 'w:cs'):
                            rf.set(qn(a), VERT_FONT)
                report["paragraphs"] += 1
                continue
            for plines in _split_paragraphs(group, body_size):
                fill = next((l.get("shape_fill") for l in plines
                             if l.get("shape_fill")), None)
                shading = fill if fill and not all(
                    int(fill[i:i+2], 16) > 242 for i in (0, 2, 4)) else None
                txt = " ".join(l["text"] for l in plines)
                if not txt.strip():
                    continue
                report["texts"].append(txt)
                style = None
                bullet = _BULLET.match(plines[0]["text"])
                if bullet and len(plines) <= 4:
                    style = 'List Bullet'
                    plines = [dict(plines[0],
                                   text=_BULLET.sub("", plines[0]["text"]),
                                   runs=[dict(plines[0]["runs"][0],
                                              text=_BULLET.sub(
                                                  "", plines[0]["runs"][0]["text"]))]
                                   + plines[0]["runs"][1:])] + plines[1:]
                elif max(l["size"] for l in plines) >= body_size + 5:
                    style = 'Heading 1'
                elif max(l["size"] for l in plines) >= body_size + 2.5:
                    style = 'Heading 2'
                elif (len(txt) <= 90 and len(plines) <= 2 and
                      (shading or any(
                          l["color"].upper() not in
                          ("000000", "111111", "222222", "333333",
                           "FFFFFF", "FFFFFE")
                          for l in plines)) and
                      (shading or any(l["bold"] for l in plines) or
                       len(plines) == 1 or
                       abs((min(l["bbox"][0] for l in plines)-margin) -
                           (W-margin-max(l["bbox"][2] for l in plines))) < 46)):
                    # bold coloured / banded short line = real heading
                    # even at body size (memoranda section titles)
                    style = 'Heading 3'
                heading = style in ('Heading 1', 'Heading 2', 'Heading 3')
                if heading:
                    report["headings"] += 1
                try:
                    p = _write_para(
                        d, plines, body_size, W, margin, shading=shading,
                        space_after=(6 if style == 'Heading 1' else
                                     4 if heading else
                                     2 if style == 'List Bullet' else 4),
                        space_before=(14 if style == 'Heading 1' else
                                      10 if heading else 0), style=style,
                        indent_box=(group["bbox"][0], group["bbox"][2])
                        if not heading else None,
                        min_size=(body_size+7 if style == 'Heading 1' else
                                  body_size+4 if style == 'Heading 2' else
                                  body_size+2 if heading else 0))
                except Exception:
                    p = _write_para(d, plines, body_size, W, margin,
                                    shading=shading)
                if heading:
                    p.paragraph_format.keep_with_next = True
                    p.paragraph_format.keep_together = True
                    if not shading:
                        gy1 = max(l["bbox"][3] for l in plines)
                        rule = next((c for _x0, sy, _x1, c in
                                     [(a, b, cc, (dd[0] if dd else None))
                                      for a, b, cc, *dd in separators]
                                     if 0 <= sy-gy1 <= 20 and c), None)
                        if rule:
                            pPr0 = p._p.get_or_add_pPr()
                            pBdr0 = OxmlElement('w:pBdr')
                            el0 = OxmlElement('w:bottom')
                            el0.set(qn('w:val'), 'single')
                            el0.set(qn('w:sz'), '9')
                            el0.set(qn('w:space'), '4')
                            el0.set(qn('w:color'), rule)
                            pBdr0.append(el0)
                            _insert_ordered(pPr0, pBdr0, _PPR_ORDER)
                if shading:
                    pPr = p._p.get_or_add_pPr()
                    pBdr = OxmlElement('w:pBdr')
                    for edge in ("top", "left", "bottom", "right"):
                        el = OxmlElement(f'w:{edge}')
                        el.set(qn('w:val'), 'single'); el.set(qn('w:sz'), '4')
                        el.set(qn('w:space'), '6'); el.set(qn('w:color'), fill)
                        pBdr.append(el)
                    _insert_ordered(pPr, pBdr, _PPR_ORDER)
                report["paragraphs"] += 1
    out = io.BytesIO(); d.save(out)
    return out.getvalue(), report

def convert_design(pdf_bytes, password="", pages=""):
    """Native grouped document with design colours kept — no page image,
    no text boxes, tables are real Word tables."""
    return convert_docx_native(pdf_bytes, password, pages, mode="design")

def convert_editable(pdf_bytes, password="", pages=""):
    """Native grouped document, clean white page — same paragraphs and
    tables as design mode."""
    return convert_docx_native(pdf_bytes, password, pages, mode="editable")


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
    if italic:
        rPr.append(OxmlElement('w:i')); rPr.append(OxmlElement('w:iCs'))
    col = OxmlElement('w:color'); col.set(qn('w:val'), color); rPr.append(col)
    for tag in ('w:sz', 'w:szCs'):
        el = OxmlElement(tag); el.set(qn('w:val'), str(int(size*2))); rPr.append(el)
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
    for dr in _page_drawings(page):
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

def _page_bg_color(page):
    """Page background by majority vote of edge samples. A single
    top-left corner sample turned a coloured header band into the
    whole slide/document background (design ruined, text unreadable).
    Only a colour most edges agree on is a real page background."""
    pix = page.get_pixmap(matrix=pymupdf.Matrix(1, 1))
    W, H = page.rect.width, page.rect.height
    pts = [(6,6),(W-7,6),(6,H-7),(W-7,H-7),(W/2,6),(W/2,H-7),
           (6,H/2),(W-7,H/2),(W/4,6),(3*W/4,H-7),(6,H/4),(W-7,3*H/4)]
    vals=[]
    for x,y in pts:
        px,py=int(min(max(x,0),pix.width-1)),int(min(max(y,0),pix.height-1))
        r,g,b=pix.pixel(px,py)[:3]
        vals.append(f"{r:02X}{g:02X}{b:02X}")
    from collections import Counter
    color,n=Counter(vals).most_common(1)[0]
    return color if n>=5 else "FFFFFF"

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
    for dr in _page_drawings(page):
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

def _prune_grid(g):
    """Drop entirely-empty outer columns/rows (page borders/header
    bands leaked into the grid as blank columns in PPTX/Excel)."""
    if not g: return g
    xs,ys,cells,shade,merges=g["xs"],g["ys"],g.get("cells",{}),g.get("shade",{}),g.get("merges",[])
    def col_empty(c): return not any(k[1]==c and v for k,v in cells.items())
    def row_empty(r): return not any(k[0]==r and v for k,v in cells.items())
    c0,c1=0,len(xs)-2
    while c1>c0 and col_empty(c0): c0+=1
    while c1>c0 and col_empty(c1): c1-=1
    r0,r1=0,len(ys)-2
    while r1>r0 and row_empty(r0): r0+=1
    while r1>r0 and row_empty(r1): r1-=1
    if (c0,r0)==(0,0) and c1==len(xs)-2 and r1==len(ys)-2: return g
    g=dict(g); g["xs"]=xs[c0:c1+2]; g["ys"]=ys[r0:r1+2]
    g["cells"]={(r-r0,c-c0):v for (r,c),v in cells.items() if r0<=r<=r1 and c0<=c<=c1}
    g["shade"]={(r-r0,c-c0):v for (r,c),v in shade.items() if r0<=r<=r1 and c0<=c<=c1}
    g["merges"]=[(max(a,r0)-r0,max(b,c0)-c0,min(c,r1)-r0,min(d,c1)-c0) for a,b,c,d in merges if c>=r0 and d>=c0 and a<=r1 and b<=c1]
    g["bbox"]=pymupdf.Rect(g["xs"][0],g["ys"][0],g["xs"][-1],g["ys"][-1])
    return g

def _any_grid(page, spans=None):
    return _prune_grid(_rect_grid(page, spans) or _ruled_grid(page, spans))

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

def preview_pngs(pdf_bytes, max_pages=3, zoom=1.2):
    src = pymupdf.open(stream=pdf_bytes, filetype="pdf")
    return [src[i].get_pixmap(matrix=pymupdf.Matrix(zoom, zoom)).tobytes("png")
            for i in range(min(len(src), max_pages))], len(src)

def convert(pdf_bytes, mode, password="", pages=""):
    info = analyze(pdf_bytes, password, pages)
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
            if line["rtl"] != last["rtl"]:
                continue  # Arabic + English lines never share a box
            if line["shape"] is not None and g["shape"] is not None \
                    and not same_shape and not column_cells:
                continue
            if any(ly1 - 2 <= sy <= y0 + 2 and sx0 < x1 and sx1 > x0
                   for sx0, sy, sx1, *_c in separators):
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
    # anchored edge stays put: LTR expands right only, RTL left only
    if all(not l["rtl"] for l in lines): bx0 = max(0.0,gx0-12)
    else: bx0 = max(0.0, min(bx0, gx0-expand))
    if all(l["rtl"] for l in lines): bx1 = min(page_w,gx1+12)
    else: bx1 = min(page_w, max(bx1, gx1+expand))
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
    for dr in _page_drawings(page):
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
                pts = [(tx(items[0][1].x), ty(items[0][1].y))]
                pts += [(tx(it[2].x), ty(it[2].y)) for it in items]
                # build_freeform local units are slide points here;
                # scale converts local unit -> EMU. Passing EMU coords
                # AND scale=EMU_PT made shapes 12700x too large.
                fb = slide.shapes.build_freeform(
                    pts[0][0], pts[0][1], scale=EMU_PT)
                fb.add_line_segments(pts[1:], close=True)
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


def _is_shadow_image(img):
    """LibreOffice/Office PDFs carry shape shadows as DeviceGray images
    with a mask; extracting them without the mask yields a solid black
    rectangle that covers the whole slide/page (design ruined)."""
    return bool(img.get("has-mask")) and str(img.get("cs-name","")).lower().startswith("devicegray")

def _pptx_images(slide, src, page, tx, ty, scale, lines, exclude_rects,
                 report, scanned_fallback=False, spans=()):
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
        if _is_shadow_image(img):
            skipped += 1
            continue
        r = pymupdf.Rect(img["bbox"])
        key = (round(r.x0), round(r.y0), round(r.x1), round(r.y1))
        if key in seen:
            continue
        seen.add(key)
        if not img.get("xref"):
            try:
                zoom=min(2.0,1600/max(r.width,1))
                data=_text_free_clip(page,r& page.rect,spans,zoom) if spans else page.get_pixmap(matrix=pymupdf.Matrix(zoom,zoom),clip=r& page.rect).tobytes("png")
                pic=slide.shapes.add_picture(io.BytesIO(data),PEmu(int(tx(r.x0)*EMU_PT)),PEmu(int(ty(r.y0)*EMU_PT)),width=PEmu(int(r.width*scale*EMU_PT)),height=PEmu(int(r.height*scale*EMU_PT)))
                pic.name="صورة"; pics+=1
            except Exception: skipped+=1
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
            has_ocr_text = any(s.get("ocr") for s,_ in spans)
            if coverage > 0.62 and not has_ocr_text:  # flat panel/bg only; designed art stays text-free behind native text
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
            # Designed image carrying words: keep artwork, remove words
            # from pixels; words are native text boxes above it.
            ocr_inside=[(s,d) for s,d in spans if s.get("ocr") and r.x0-2 <= (s["bbox"][0]+s["bbox"][2])/2 <= r.x1+2 and r.y0-2 <= (s["bbox"][1]+s["bbox"][3])/2 <= r.y1+2]
            data=(_text_free_clip(page,r,spans,min(2.0,1800/max(r.width,1)))
                  if ocr_inside else _image_bytes(src,img["xref"]))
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
    for dr in _page_drawings(page):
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

def _pptx_flattened_elements(slide, src, page, tx, ty, scale, report):
    """Flattened slide PDF -> separate editable elements (Mohamed
    2027-01-02: NOT as image). Navy/plain background shape, yellow
    blob as native oval, slate panels/frames as native rounded
    rectangles, photos extracted with alpha as separate pictures,
    table grid lines as shapes. Text added by caller as text boxes.
    Returns (pictures, shapes)."""
    from pptx.util import Emu as PEmu, Pt as PPt
    from pptx.dml.color import RGBColor as PRGB
    from pptx.enum.shapes import MSO_SHAPE
    from PIL import Image as PILImage
    import collections as _col
    W,H = page.rect.width, page.rect.height
    def rgb(h): return PRGB(int(h[0:2],16),int(h[2:4],16),int(h[4:6],16))
    def shape(kind,r,fill=None,line=None,lw=1.0,name="شكل"):
        shp=slide.shapes.add_shape(kind,PEmu(int(tx(r.x0)*EMU_PT)),PEmu(int(ty(r.y0)*EMU_PT)),PEmu(int(max(r.width*scale,1)*EMU_PT)),PEmu(int(max(r.height*scale,1)*EMU_PT)))
        shp.name=name; shp.shadow.inherit=False
        if fill: shp.fill.solid(); shp.fill.fore_color.rgb=rgb(fill)
        else: shp.fill.background()
        if line: shp.line.color.rgb=rgb(line); shp.line.width=PPt(lw)
        else: shp.line.fill.background()
        return shp
    pix=page.get_pixmap(matrix=pymupdf.Matrix(1,1))
    def sample(x,y):
        x=max(0,min(pix.width-1,int(x))); y=max(0,min(pix.height-1,int(y)))
        return "%02X%02X%02X"%pix.pixel(x,y)[:3]
    bg=sample(8,8)
    try:
        slide.background.fill.solid(); slide.background.fill.fore_color.rgb=rgb(bg)
    except Exception: pass
    shape(MSO_SHAPE.RECTANGLE,page.rect,fill=bg,name="خلفية")
    nshape=1; npic=0; seen=set(); panel_rects=[]
    for img in page.get_image_info(xrefs=True):
        r=pymupdf.Rect(img["bbox"])
        if r.width<4 or r.height<4 or r.get_area()>0.9*W*H: continue
        key=(round(r.x0),round(r.y0),round(r.x1),round(r.y1))
        if key in seen: continue
        seen.add(key)
        if img.get("xref"): continue
        if r.height<=8 and r.width>30:
            shape(MSO_SHAPE.RECTANGLE,r,fill="FFD400",name="شريط"); nshape+=1; continue
        yel=tot=0
        for yy in range(int(max(0,r.y0))+8,int(min(H,r.y1))-8,10):
            for xx in range(int(max(0,r.x0))+8,int(min(W,r.x1))-8,10):
                pr,pg,pb=pix.pixel(xx,yy)[:3]; tot+=1
                if pr>200 and pg>170 and pb<90: yel+=1
        if tot and yel/tot>0.10 and r.width>350 and r.height>180:
            kind=MSO_SHAPE.ROUNDED_RECTANGLE if yel/tot>0.55 else MSO_SHAPE.OVAL
            shape(kind,r,fill="FFD400",name="شكل أصفر"); nshape+=1; continue
        if 280<r.width<780 and 80<r.height<480:
            cols=[sample(r.x0+14,r.y0+14),sample(r.x1-14,r.y0+14),sample(r.x0+14,r.y1-14)]
            fill=_col.Counter(cols).most_common(1)[0][0]
            if fill==bg or (int(fill[0:2],16)<25 and int(fill[2:4],16)<25):
                shape(MSO_SHAPE.ROUNDED_RECTANGLE,r,fill=None,line="FFD400",lw=1.2,name="إطار"); nshape+=1
            else:
                shp=shape(MSO_SHAPE.ROUNDED_RECTANGLE,r,fill=fill,name="لوحة")
                try: shp.adjustments[0]=0.06
                except Exception: pass
                nshape+=1; panel_rects.append(r)
            continue
        if r.width>=780 and r.height>=300:
            cols=[sample(r.x0+16,r.y0+16),sample((r.x0+r.x1)/2,r.y0+16)]
            if any(c==bg or int(c[0:2],16)<30 for c in cols):
                shape(MSO_SHAPE.ROUNDED_RECTANGLE,r,fill=None,line="FFD400",lw=1.2,name="إطار كبير"); nshape+=1
            continue
    for dr in page.get_drawings():
        r=dr["rect"]
        if r.width<20 and r.height<20: continue
        if any(abs(r.x0-q.x0)<8 and abs(r.y0-q.y0)<8 for q in panel_rects): continue
        fill=dr.get("fill"); col=dr.get("color")
        if col and (r.width<4 or r.height<4) and max(r.width,r.height)>60:
            rr=pymupdf.Rect(r.x0,r.y0,max(r.x1,r.x0+1.5),max(r.y1,r.y0+1.5))
            shape(MSO_SHAPE.RECTANGLE,rr,fill=_rgb_hex(col),name="خط جدول"); nshape+=1; continue
        if fill and r.width>60 and 20<r.height<90:
            shape(MSO_SHAPE.RECTANGLE,r,fill=_rgb_hex(fill),name="شكل ملون"); nshape+=1
        elif col and r.width>200 and r.height>80:
            fillc=sample(r.x0+14,r.y0+14)
            if fillc!=bg:
                shp=shape(MSO_SHAPE.ROUNDED_RECTANGLE,r,fill=fillc,name="لوحة")
                try: shp.adjustments[0]=0.06
                except Exception: pass
                nshape+=1; panel_rects.append(r)
    seen=set()
    for img in page.get_image_info(xrefs=True):
        xref=img.get("xref") or 0
        if not xref: continue
        r=pymupdf.Rect(img["bbox"]); clip=r&page.rect
        if clip.width<40 or clip.height<40: continue
        if img.get("width",0)<=4 or img.get("height",0)<=4: continue
        key=(xref,round(r.x0),round(r.y0))
        if key in seen: continue
        seen.add(key)
        try:
            info=src.extract_image(xref)
            im=PILImage.open(io.BytesIO(info["image"])).convert("RGBA")
            if info.get("smask"):
                mask=pymupdf.Pixmap(src,info["smask"])
                m=PILImage.open(io.BytesIO(mask.tobytes("png"))).convert("L").resize(im.size)
                im.putalpha(m)
            box=(int((clip.x0-r.x0)/r.width*im.width),int((clip.y0-r.y0)/r.height*im.height),int((clip.x1-r.x0)/r.width*im.width),int((clip.y1-r.y0)/r.height*im.height))
            if box[2]-box[0]<10 or box[3]-box[1]<10: continue
            im=im.crop(box)
            if img.get("transform",(1,))[0]<0: im=im.transpose(PILImage.FLIP_LEFT_RIGHT)
            if im.width>900: im=im.resize((900,int(im.height*900/im.width)))
            buf=io.BytesIO(); im.save(buf,"PNG")
            pic=slide.shapes.add_picture(io.BytesIO(buf.getvalue()),PEmu(int(tx(clip.x0)*EMU_PT)),PEmu(int(ty(clip.y0)*EMU_PT)),width=PEmu(int(clip.width*scale*EMU_PT)),height=PEmu(int(clip.height*scale*EMU_PT)))
            pic.name="صورة"; npic+=1
        except Exception:
            report["skipped_images"]=report.get("skipped_images",0)+1
    return npic, nshape


def convert_pptx(pdf_bytes, password="", pages="", mode="design"):
    """Native grouped PowerPoint for BOTH modes: slide background +
    native shapes + real photos only + native tables + one grouped
    text frame per visual text block. No full-page picture, no text
    inside a picture, no box-per-span/line (the old design mode did
    exactly that and was rejected)."""
    from pptx import Presentation
    from pptx.util import Emu as PEmu
    from pptx.dml.color import RGBColor as PRGB
    _DRAWINGS_CACHE.clear(); src = _open(pdf_bytes, password); idx = _page_indexes(pages, len(src))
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
        for dr in _page_drawings(page):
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
            bg = _page_bg_color(page)
        if bg and bg.upper() != "FFFFFF":
            try:
                fill = slide.background.fill
                fill.solid()
                fill.fore_color.rgb = PRGB(int(bg[0:2], 16),
                                           int(bg[2:4], 16),
                                           int(bg[4:6], 16))
            except Exception:
                pass
        if abs(page.rect.width*scale-W0)>2 or abs(page.rect.height*scale-H0)>2:
            from pptx.enum.shapes import MSO_SHAPE as _MS
            _pg=slide.shapes.add_shape(_MS.RECTANGLE,PEmu(int(ox*EMU_PT)),PEmu(int(oy*EMU_PT)),PEmu(int(page.rect.width*scale*EMU_PT)),PEmu(int(page.rect.height*scale*EMU_PT)))
            _pg.fill.solid(); _pg.fill.fore_color.rgb=PRGB(255,255,255); _pg.line.fill.background(); _pg.shadow.inherit=False
        scanned_fallback = (not spans
                            and len(page.get_text().strip()) < 20)
        grid = None if (is_ocr or scanned_fallback) else \
            (_any_grid(page, spans) or _prune_grid(_pptx_cell_grid(page, spans)))
        if grid and _is_flattened(page) and len(grid.get("ys",[]))<=10:
            grid = None  # merged-cell table: shapes+text stay faithful
        tables = []
        if not grid and not is_ocr and not scanned_fallback and not _is_flattened(page):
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
        for dr in _page_drawings(page):
            r = dr["rect"]
            if r.height < 3 and r.width > 0.35*page.rect.width:
                separators.append((r.x0, (r.y0+r.y1)/2, r.x1))
        groups = _group_lines(lines, separators)
        if _is_flattened(page) and not scanned_fallback:
            # Editable elements, NOT a full-page image (Mohamed
            # 2027-01-02): background/panels/yellow shapes native,
            # photos separate pictures, text native boxes below.
            pics, n_shapes = _pptx_flattened_elements(
                slide, src, page, tx, ty, scale, report)
            panels = 0
        else:
            n_shapes = _pptx_native_shapes(slide, page, tx, ty, scale,
                                           exclude, report, lines)
            pics, panels = _pptx_images(slide, src, page, tx, ty, scale,
                                        lines, exclude, report,
                                        scanned_fallback=scanned_fallback,
                                        spans=spans)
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
        if _is_flattened(page) and not scanned_fallback:
            # exact per-line boxes: grouping merged columns/cells on
            # flattened slides and text drifted from its panel
            from pptx.enum.text import PP_ALIGN as _PA, MSO_ANCHOR as _MA
            for line in lines:
                x0,y0,x1,y1 = line["bbox"]
                w=max(x1-x0,20); h=max(y1-y0,14)
                tb=slide.shapes.add_textbox(PEmu(int(tx(x0-w*0.06)*EMU_PT)),PEmu(int(ty(y0-2)*EMU_PT)),PEmu(int(w*1.12*scale*EMU_PT)),PEmu(int((h+6)*scale*EMU_PT)))
                tb.name="مربع نص"; tf=tb.text_frame; tf.word_wrap=False
                tf.margin_left=tf.margin_right=tf.margin_top=tf.margin_bottom=0
                tf.vertical_anchor=_MA.MIDDLE
                p=tf.paragraphs[0]
                p.alignment=_PA.RIGHT if line["rtl"] else _PA.LEFT
                p._p.get_or_add_pPr().set('rtl','1' if line["rtl"] else '0')
                est=sum(0.20 if ch==" " else 0.38 for ch in line["text"])*line["size"]
                fsize=line["size"]*scale*min(0.98,(w*1.10)/max(est,1))
                sampled=None
                for run in line["runs"]:
                    col=run["color"]
                    if col in ("000000","00000","0"):
                        if sampled is None:
                            sc=_ocr_text_color(page,line["bbox"])
                            sampled=f"{sc:06X}" if sc else "FFD400"
                        col=sampled
                    _pptx_set_run(p.add_run(),run["text"],max(fsize,6),run["bold"],run["italic"],col)
                report["texts"].append(line["text"])
            report["text_boxes"] += len(lines)
        else:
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
    if re.fullmatch(r"0\d+", core): return t, "@"  # codes/phones keep leading zero
    neg=False
    if re.fullmatch(r"\([\d.]+\)", core): core,neg=core[1:-1],True
    cur=re.fullmatch(r"([\$€£]|ج\.م|ر\.س|د\.إ)?(-?[\d.]+)([\$€£]|ج\.م|ر\.س|د\.إ)?", core)
    if cur and (cur.group(1) or cur.group(3)):
        try: return (-float(cur.group(2)) if neg else float(cur.group(2))), '#,##0.00'
        except Exception: pass
    try:
        if core.endswith("%"):
            return float(core[:-1])/100, '0.00%'
        if re.fullmatch(r"-?\d+", core):
            return (-int(core) if neg else int(core)), '#,##0'
        if re.fullmatch(r"-?\d+\.\d+", core):
            return (-float(core) if neg else float(core)), '#,##0.00'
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
    _DRAWINGS_CACHE.clear(); src = _open(pdf_bytes, password); idx = _page_indexes(pages, len(src))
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
        elif _pdfplumber_tables(pdf_bytes, i):
            for rows in _pdfplumber_tables(pdf_bytes, i):
                report["tables"]+=1; ncols=max(len(r) for r in rows)
                # Arabic RTL: reverse visual columns to logical order
                if any(_is_arabic(" ".join(r)) for r in rows): rows=[list(reversed(r+[""]*(ncols-len(r)))) for r in rows]
                for ci in range(ncols):
                    ws.column_dimensions[get_column_letter(ci+1)].width=max(12,min(42,max(len(str(r[ci])) if ci<len(r) else 0 for r in rows)*1.15+4))
                start=row
                for ri,r in enumerate(rows):
                    ws.row_dimensions[row].height=max(20,min(90,18+14*max((len(str(c))//28) for c in r)))
                    for ci,txt in enumerate(r):
                        cell=ws.cell(row=row,column=ci+1); cell.value,fmt=_typed_value(txt)
                        if fmt: cell.number_format=fmt
                        cell.font=Font(name=FONT,size=12,bold=(ri==0)); cell.border=thin
                        cell.alignment=Alignment(horizontal="center",vertical="center",wrap_text=True)
                        if ri==0: cell.fill=PatternFill("solid",fgColor="D9EAD3")
                        if txt: report["texts"].append(txt); report["cells"]+=1
                    row+=1
                ws.freeze_panes=ws.cell(row=start+1,column=1).coordinate
                ws.auto_filter.ref=f"A{start}:{get_column_letter(ncols)}{row-1}"
                row+=1
            row=write_outside(outside,row)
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
            if r.get_area() > 0.92*page.rect.width*page.rect.height:
                continue
            try:
                xl = XLImage(io.BytesIO(_image_bytes(src,img["xref"])))
                xl.width = int(min(r.width, 640)); xl.height = int(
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
