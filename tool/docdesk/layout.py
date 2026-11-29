"""Design-preserving PDF -> DOCX conversion.

Instead of flattening a page into flowing paragraphs, this writer puts every
text span back at its original coordinates as an editable text box, and
rebuilds the PDF's vector artwork (with its real opacity) plus faint watermark
text as one page background image. The result keeps headings, colours, rules,
signature lines and the overall page design.

For pages without a usable text layer, OCR words are placed at their own boxes
so a scanned page is still editable and still looks like the original.
"""

from __future__ import annotations

from lxml import etree
from docx import Document
from docx.enum.text import WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt
from PIL import Image
from itertools import count
import io
import math
import pymupdf
import unicodedata
import numpy as np

from . import ocr
from .clean import DEFAULT_FONT
from .pdftext import (
    ARABIC_RE,
    LETTER_RE,
    mark_tokens,
    needs_ocr,
    strip_bidi,
)

V = "urn:schemas-microsoft-com:vml"
O = "urn:schemas-microsoft-com:office:office"
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

_SHAPE_IDS = count(1000)


def _shape_id() -> str:
    # Word/VML needs unique IDs; reusing one made LibreOffice drop shapes.
    return "_x0000_s%d" % next(_SHAPE_IDS)


def _new_pict(para):
    run = para.add_run()
    run.font.size = Pt(1)
    pict = OxmlElement("w:pict")
    run._r.append(pict)
    st = etree.SubElement(pict, f"{{{V}}}shapetype")
    st.set("id", "_x0000_t202")
    st.set("coordsize", "21600,21600")
    st.set(f"{{{O}}}spt", "202")
    st.set("path", "m,l,21600r21600,l21600,xe")
    etree.SubElement(st, f"{{{V}}}stroke").set("joinstyle", "miter")
    etree.SubElement(st, f"{{{V}}}path").set("gradientshapeok", "t")
    return pict


def _style(x, y, w, h, z) -> str:
    return (
        f"position:absolute;left:{x:.1f}pt;top:{y:.1f}pt;"
        f"width:{w:.1f}pt;height:{h:.1f}pt;z-index:{z};"
        "mso-position-horizontal-relative:page;"
        "mso-position-vertical-relative:page"
    )


def _arabic_ratio(text: str) -> float:
    letters = LETTER_RE.findall(text)
    if not letters:
        return 0.0
    return len(ARABIC_RE.findall(text)) / len(letters)


def _textbox(para, text, x0, y0, x1, y1, size, bold, italic, color, font,
             highlight=False):
    rtl = _arabic_ratio(text) >= 0.5
    # Latin runs need more spare width in Word (accented characters are wider);
    # wide Arabic boxes wrap and double up in LibreOffice, so keep those tight.
    width = max(x1 - x0 + (40.0 if rtl else 160.0), 60.0)
    left = x1 - width if rtl else x0
    pict = _new_pict(para)
    sh = etree.SubElement(pict, f"{{{V}}}shape")
    sh.set("id", _shape_id())
    sh.set("type", "#_x0000_t202")
    sh.set("style", _style(left, y0, width, max(size * 2.2, 12.0), 2))
    sh.set("stroked", "f")
    sh.set("filled", "f")

    tb = etree.SubElement(sh, f"{{{V}}}textbox")
    tb.set("inset", "0,0,0,0")
    tc = etree.SubElement(tb, f"{{{W}}}txbxContent")
    tp = etree.SubElement(tc, f"{{{W}}}p")
    ppr = etree.SubElement(tp, f"{{{W}}}pPr")
    # Schema order matters to Word Online: bidi, spacing, then jc.
    if rtl:
        etree.SubElement(ppr, f"{{{W}}}bidi").set(qn("w:val"), "1")
    spacing = etree.SubElement(ppr, f"{{{W}}}spacing")
    spacing.set(qn("w:before"), "0")
    spacing.set(qn("w:after"), "0")
    spacing.set(qn("w:line"), "240")
    spacing.set(qn("w:lineRule"), "auto")
    jc = etree.SubElement(ppr, f"{{{W}}}jc")
    # With w:bidi, Word/LibreOffice invert the meaning of jc: "right" puts
    # the line at the physical LEFT of the box. "left" is the right-aligned
    # edge we want for RTL, and also the correct value for LTR spans.
    jc.set(qn("w:val"), "left")

    run = etree.SubElement(tp, f"{{{W}}}r")
    rpr = etree.SubElement(run, f"{{{W}}}rPr")
    rf = etree.SubElement(rpr, f"{{{W}}}rFonts")
    for attr in ("ascii", "hAnsi", "cs", "eastAsia"):
        rf.set(qn(f"w:{attr}"), font)
    if bold:
        etree.SubElement(rpr, f"{{{W}}}b")
        etree.SubElement(rpr, f"{{{W}}}bCs")
    if italic:
        etree.SubElement(rpr, f"{{{W}}}i")
        etree.SubElement(rpr, f"{{{W}}}iCs")
    etree.SubElement(rpr, f"{{{W}}}color").set(qn("w:val"), "%06x" % (color & 0xFFFFFF))
    sz = etree.SubElement(rpr, f"{{{W}}}sz")
    sz.set(qn("w:val"), str(int(round(size * 2))))
    szcs = etree.SubElement(rpr, f"{{{W}}}szCs")
    szcs.set(qn("w:val"), str(int(round(size * 2))))
    if highlight:
        # A reviewer must see which words OCR guessed. Highlight is visible in
        # Word and LibreOffice and survives further editing.
        etree.SubElement(rpr, f"{{{W}}}highlight").set(qn("w:val"), "yellow")
    if rtl:
        etree.SubElement(rpr, f"{{{W}}}rtl").set(qn("w:val"), "1")
    t = etree.SubElement(run, f"{{{W}}}t")
    if text != text.strip():
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    t.text = text


def _color_tuple(value) -> tuple[float, float, float]:
    if value is None:
        return (0.0, 0.0, 0.0)
    if isinstance(value, (tuple, list)):
        return tuple(value[:3])
    return (((value >> 16) & 255) / 255, ((value >> 8) & 255) / 255, (value & 255) / 255)


def _stroke(parent, value, weight):
    st = etree.SubElement(parent, f"{{{V}}}stroke")
    st.set("color", "#%02x%02x%02x" % tuple(int(v * 255) for v in _color_tuple(value)))
    st.set("weight", "%.2fpt" % (weight or 1.0))


def _line(para, x0, y0, x1, y1, color, weight):
    pict = _new_pict(para)
    ln = etree.SubElement(pict, f"{{{V}}}line")
    ln.set("id", _shape_id())
    ln.set("style", "position:absolute;z-index:1;mso-position-horizontal-relative:page;mso-position-vertical-relative:page")
    ln.set("from", f"{x0:.1f}pt,{y0:.1f}pt")
    ln.set("to", f"{x1:.1f}pt,{y1:.1f}pt")
    ln.set("stroked", "t")
    _stroke(ln, color, weight)


def _rect(para, x0, y0, x1, y1, color=None, weight=None, fill=None):
    pict = _new_pict(para)
    rect = etree.SubElement(pict, f"{{{V}}}rect")
    rect.set("id", _shape_id())
    rect.set("style", _style(x0, y0, x1 - x0, y1 - y0, 1))
    if fill is not None:
        rect.set("filled", "t")
        etree.SubElement(rect, f"{{{V}}}fill").set(
            "color", "#%02x%02x%02x" % tuple(int(v * 255) for v in _color_tuple(fill))
        )
    else:
        rect.set("filled", "f")
    if color is not None:
        rect.set("stroked", "t")
        _stroke(rect, color, weight)
    else:
        rect.set("stroked", "f")


def _setup(doc: Document, page: pymupdf.Page):
    sec = doc.sections[0]
    sec.page_width = Pt(page.rect.width)
    sec.page_height = Pt(page.rect.height)
    for side in ("left_margin", "right_margin", "top_margin", "bottom_margin"):
        setattr(sec, side, Pt(0))
    sec.header_distance = Pt(0)
    sec.footer_distance = Pt(0)


def _page_para(doc):
    par = doc.add_paragraph()
    par.paragraph_format.space_before = Pt(0)
    par.paragraph_format.space_after = Pt(0)
    par.paragraph_format.line_spacing = Pt(1)
    run = par.add_run("")
    run.font.size = Pt(1)
    return par


FAINT_OPACITY = 0.5


def _traces(page) -> list[tuple[pymupdf.Rect, float, str]]:
    """Every text span on the page: its box, the opacity it was drawn at, text."""
    traces = []
    for tr in page.get_texttrace():
        text = "".join(chr(c[0]) for c in tr.get("chars", ()))
        traces.append((pymupdf.Rect(tr["bbox"]), float(tr.get("opacity", 1.0)), text))
    return traces


def _trace_opacity(bbox, traces) -> float:
    """Opacity of the trace that actually belongs to `bbox`.

    A large diagonal watermark overlaps body spans more than their own trace
    does, so picking the largest overlap silently bakes body text into the
    background. Match on relative size first: the trace closest to the span's
    own box is the same run of text. RTL boxes still differ slightly, hence the
    ratio check instead of an exact box match.
    """
    rect = pymupdf.Rect(bbox)
    span_area = max(rect.width, 0.1) * max(rect.height, 0.1)
    cands = []
    for trect, opacity, _text in traces:
        inter = rect & trect
        area = max(0.0, inter.x1 - inter.x0) * max(0.0, inter.y1 - inter.y0)
        t_area = max(trect.width, 0.1) * max(trect.height, 0.1)
        if area / min(span_area, t_area) >= 0.5:
            cands.append((t_area, area / span_area, opacity))
    if not cands:
        return 1.0
    cands.sort(key=lambda c: (abs(c[0] - span_area) / span_area, -c[1]))
    return cands[0][2]


def _render(page, scale: int = 3) -> Image.Image:
    # alpha=False composites over the white page Word shows behind the image
    # and avoids MuPDF's premultiplied alpha samples being written to PNG as
    # if they were straight alpha, which darkens every faint colour.
    pix = page.get_pixmap(matrix=pymupdf.Matrix(scale, scale), alpha=False)
    return Image.frombytes("RGB", (pix.width, pix.height), pix.samples)


def _render_drawings(page, drawings, scale: int = 3) -> Image.Image:
    """Render only the vector artwork, keeping each shape's real opacity."""
    tmp = pymupdf.open()
    out = tmp.new_page(width=page.rect.width, height=page.rect.height)
    for dr in drawings:
        if dr.get("color") is None and dr.get("fill") is None:
            continue  # clip path: it paints nothing on its own
        sh = out.new_shape()
        for item in dr["items"]:
            if item[0] == "l":
                sh.draw_line(item[1], item[2])
            elif item[0] == "c":
                sh.draw_bezier(item[1], item[2], item[3], item[4])
            elif item[0] == "re":
                sh.draw_rect(item[1])
            elif item[0] == "qu":
                sh.draw_quad(item[1])
        sh.finish(
            color=dr.get("color"),
            fill=dr.get("fill"),
            width=dr.get("width") or 1,
            fill_opacity=1.0 if dr.get("fill_opacity") is None else dr["fill_opacity"],
            stroke_opacity=1.0
            if dr.get("stroke_opacity") is None
            else dr["stroke_opacity"],
            even_odd=bool(dr.get("even_odd")),
            dashes=dr.get("dashes"),
            lineCap=dr.get("lineCap") or 0,
            lineJoin=dr.get("lineJoin") or 0,
        )
        sh.commit()
    return _render(out, scale)


def _base_render(page, scale: int = 3) -> Image.Image:
    """Render the page with text and raster images removed, line art kept.

    Rendering the real page (instead of redrawing `get_drawings()`) keeps the
    transparency that lives in Form XObjects and ExtGState. LibreOffice writes
    DOCX shapes that way, and `get_drawings()` reports those fills as opaque.
    """
    tmp = pymupdf.open()
    tmp.insert_pdf(page.parent, from_page=page.number, to_page=page.number)
    work = tmp[0]
    touched = False
    for block in work.get_text("rawdict")["blocks"]:
        if block["type"] != 0:
            continue
        for line in block["lines"]:
            for span in line["spans"]:
                work.add_redact_annot(pymupdf.Rect(span["bbox"]))
                touched = True
    for info in work.get_image_info():
        work.add_redact_annot(pymupdf.Rect(info["bbox"]))
        touched = True
    if touched:
        try:
            ok = work.apply_redactions(
                images=pymupdf.PDF_REDACT_IMAGE_REMOVE,
                graphics=pymupdf.PDF_REDACT_LINE_ART_NONE,
                text=pymupdf.PDF_REDACT_TEXT_REMOVE,
            )
        except Exception:
            ok = False
        if not ok:
            return _render_drawings(page, page.get_drawings(), scale)
    return _render(work, scale)


def _fill_mask(mask, bbox, scale: int) -> None:
    h, w = mask.shape
    x0 = max(0, int(bbox[0] * scale))
    y0 = max(0, int(bbox[1] * scale))
    x1 = min(w, int(math.ceil(bbox[2] * scale)))
    y1 = min(h, int(math.ceil(bbox[3] * scale)))
    if x1 > x0 and y1 > y0:
        mask[y0:y1, x0:x1] = True


def _erase_opaque_text(full, base, page, traces, scale: int = 3) -> Image.Image:
    """Remove solid text and raster images from a rendered page.

    Only the boxes of fully opaque text are touched, so the faint watermark
    survives. Masked pixels are taken from `base` (the vector artwork) rather
    than painted white, so the colour and opacity underneath the text stay.
    """
    if base.size != full.size:
        base = base.resize(full.size)
    arr = np.array(full)
    base_arr = np.array(base)
    mask = np.zeros(arr.shape[:2], dtype=bool)
    for block in page.get_text("rawdict")["blocks"]:
        if block["type"] != 0:
            continue
        for line in block["lines"]:
            for span in line["spans"]:
                if _trace_opacity(span["bbox"], traces) < FAINT_OPACITY:
                    continue
                for c in span["chars"]:
                    _fill_mask(mask, c["bbox"], scale)
    for info in page.get_image_info():
        _fill_mask(mask, info["bbox"], scale)
    if not mask.any():
        return full
    # Only replace pixels that actually differ from the artwork; a faint mark
    # crossing a text line then stays instead of leaving a rectangular hole.
    diff = np.abs(arr.astype(np.int16) - base_arr.astype(np.int16)).max(axis=2)
    mask &= diff > 6
    arr[mask] = base_arr[mask]
    return Image.fromarray(arr)


def _draw_background(doc, para, page, traces):
    """Rasterise the graphic layer and faint text as one page background.

    Word/VML has no reliable transparency or z-order for mixed shapes and
    images: a transparent PNG can paint white over earlier rules. Rendering
    every PDF drawing together keeps all fills, colours, their opacity and
    their layering, and the faint watermark text is baked into the same image
    because Word cannot give editable text a low opacity.
    """
    drawings = page.get_drawings()
    faint = any(opacity < FAINT_OPACITY for _rect, opacity, _text in traces)
    if not drawings and not faint:
        return 0
    scale = 3
    img = _render(page, scale)
    base = _base_render(page, scale)
    img = _erase_opaque_text(img, base, page, traces, scale)
    buf = io.BytesIO()
    img.save(buf, "PNG")
    rid, _ = doc.part.get_or_add_image(buf)
    pict = _new_pict(para)
    sh = etree.SubElement(pict, f"{{{V}}}shape")
    sh.set("id", _shape_id())
    sh.set("style", _style(0, 0, page.rect.width, page.rect.height, -1))
    sh.set("stroked", "f")
    etree.SubElement(sh, f"{{{V}}}imagedata").set(qn("r:id"), rid)
    return len(drawings)


def _faint_regions(page):
    """Faint traces as (box in PDF points, set of whole-word tokens)."""
    regions = []
    for rect, opacity, text in _traces(page):
        if opacity >= FAINT_OPACITY:
            continue
        marks = mark_tokens(text)
        if marks:
            regions.append((rect, marks))
    return regions


def _is_mixed(text: str) -> bool:
    """True when a span mixes Arabic with digits/Latin or has parentheses."""
    has_arabic = bool(ARABIC_RE.search(text))
    has_other = any(ch.isdigit() or ch.isascii() and ch.isalpha() for ch in text)
    return has_arabic and (has_other or "(" in text or ")" in text)


def _runs(chars):
    """Split PDF characters into directional runs with their own boxes."""
    current = []
    for c in chars:
        ch = unicodedata.normalize("NFKC", c["c"])
        if ch in "()":
            if current:
                yield current
                current = []
            yield [c]
            continue
        arabic = bool(ARABIC_RE.search(ch))
        other = ch.isdigit() or (ch.isascii() and ch.isalpha())
        klass = "rtl" if arabic else ("ltr" if other else None)
        if klass is None and current:
            klass = current[0][1]
        if current and klass != current[0][1]:
            yield current
            current = []
        current.append((c, klass))
    if current:
        yield current


def _text_spans(para, page, font, traces):
    count = 0
    for block in page.get_text("rawdict")["blocks"]:
        if block["type"] != 0:
            continue
        for line in block["lines"]:
            for span in line["spans"]:
                # Faint text is already baked into the background image; a
                # solid editable box on top would make the mark far darker.
                if _trace_opacity(span["bbox"], traces) < FAINT_OPACITY:
                    continue
                chars = [c for c in span["chars"] if c["c"].strip() or c["c"] == " "]
                if not chars:
                    continue
                text = unicodedata.normalize("NFKC", strip_bidi("".join(c["c"] for c in chars)))
                if not text.strip():
                    continue
                bold = bool(span["flags"] & 16 or "Bold" in span["font"])
                italic = bool(span["flags"] & 2)
                if not _is_mixed(text):
                    _textbox(para, text, *span["bbox"], span["size"], bold,
                             italic, span["color"], font)
                    count += 1
                    continue
                for run in _runs(span["chars"]):
                    run_chars = [item[0] if isinstance(item, tuple) and len(item) == 2 else item
                                 for item in run]
                    rtext = unicodedata.normalize("NFKC", "".join(c["c"] for c in run_chars))
                    if not rtext.strip():
                        continue
                    x0 = min(c["bbox"][0] for c in run_chars)
                    y0 = min(c["bbox"][1] for c in run_chars)
                    x1 = max(c["bbox"][2] for c in run_chars)
                    y1 = max(c["bbox"][3] for c in run_chars)
                    _textbox(para, rtext, x0, y0, x1, y1, span["size"], bold,
                             italic, span["color"], font)
                    count += 1
    return count


def _ocr_lines(para, page, font, dpi, lang, psm, faint=None, timeout=180,
               low_out=None):
    """Place one editable text box per OCR line, not per word."""
    image = ocr.render(page, dpi)
    primary = ocr._words(image, lang, psm, timeout=timeout)
    if ocr._has_lang("eng"):
        secondary = ocr._words(image, "ara+eng", psm, timeout=timeout)
        primary = ocr._merge_passes(primary, secondary)
    if not primary:
        raise ocr.OcrFailure("OCR produced no words; refusing to write an empty page")
    if faint is None:
        faint = _faint_regions(page)
    scale = 72.0 / dpi
    # Drop watermark words before clustering. Filtering whole lines after
    # clustering could remove a normal line that happens to contain one word
    # shared with the watermark.
    primary = [
        w for w in primary
        if not ocr._is_faint_word(
            (
                w["x0"] * scale, w["y0"] * scale,
                w["x1"] * scale, w["y1"] * scale,
            ),
            w["text"],
            faint,
        )
    ]
    if not primary:
        raise ocr.OcrFailure("OCR produced no words; refusing to write an empty page")
    lines = ocr._cluster_lines(primary, dpi)
    kept = []
    count = 0
    for line in lines:
        # A watermark is faint, but OCR still reads it; writing it back as a
        # solid box is what made scanned marks look darker than the original.
        # Match position + whole word, never 70%-letter overlap: that rule
        # deleted real body words such as مدني and وأربعين.
        # line.bbox is in image pixels; convert once to PDF points. Faint
        # trace boxes are already in PDF points, so do not scale again here.
        x0, y0, x1, y1 = (v * scale for v in line.bbox)
        cx, cy = (x0 + x1) / 2, (y0 + y1) / 2
        if faint and ocr._is_faint_word((cx, cy, cx, cy), line.text, faint):
            continue
        uncertain = bool(line.low_words)
        _textbox(
            para, line.text, x0, y0, x1, y1,
            max(7.0, line.size_pt), False, False, 0, font,
            highlight=uncertain,
        )
        kept.append(line)
        count += 1
    if low_out is not None:
        low_out.extend(ocr.low_confidence_words([ocr.Para(lines=kept)]))
    return count


def build_layout(
    pdf_path: str,
    out_path: str,
    font: str = DEFAULT_FONT,
    dpi: int = 300,
    lang: str = "ara",
    psm: int = 3,
    force_ocr: bool = False,
    no_ocr: bool = False,
    source: pymupdf.Document | None = None,
    timeout: int = 180,
) -> dict:
    doc = Document()
    owned = source is None
    source = source or pymupdf.open(pdf_path)
    text_boxes = 0
    shapes = 0
    ocr_pages = 0
    low_confidence: list[dict] = []

    for index, page in enumerate(source):
        if index == 0:
            _setup(doc, page)
        elif not page.rect == source[0].rect:
            # Different page size: start a new section.
            sec = doc.add_section()
            sec.page_width = Pt(page.rect.width)
            sec.page_height = Pt(page.rect.height)
            for side in ("left_margin", "right_margin", "top_margin", "bottom_margin"):
                setattr(sec, side, Pt(0))

        traces = _traces(page)
        para = _page_para(doc)
        shapes += _draw_background(doc, para, page, traces)
        flag, _reason = needs_ocr(page.get_text("text"))
        if force_ocr:
            flag = True
        if no_ocr:
            flag = False
        if flag:
            ocr_pages += 1
            text_boxes += _ocr_lines(
                para, page, font, dpi, lang, psm,
                timeout=timeout, low_out=low_confidence,
            )
        else:
            text_boxes += _text_spans(para, page, font, traces)

        if index < len(source) - 1:
            br = doc.add_paragraph()
            br.paragraph_format.space_before = Pt(0)
            br.paragraph_format.space_after = Pt(0)
            br.paragraph_format.line_spacing = Pt(1)
            run = br.add_run()
            run.font.size = Pt(1)
            run.add_break(WD_BREAK.PAGE)

    doc.save(out_path)
    result = {
        "text_boxes": text_boxes,
        "shapes": shapes,
        "pages": len(source),
        "pages_ocr": ocr_pages,
        "low_confidence": low_confidence,
        "mode": "layout",
    }
    if owned:
        source.close()
    return result
