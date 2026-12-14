"""Design-preserving PDF -> DOCX conversion.

Instead of flattening a page into flowing paragraphs, this writer puts every
text span back at its original coordinates as an editable DrawingML text box,
and rebuilds the PDF's vector artwork (with its real opacity) plus faint
watermark text as one page background image. The result keeps headings,
colours, rules, signature lines and the overall page design. Modern DrawingML
is used instead of legacy VML so Word Online and mobile Word can open the file.

For pages without a usable text layer, OCR words are placed at their own boxes
so a scanned page is still editable and still looks like the original.
"""

from __future__ import annotations

from docx import Document
from docx.enum.text import WD_BREAK
from docx.shared import Pt
from PIL import Image
import io
import math
import pymupdf
import unicodedata
import numpy as np

from . import drawing, ocr
from .clean import DEFAULT_FONT
from .docxbuild import embed_fonts, harden_rtl, split_mixed_runs
from .pdftext import (
    ARABIC_RE,
    LETTER_RE,
    mark_tokens,
    needs_ocr,
    rejoin_fragmented_text,
    strip_bidi,
    strip_control_chars,
)


def _arabic_ratio(text: str) -> float:
    letters = LETTER_RE.findall(text)
    if not letters:
        return 0.0
    return len(ARABIC_RE.findall(text)) / len(letters)


def _textbox(para, text, x0, y0, x1, y1, size, bold, italic, color, font,
             highlight=False):
    rtl = _arabic_ratio(text) >= 0.5
    if rtl:
        text = _logical_rtl(text)
    # Latin runs need more spare width in Word (accented characters are wider);
    # wide Arabic boxes wrap and double up in Word-compatible renderers, so
    # keep those tight.
    width = max(x1 - x0 + (40.0 if rtl else 160.0), 60.0)
    left = x1 - width if rtl else x0
    drawing.add_textbox(
        para, text, left, y0, width, max(size * 2.2, 12.0), size,
        bold, italic, color, font, rtl=rtl, highlight=highlight,
    )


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
    transparency that lives in Form XObjects and ExtGState. Office writers put
    background shapes in that form, and `get_drawings()` reports those fills
    as opaque.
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
    """Remove solid text from a rendered page.

    Only the boxes of fully opaque text are touched, so the faint watermark
    survives. Masked pixels are taken from `base` (the vector artwork) rather
    than painted white, so the colour and opacity underneath the text stay.
    Inline images are deliberately left in place so they show through behind
    the transparent text boxes instead of being erased.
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

    Mixing transparent shapes and images in Word is unreliable: a transparent
    PNG can paint white over earlier rules. Rendering every PDF drawing
    together keeps all fills, colours, their opacity and their layering, and
    the faint watermark text is baked into the same image because Word cannot
    give editable text a low opacity.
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
    drawing.add_picture(para, rid, 0, 0, page.rect.width, page.rect.height)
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


# PDF text streams store an Arabic line in visual (left-to-right) run order,
# but each run's characters are already in logical order. Sentence-final
# punctuation therefore arrives before the sentence. Word's bidi renderer can
# only fix it if we move that punctuation back to the end of the logical text.
_TRAILING_IN_PDF = ".\u060c\u061b\u061f!:"


def _logical_rtl(text: str) -> str:
    """Move leading PDF punctuation to the end of an RTL string."""
    s = text.lstrip()
    n = 0
    while n < len(s) and s[n] in _TRAILING_IN_PDF:
        n += 1
    return text if n == 0 or n == len(s) else s[n:].rstrip() + s[:n]


def _is_mixed(text: str) -> bool:
    """True when a span mixes Arabic with digits/Latin or has parentheses."""
    has_arabic = bool(ARABIC_RE.search(text))
    has_other = any(ch.isdigit() or ch.isascii() and ch.isalpha() for ch in text)
    return has_arabic and (has_other or "(" in text or ")" in text)


def _char_class(ch: str) -> str | None:
    if ARABIC_RE.search(ch):
        return "rtl"
    # Accented French letters belong to the same LTR run as plain ASCII.
    # Treating them as punctuation reversed words such as "étranger".
    if ch.isalpha() or ch.isdigit():
        return "ltr"
    # Spaces, slashes, colons and dashes are their own segments. Their x
    # position decides which side of the line they belong to; attaching them
    # to a neighbouring run is what put ":" and "/" on the wrong run.
    return None


_NUMBER_SEPARATORS = frozenset({"/", ".", "-", ":", ",", "%"})


def _merge_number_runs(segments):
    """Keep digit/Latin groups joined by separators in their original order.

    Sorting every segment by x reverses `18642/2026` into `2026/18642`: the
    slash is a neutral segment and the two digit runs are sorted independently.
    A number group must be one run before the directional ordering happens.
    """
    merged: list[tuple[str, float, str | None]] = []
    i = 0
    while i < len(segments):
        text, right, klass = segments[i]
        while (
            i + 2 < len(segments)
            and segments[i + 1][2] is None
            and segments[i + 1][0] in _NUMBER_SEPARATORS
            and segments[i + 2][2] == "ltr"
        ):
            text += segments[i + 1][0] + segments[i + 2][0]
            right = max(right, segments[i + 2][1])
            i += 2
        # A Latin phrase inside an Arabic-majority span must stay one run too.
        # Otherwise RTL sorting reverses "MOCK DOCUMENT - FOR TESTING ONLY".
        # Join only across spaces/hyphens between letters; digit groups have
        # different bidi rules and are handled above.
        while klass == "ltr" and text[-1:].isalpha():
            j = i + 1
            joiner = ""
            while (
                j < len(segments)
                and segments[j][2] is None
                and segments[j][0] in {" ", "-"}
            ):
                joiner += segments[j][0]
                j += 1
            if (
                not joiner
                or j >= len(segments)
                or segments[j][2] != "ltr"
                or not segments[j][0][:1].isalpha()
            ):
                break
            text += joiner + segments[j][0]
            right = max(right, segments[j][1])
            i = j
        merged.append((text, right, klass))
        i += 1
    return merged


def _logical_mixed(chars, rtl: bool = True) -> str:
    """Rebuild one logical-order string from a visual-order mixed span."""
    segments: list[tuple[str, float, str | None]] = []
    current: list[str] = []
    current_class: str | None = None
    right = float("-inf")
    for c in chars:
        ch = unicodedata.normalize("NFKC", strip_bidi(c["c"]))
        if not ch:
            continue
        klass = _char_class(ch)
        x1 = float(c["bbox"][2])
        # Punctuation is never merged: two slashes can sit on opposite sides
        # of an Arabic character even when the PDF stream stores them adjacently.
        if klass is None or klass != current_class:
            if current:
                segments.append(("".join(current), right, current_class))
            current, current_class, right = [ch], klass, x1
        else:
            current.append(ch)
            right = max(right, x1)
    if current:
        segments.append(("".join(current), right, current_class))
    segments = _merge_number_runs(segments)
    # RTL paragraphs run right-to-left; a mostly Latin span stays in the PDF's
    # visual order so its words are not reversed.
    segments.sort(key=lambda item: -item[1] if rtl else item[1])
    parts: list[str] = []
    previous_class: str | None = None
    for text, _, klass in segments:
        if not text:
            continue
        # Two Arabic runs separated by a bidi-neutral mark in the PDF must not
        # become one token (e.g. البند + ( + المطلوب). The same applies at an
        # Arabic/Latin boundary: the PDF often has a wide gap but no space
        # character, which glued "له" and "MOCK" into one word.
        if (
            parts
            and previous_class is not None
            and klass is not None
            and parts[-1][-1:].isalpha()
            and text[:1].isalpha()
            and (previous_class != klass or klass == "rtl")
        ):
            parts.append(" ")
        parts.append(text)
        if klass is not None:
            previous_class = klass
    return "".join(parts)


def _text_spans(para, page, font, traces):
    """Write digital text spans as editable boxes; return (box_count, words)."""
    count = 0
    words: list[str] = []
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
                text = rejoin_fragmented_text(
                    unicodedata.normalize(
                        "NFKC", strip_bidi(strip_control_chars("".join(c["c"] for c in chars)))
                    )
                )
                if not text.strip():
                    continue
                font_name = span["font"].lower()
                bold = bool(
                    span["flags"] & 16
                    or any(h in font_name for h in ("bold", "bd", "black", "heavy"))
                )
                italic = bool(
                    span["flags"] & 2
                    or any(h in font_name for h in ("italic", "oblique"))
                )
                if not _is_mixed(text):
                    _textbox(para, text, *span["bbox"], span["size"], bold,
                             italic, span["color"], font)
                    words.append(text)
                    count += 1
                    continue
                # Dates, case numbers and amounts must stay in one box. Separate
                # directional boxes stop bidi from placing ":" and "/" correctly
                # and made the Arabic run overlap the digits.
                mixed = _logical_mixed(chars, rtl=_arabic_ratio(text) >= 0.5)
                mixed = strip_control_chars(mixed)
                if mixed.strip():
                    _textbox(para, mixed, *span["bbox"], span["size"], bold,
                             italic, span["color"], font)
                    words.append(mixed)
                    count += 1
    return count, words


def _ocr_lines(para, page, font, dpi, lang, psm, faint=None, timeout=180,
               low_out=None, numbers_out=None):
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
    lines = ocr._cluster_lines(primary, dpi, flag_numbers=True)
    kept = []
    count = 0
    words: list[str] = []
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
        uncertain = bool(line.low_words or line.number_words)
        _textbox(
            para, line.text, x0, y0, x1, y1,
            max(7.0, line.size_pt), False, False, 0, font,
            highlight=uncertain,
        )
        kept.append(line)
        words.append(line.text)
        count += 1
    if low_out is not None or numbers_out is not None:
        low_conf, numbers = ocr.low_confidence_words(
            [ocr.Para(lines=kept)], page=page.number + 1
        )
        if low_out is not None:
            low_out.extend(low_conf)
        if numbers_out is not None:
            numbers_out.extend(numbers)
    return count, words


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
    drawing.prepare(doc)
    owned = source is None
    source = source or pymupdf.open(pdf_path)
    text_boxes = 0
    shapes = 0
    ocr_pages = 0
    ocr_fallback = 0
    low_confidence: list[dict] = []
    numbers_ocr: list[dict] = []
    # Per-page source kind and the editable words placed on that page. Used by
    # the CLI to run coverage/number checks per digital/fallback page instead
    # of switching all checks off whenever any page requires OCR (bug BV-05).
    pages_detail: list[dict] = []

    for index, page in enumerate(source):
        pageno = index + 1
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
            page_kind = "ocr"
            try:
                n, page_words = _ocr_lines(
                    para, page, font, dpi, lang, psm,
                    timeout=timeout, low_out=low_confidence,
                    numbers_out=numbers_ocr,
                )
                text_boxes += n
            except ocr.OcrFailure:
                # OCR failed on this page. If the page has an embedded text
                # layer (even fragmented), fall back to it. A truly blank page
                # still raises so no empty DOCX is written.
                if page.get_text("text").strip():
                    ocr_fallback += 1
                    page_kind = "fallback"
                    n, page_words = _text_spans(para, page, font, traces)
                    text_boxes += n
                else:
                    raise
        else:
            page_kind = "digital"
            n, page_words = _text_spans(para, page, font, traces)
            text_boxes += n

        pages_detail.append(
            {
                "page": pageno,
                "kind": page_kind,
                "element_words": page_words,
            }
        )

        if index < len(source) - 1:
            br = doc.add_paragraph()
            br.paragraph_format.space_before = Pt(0)
            br.paragraph_format.space_after = Pt(0)
            br.paragraph_format.line_spacing = Pt(1)
            run = br.add_run()
            run.font.size = Pt(1)
            run.add_break(WD_BREAK.PAGE)

    doc.save(out_path)
    embed_fonts(out_path, font)

    rtl_status = harden_rtl(out_path)
    mixed_status = split_mixed_runs(out_path)

    result = {
        "text_boxes": text_boxes,
        "shapes": shapes,
        "pages": len(source),
        "pages_ocr": ocr_pages,
        "pages_ocr_fallback": ocr_fallback,
        "pages_detail": pages_detail,
        "low_confidence": low_confidence,
        "numbers_ocr": numbers_ocr,
        "mode": "layout",
        "postprocess": [rtl_status, mixed_status],
    }
    if owned:
        source.close()
    return result
