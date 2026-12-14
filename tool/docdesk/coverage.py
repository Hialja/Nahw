"""Editable-word coverage and review reports.

A rendered page can look perfect while most of its words are baked into a
background image. This module measures the only thing that matters for an
editable delivery: did the words survive as editable DOCX text?
"""

from __future__ import annotations

import json
import re
import unicodedata
from collections import Counter
from pathlib import Path

import pymupdf
from docx import Document
from docx.oxml.ns import qn

from .layout import FAINT_OPACITY, _trace_opacity, _traces
from .pdftext import (
    mark_tokens,
    normalise_token as normalise,
    rejoin_fragmented_text,
    split_tokens,
    strip_bidi,
)


def _faint_word(bbox, word: str, traces) -> bool:
    """True when this word belongs to a faint text trace.

    Position alone is not enough: a huge diagonal watermark overlaps ordinary
    body words. The trace text must also contain the word. This is the reverse
    of the bug that made body text uneditable in layout mode.
    """
    rect = pymupdf.Rect(bbox)
    centre = (rect.x0 + rect.x1) / 2, (rect.y0 + rect.y1) / 2
    keys = {normalise(t) for t in split_tokens([word])}
    keys.discard("")
    if not keys:
        return False
    for trect, opacity, text in traces:
        if opacity >= FAINT_OPACITY:
            continue
        marks = mark_tokens(text)
        # All tokens of this PDF word must belong to the mark. An intersection
        # would exclude a real word such as "نموذج" merely because it shares
        # one token with a long watermark.
        if not marks or not keys <= marks:
            continue
        if trect.x0 <= centre[0] <= trect.x1 and trect.y0 <= centre[1] <= trect.y1:
            return True
    return False


def _page_source_words(page: pymupdf.Page, skip_faint: bool = True) -> list[str]:
    """Words in one page's text layer, excluding faint watermark text.

    Used by :func:`source_words` and by per-page coverage checks (bug BV-05),
    which need to compare a digital page's source words against that same
    page's editable output even when other pages in the document required OCR.
    """
    words: list[str] = []
    traces = _traces(page) if skip_faint else []
    for block in page.get_text("rawdict")["blocks"]:
        if block["type"] != 0:
            continue
        for line in block["lines"]:
            for span in line["spans"]:
                bbox = span["bbox"]
                raw_text = "".join(c["c"] for c in span["chars"])
                if not raw_text.strip():
                    continue
                if skip_faint and (
                    _faint_word(bbox, raw_text, traces)
                    or _trace_opacity(bbox, traces) < FAINT_OPACITY
                ):
                    continue
                text = rejoin_fragmented_text(
                    unicodedata.normalize("NFKC", strip_bidi(raw_text))
                )
                words.extend(split_tokens([text]))
    return words


def source_words(doc: pymupdf.Document, skip_faint: bool = True) -> list[str]:
    """Words in the PDF text layer, excluding faint watermark text.

    Fragmented Arabic text layers store each glyph as a separate spaced token;
    those letters are rejoined into words so the source word list matches the
    editable DOCX output word-for-word.
    """
    words: list[str] = []
    for page in doc:
        words.extend(_page_source_words(page, skip_faint))
    return words


def docx_words(path: str | Path) -> list[str]:
    """Every editable word in a DOCX, including DrawingML text boxes and tables."""
    doc = Document(str(path))
    parts: list[str] = [p.text for p in doc.paragraphs]
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                parts.extend(p.text for p in cell.paragraphs)
    for tc in doc.element.body.iter(qn("w:txbxContent")):
        parts.append("".join(t.text or "" for t in tc.iter(qn("w:t"))))
    words: list[str] = []
    for part in parts:
        words.extend(split_tokens([part]))
    return words


NUMBER_GROUP_RE = re.compile(r"\d+(?:[/.\-:,]\d+)+")


def source_number_groups(doc: pymupdf.Document) -> list[str]:
    """Whole number groups in PDF reading order."""
    groups: list[str] = []
    for page in doc:
        groups.extend(NUMBER_GROUP_RE.findall(page.get_text("text")))
    return groups


def docx_number_groups(path: str | Path) -> list[str]:
    """Whole number groups, read per paragraph or text box.

    Joining every w:t in document.xml glues adjacent boxes into
    `48,50048,500`; number groups must be measured one paragraph at a time.
    """
    doc = Document(str(path))
    boxes = list(doc.element.body.iter(qn("w:txbxContent")))
    paragraphs = (
        [p for box in boxes for p in box.iter(qn("w:p"))]
        if boxes
        else list(doc.element.body.iter(qn("w:p")))
    )
    groups: list[str] = []
    for para in paragraphs:
        text = "".join(t.text or "" for t in para.iter(qn("w:t")))
        groups.extend(NUMBER_GROUP_RE.findall(text))
    return groups


def compare_number_groups(source: list[str], editable: list[str]) -> dict:
    """Order-sensitive number check that unordered word coverage misses."""
    src = Counter(source)
    got = Counter(editable)
    missing = src - got
    extra = got - src
    return {
        "status": "pass" if not missing and not extra else "fail",
        "source_count": sum(src.values()),
        "editable_count": sum(got.values()),
        "missing": [group for group, _ in missing.most_common()],
        "extra": [group for group, _ in extra.most_common()],
    }


def measure(source: list[str], editable: list[str]) -> dict:
    # Split script/digit runs first: PyMuPDF emits "نوفمبر24" as one word while
    # the DOCX correctly holds two boxes. Keep single digits: dropping them
    # would hide exactly the numeric errors this report exists to catch.
    src = Counter(n for t in split_tokens(source) if (n := normalise(t)))
    got = Counter(n for t in split_tokens(editable) if (n := normalise(t)))
    total = sum(src.values())
    matched = sum((src & got).values())
    missing = src - got
    return {
        "source_words": total,
        "editable_words": sum(got.values()),
        "matched_words": matched,
        "coverage": round(100.0 * matched / total, 2) if total else 100.0,
        "missing_count": sum(missing.values()),
        "missing_words": [w for w, _ in missing.most_common(50)],
    }


def write_report(
    path: str | Path,
    coverage: dict,
    *,
    low_confidence: list[dict] | None = None,
    numbers: list[str] | None = None,
    number_groups: dict | None = None,
    pages: int | None = None,
    mode: str | None = None,
    postprocess: list[dict] | None = None,
    review_required: bool = False,
    numbers_ocr: list[dict] | None = None,
) -> dict:
    """Write one JSON review report next to the converted file."""
    report = {
        "coverage": coverage,
        "number_groups": number_groups or {},
        "low_confidence": low_confidence or [],
        "numbers": numbers or [],
        "pages": pages,
        "mode": mode,
        "postprocess": postprocess or [],
        "review_required": review_required,
        "numbers_ocr": numbers_ocr or [],
    }
    Path(path).write_text(
        json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    return report
