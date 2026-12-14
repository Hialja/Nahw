"""Page rendering, OCR, and layout reconstruction.

The OCR engine returns words with boxes. We rebuild the page as a list of
ordered elements (paragraphs and tables) so the DOCX writer can emit them
in visual order.

Two OCR passes are merged: `ara` is accurate for Arabic but hallucinates
Latin text, while `ara+eng` reads Latin correctly and mangles some Arabic.
Each word is taken from the pass that actually recognised its script.
"""

from __future__ import annotations

import os
import re
import statistics
import unicodedata
from dataclasses import dataclass, field
from functools import lru_cache
from pathlib import Path
from typing import Iterable

import pymupdf
import pytesseract
from PIL import Image
from pytesseract import Output

from .pdftext import (
    ARABIC_RE,
    LETTER_RE,
    _is_single_arabic,
    clean_text,
    mark_tokens,
    normalise_token,
    split_tokens,
    strip_bidi,
    tidy_line_spacing,
)


class OcrFailure(Exception):
    """A page produced no usable OCR output; callers must fail loudly."""

# A word box measures the ink, not the em square: Arabic glyphs without
# diacritics sit well inside the line height. Calibrated against 12 pt text
# rendered at 300 dpi.
GLYPH_HEIGHT_TO_PT = 1.25

# Only sentence-final punctuation ends a paragraph. Arabic uses «،» and «؛»
# freely at the end of a line, so they must not break the block.
TERMINAL = ".؟!:"


@dataclass
class Line:
    text: str
    bbox: tuple[float, float, float, float]
    size_pt: float
    confidence: float | None = None
    low_words: list[str] = field(default_factory=list)
    standalone: bool = False
    # Per-word OCR records (text, confidence, bbox) and the tokens that contain
    # a digit. number_words is only filled for OCR pages (flag_numbers=True), so
    # digital PDFs never ask the reviewer to re-check their numbers.
    words: list[dict] = field(default_factory=list)
    number_words: list[str] = field(default_factory=list)


@dataclass
class Para:
    lines: list[Line] = field(default_factory=list)

    @property
    def bbox(self) -> tuple[float, float, float, float]:
        return union([ln.bbox for ln in self.lines])

    @property
    def text(self) -> str:
        return " ".join(ln.text for ln in self.lines)

    @property
    def size_pt(self) -> float:
        return statistics.median(ln.size_pt for ln in self.lines)


@dataclass
class Table:
    rows: list[list[str]]
    bbox: tuple[float, float, float, float]
    # OCR tables only: cell texts to highlight and the report entries for them.
    flagged_cells: list[str] = field(default_factory=list)
    number_flags: list[dict] = field(default_factory=list)


Element = Para | Table


def union(boxes: Iterable[tuple[float, float, float, float]]):
    boxes = list(boxes)
    return (
        min(b[0] for b in boxes),
        min(b[1] for b in boxes),
        max(b[2] for b in boxes),
        max(b[3] for b in boxes),
    )


def _rtl(text: str) -> bool:
    letters = LETTER_RE.findall(text)
    if not letters:
        return True
    return len(ARABIC_RE.findall(text)) / len(letters) >= 0.5


def render(page: pymupdf.Page, dpi: int) -> Image.Image:
    pix = page.get_pixmap(dpi=dpi, colorspace=pymupdf.csRGB, alpha=False)
    return Image.frombytes("RGB", (pix.width, pix.height), pix.samples)


def _center(w: dict) -> tuple[float, float]:
    return ((w["x0"] + w["x1"]) / 2, (w["y0"] + w["y1"]) / 2)


_ARABIC_INDIC_TO_WESTERN = str.maketrans("٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹", "01234567890123456789")
_WESTERN_TO_ARABIC_INDIC = str.maketrans("0123456789", "٠١٢٣٤٥٦٧٨٩")
_EASTERN_DIGITS = "٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹"


def unify_digit_script(text: str) -> str:
    """Make one token use one digit script.

    A single number never mixes 2026 and ٢٠٢٦ digits, so a token that does is an
    OCR slip ("101٠"). The minority digits are converted to the majority script
    (Western on a tie). Tokens that use one script are returned unchanged.
    """
    eastern = sum(ch in _EASTERN_DIGITS for ch in text)
    western = sum("0" <= ch <= "9" for ch in text)
    if not eastern or not western:
        return text
    if eastern > western:
        return text.translate(_WESTERN_TO_ARABIC_INDIC)
    return text.translate(_ARABIC_INDIC_TO_WESTERN)


def _words(image: Image.Image, lang: str, psm: int, timeout: int = 180) -> list[dict]:
    try:
        data = pytesseract.image_to_data(
            image,
            lang=lang,
            config=f"--psm {psm}",
            output_type=Output.DICT,
            timeout=timeout,
        )
    except pytesseract.TesseractError as exc:
        raise OcrFailure(
            f"Tesseract could not read the page ({exc}). "
            "Check that the language models are installed and TESSDATA_PREFIX "
            "points to a folder containing ara.traineddata."
        ) from exc
    words = []
    for i, raw in enumerate(data["text"]):
        text = unify_digit_script(strip_bidi((raw or "").strip()))
        if not text:
            continue
        try:
            conf = float(data["conf"][i])
        except (TypeError, ValueError):
            conf = -1
        x, y, w, h = (data[k][i] for k in ("left", "top", "width", "height"))
        # Low-confidence words are kept, not dropped. The writer highlights
        # them so a reviewer can see exactly where OCR is unsure.
        words.append(
            {
                "text": text,
                "x0": x,
                "y0": y,
                "x1": x + w,
                "y1": y + h,
                "confidence": conf,
            }
        )
    return words


@lru_cache(maxsize=1)
def _available_languages() -> set[str]:
    """Languages Tesseract actually reports, including system installations."""
    try:
        return set(pytesseract.get_languages(config=""))
    except pytesseract.TesseractError:
        return set()


def _has_lang(name: str) -> bool:
    prefix = os.environ.get("TESSDATA_PREFIX")
    if prefix and (Path(prefix) / f"{name}.traineddata").exists():
        return True
    return name in _available_languages()


def require_languages(langs: tuple[str, ...] = ("ara",)) -> None:
    """Fail before conversion if a Tesseract model is missing."""
    missing = [lang for lang in langs if not _has_lang(lang)]
    if missing:
        raise OcrFailure(
            f"Tesseract language data missing: {', '.join(missing)}. "
            "Set TESSDATA_PREFIX to a folder containing ara.traineddata or run "
            "download-tessdata.sh."
        )


LATIN_TOKEN_RE = re.compile(r"^[A-Za-zÀ-ÿ0-9/().,\-]+$")
LATIN_STOPWORDS = {
    "de", "la", "le", "les", "las", "du", "des", "el", "il", "un", "une",
    "et", "and", "the", "of", "in", "to", "for", "der", "die", "das",
}


def _credible_latin(text: str) -> bool:
    """Reject the short function words and stray glyphs that the mixed pass
    hallucinates in the middle of Arabic sentences."""
    if not LATIN_TOKEN_RE.match(text):
        return False
    letters = [c for c in text if c.isalpha()]
    if len(letters) < 2:
        return False
    if text.lower() in LATIN_STOPWORDS:
        return False
    if any(c.isdigit() for c in text) or any(c.isupper() for c in text):
        return True
    return len(letters) >= 3


def _credible_arabic(text: str) -> bool:
    return len(ARABIC_RE.findall(text)) >= 2


def _merge_passes(primary: list[dict], secondary: list[dict]) -> list[dict]:
    """Keep Arabic from `primary`, take Latin from `secondary`.

    A single token in `primary` often covers a whole Latin run, because the
    Arabic model reads parentheses and digits as one blob. Overlapping
    secondary tokens are therefore collected and rejoined.

    Tokens that only `secondary` saw are deliberately dropped: on Arabic text
    that pass invents short Latin words ("Ll" for "أمّا"), and injecting them
    corrupts otherwise correct sentences.
    """
    out = [dict(w) for w in primary]
    groups: dict[int, list[dict]] = {}

    for s in secondary:
        sx, sy = _center(s)
        best, best_d = None, None
        for i, p in enumerate(primary):
            px, py = _center(p)
            d = abs(px - sx) + abs(py - sy)
            if best_d is None or d < best_d:
                best, best_d = i, d
        tol = max(s["x1"] - s["x0"], s["y1"] - s["y0"]) * 0.75
        if best is not None and best_d is not None and best_d <= tol:
            groups.setdefault(best, []).append(s)

    for idx, ws in groups.items():
        p = primary[idx]
        if len(ARABIC_RE.findall(p["text"])) > 1:
            continue
        # A pure number is almost certainly right. The Latin pass tends to
        # swallow neighbouring table codes into it, so it may only take over
        # when it found a real word (not a two-letter abbreviation).
        if all(c.isdigit() or c in ".,/-" for c in p["text"]):
            tokens = [w["text"] for w in ws if LATIN_TOKEN_RE.match(w["text"])]
            if not any(len([c for c in t if c.isalpha()]) >= 3 for t in tokens):
                continue
        if not any(_credible_latin(w["text"]) for w in ws):
            continue

        # extend along the row so the rest of the Latin run is not cut off
        h = p["y1"] - p["y0"]
        lo, hi = min(w["x0"] for w in ws), max(w["x1"] for w in ws)
        grown = True
        while grown:
            grown = False
            for s in secondary:
                if s in ws or not _credible_latin(s["text"]):
                    continue
                cy = (s["y0"] + s["y1"]) / 2
                if not (p["y0"] - h * 0.5 <= cy <= p["y1"] + h * 0.5):
                    continue
                gap = max(lo - s["x1"], s["x0"] - hi, 0)
                if gap <= h * 1.5:
                    ws.append(s)
                    lo, hi = min(lo, s["x0"]), max(hi, s["x1"])
                    grown = True

        ws.sort(key=lambda w: w["x0"])
        text = " ".join(w["text"] for w in ws if LATIN_TOKEN_RE.match(w["text"]))
        if text:
            out[idx] = {**p, "text": text}

    return out


def _gap(a: dict, b: dict) -> float:
    """Horizontal whitespace between two word boxes."""
    return max(0.0, max(a["x0"], b["x0"]) - min(a["x1"], b["x1"]))


def _order_row(row: list[dict]) -> list[dict]:
    """Put words in logical order.

    An RTL line reads right-to-left, so it is sorted by descending x. A Latin
    run embedded in it must keep its own left-to-right order, so contiguous
    Latin tokens are reversed back. A number next to Arabic stays in the RTL
    flow (`صفحة 1`), while a number tight against a Latin word joins that Latin
    run (`Dossier n° 2026/0457`).
    """
    sample = " ".join(w["text"] for w in row)
    if not _rtl(sample):
        return sorted(row, key=lambda w: w["x0"])

    ordered = sorted(row, key=lambda w: -w["x0"])
    classes: list[str] = []
    for word in ordered:
        if ARABIC_RE.search(word["text"]):
            classes.append("rtl")
        elif re.search(r"[A-Za-z]", word["text"]):
            classes.append("ltr")
        else:
            classes.append("num")

    h = statistics.median(w["y1"] - w["y0"] for w in ordered) or 10.0
    for i, cls in enumerate(classes):
        if cls != "num":
            continue
        left = i - 1
        while left >= 0 and classes[left] == "num":
            left -= 1
        right = i + 1
        while right < len(ordered) and classes[right] == "num":
            right += 1
        left_gap = _gap(ordered[left], ordered[i]) if left >= 0 else float("inf")
        right_gap = _gap(ordered[i], ordered[right]) if right < len(ordered) else float("inf")
        nearest = left if left_gap <= right_gap else right
        if (
            0 <= nearest < len(ordered)
            and classes[nearest] == "ltr"
            and min(left_gap, right_gap) <= h * 0.75
        ):
            classes[i] = "ltr"
        else:
            classes[i] = "rtl"

    out: list[dict] = []
    i = 0
    while i < len(ordered):
        if classes[i] == "ltr":
            j = i
            while j < len(ordered) and classes[j] == "ltr":
                j += 1
            out.extend(reversed(ordered[i:j]))
            i = j
        else:
            out.append(ordered[i])
            i += 1
    return out


_TOKEN_STRIP = "().،؛؟!:\"'"


def has_digit(text: str) -> bool:
    """True for Western, Arabic-Indic and Persian digits."""
    return any(ch.isdigit() for ch in text)


def _key(text: str) -> str:
    """The form of a token the DOCX writer matches against (see _add_para_runs)."""
    return clean_text(text).strip(_TOKEN_STRIP)


def _word_records(ordered: list[dict]) -> list[dict]:
    return [
        {
            "text": w["text"],
            "confidence": float(w.get("confidence", 100.0)),
            "bbox": (w["x0"], w["y0"], w["x1"], w["y1"]),
        }
        for w in ordered
    ]


def _flag_tokens(ordered: list[dict], flag_numbers: bool) -> tuple[list[str], list[str]]:
    low = [_key(w["text"]) for w in ordered if w.get("confidence", 100.0) < 30]
    nums = [_key(w["text"]) for w in ordered if flag_numbers and has_digit(w["text"])]
    return [t for t in low if t], [t for t in nums if t]


def _stamp_lines(words: list[dict], dpi: int, flag_numbers: bool = False) -> tuple[list[Line], list[dict]]:
    """Pull single letters on a curved stamp out of the normal line flow.

    A round seal is encoded as one word per character along an arc. Clustering
    those by row scatters them into `C T R I C E ...` across several lines.
    Nearby single letters form one component; reading each component by x keeps
    the stamp phrase in order while leaving every letter editable.
    """
    singles = [
        (i, word)
        for i, word in enumerate(words)
        if len(strip_bidi(word["text"]).strip()) == 1
        and strip_bidi(word["text"]).strip().isalpha()
        and not ARABIC_RE.search(word["text"])
    ]
    if len(singles) < 8:
        return [], words

    parent = list(range(len(singles)))

    def find(i: int) -> int:
        while parent[i] != i:
            parent[i] = parent[parent[i]]
            i = parent[i]
        return i

    def join(i: int, j: int) -> None:
        ri, rj = find(i), find(j)
        if ri != rj:
            parent[rj] = ri

    h = statistics.median(w["y1"] - w["y0"] for _, w in singles) or 10.0
    for a in range(len(singles)):
        wa = singles[a][1]
        for b in range(a + 1, len(singles)):
            wb = singles[b][1]
            dx = max(0.0, max(wa["x0"], wb["x0"]) - min(wa["x1"], wb["x1"]))
            dy = max(0.0, max(wa["y0"], wb["y0"]) - min(wa["y1"], wb["y1"]))
            if max(dx, dy) <= h:
                join(a, b)

    groups: dict[int, list[dict]] = {}
    for idx, (_, word) in enumerate(singles):
        groups.setdefault(find(idx), []).append(word)

    stamp_ids: set[int] = set()
    lines: list[Line] = []
    for group in groups.values():
        if len(group) < 8:
            continue
        stamp_ids.update(id(word) for word in group)
        ordered = sorted(group, key=lambda w: w["x0"])
        lines.append(
            Line(
                text=" ".join(clean_text(w["text"]) for w in ordered),
                bbox=union(
                    (w["x0"], w["y0"], w["x1"], w["y1"]) for w in ordered
                ),
                size_pt=statistics.median(
                    w["y1"] - w["y0"] for w in ordered
                )
                * 72
                / dpi
                * GLYPH_HEIGHT_TO_PT,
                confidence=min(w.get("confidence", 100.0) for w in ordered),
                low_words=_flag_tokens(ordered, flag_numbers)[0],
                standalone=True,
                words=_word_records(ordered),
                number_words=_flag_tokens(ordered, flag_numbers)[1],
            )
        )
    if not stamp_ids:
        return [], words
    return lines, [word for word in words if id(word) not in stamp_ids]


def _cluster_lines(words: list[dict], dpi: int, flag_numbers: bool = False) -> list[Line]:
    if not words:
        return []
    stamp, words = _stamp_lines(words, dpi, flag_numbers)
    if not words:
        return stamp
    heights = sorted(w["y1"] - w["y0"] for w in words)
    h = heights[len(heights) // 2] or 10

    rows: list[list[dict]] = []
    for w in sorted(words, key=lambda w: _center(w)[1]):
        cy = _center(w)[1]
        if rows and abs(_center(rows[-1][0])[1] - cy) <= h * 0.55:
            rows[-1].append(w)
        else:
            rows.append([w])

    lines = []
    for row in rows:
        ordered = _order_row(row)
        # Clean each token on its own. Cleaning the joined line collapses the
        # space before punctuation (".docx", ".Word") and fuses two words into
        # one, which silently breaks editable-word coverage.
        text = tidy_line_spacing(" ".join(clean_text(w["text"]) for w in ordered))
        box = union((w["x0"], w["y0"], w["x1"], w["y1"]) for w in row)
        size = statistics.median(w["y1"] - w["y0"] for w in row) * 72 / dpi * GLYPH_HEIGHT_TO_PT
        confs = [w.get("confidence", 100.0) for w in row]
        lines.append(
            Line(
                text=text,
                bbox=box,
                size_pt=size,
                confidence=min(confs) if confs else None,
                low_words=_flag_tokens(ordered, flag_numbers)[0],
                words=_word_records(ordered),
                number_words=_flag_tokens(ordered, flag_numbers)[1],
            )
        )
    if stamp:
        lines = sorted(stamp + lines, key=lambda line: line.bbox[1])
    return lines


def _paragraphs(lines: list[Line]) -> list[Para]:
    paras: list[Para] = []
    for line in lines:
        if paras and not line.standalone and not paras[-1].lines[-1].standalone:
            prev = paras[-1].lines[-1]
            gap = line.bbox[1] - prev.bbox[3]
            h = prev.bbox[3] - prev.bbox[1]
            # Compare against the whole block: a line made only of digits has
            # a much shorter ink box than a line of Arabic letters.
            block_size = statistics.median(ln.size_pt for ln in paras[-1].lines)
            same_size = abs(block_size - line.size_pt) <= 3.0
            if same_size and gap <= h * 1.5 and not prev.text.rstrip().endswith(
                tuple(TERMINAL)
            ):
                paras[-1].lines.append(line)
                continue
        paras.append(Para(lines=[line]))
    return paras


def _detect_borderless_tables(
    words: list[dict], dpi: int
) -> tuple[list[Table], list[dict]]:
    """Detect borderless tables from free words.

    Looks for groups of rows where words align into consistent columns
    separated by very large horizontal gaps. Only fires when at least three
    rows share the same column positions, to avoid false positives on ordinary
    paragraphs. Returns (table_elements, remaining_words).
    """
    if len(words) < 6:
        return [], words

    # Sort by y-centre, then x-centre (RTL: right to left)
    sorted_words = sorted(words, key=lambda w: (_center(w)[1], -w["x0"]))

    # Group into rows by y-proximity
    rows: list[list[dict]] = []
    current_row: list[dict] = []
    for w in sorted_words:
        cy = _center(w)[1]
        h = w["y1"] - w["y0"]
        if current_row and abs(cy - _center(current_row[-1])[1]) <= h * 0.6:
            current_row.append(w)
        else:
            if current_row:
                rows.append(current_row)
            current_row = [w]
    if current_row:
        rows.append(current_row)

    # Find rows with very large x-gaps between consecutive words (>100 pt).
    # Normal prose rarely has gaps this big; table columns do.
    candidate_rows: list[list[dict]] = []
    for row in rows:
        if len(row) < 2:
            continue
        row_sorted = sorted(row, key=lambda w: -w["x0"])  # right to left
        has_big_gap = False
        for i in range(len(row_sorted) - 1):
            gap = row_sorted[i]["x0"] - row_sorted[i + 1]["x1"]
            if gap > 100:  # very large column split
                has_big_gap = True
                break
        if has_big_gap:
            candidate_rows.append(row_sorted)

    if len(candidate_rows) < 3:
        return [], words

    # Cluster word x-ranges into column positions
    all_ranges: list[tuple[float, float]] = []
    for row in candidate_rows:
        for w in row:
            all_ranges.append((w["x0"], w["x1"]))
    all_ranges.sort(key=lambda r: -r[0])

    columns: list[list[float]] = []
    for x0, x1 in all_ranges:
        placed = False
        for col in columns:
            if not (x1 < col[0] - 10 or x0 > col[1] + 10):
                col[0] = min(col[0], x0)
                col[1] = max(col[1], x1)
                placed = True
                break
        if not placed:
            columns.append([x0, x1])

    columns.sort(key=lambda c: -c[0])  # right to left
    if len(columns) < 2:
        return [], words

    # Table must span a significant width
    table_width = columns[0][0] - columns[-1][1]
    if table_width < 150:
        return [], words

    ncols = len(columns)

    # Column boundaries must be consistent across rows (within 5 pt).
    # Reject if any column's position drifts more than 5 pt from the median.
    col_medians = [(c[0] + c[1]) / 2 for c in columns]
    for row in candidate_rows:
        row_centers = []
        for w in row:
            cx = _center(w)[0]
            # Assign to nearest column
            best_ci, best_d = -1, float("inf")
            for ci, cm in enumerate(col_medians):
                d = abs(cx - cm)
                if d < best_d:
                    best_d, best_ci = d, ci
            if best_ci >= 0 and best_d < 40:
                row_centers.append((best_ci, cx))
        # Check each column's position is consistent
        for ci in range(len(columns)):
            col_xs = [cx for c, cx in row_centers if c == ci]
            if len(col_xs) >= 2:
                spread = max(col_xs) - min(col_xs)
                if spread > 8:
                    return [], words

    # Assign each candidate row's words to columns
    used_word_ids: set[int] = set()
    grid_rows: list[list[str]] = []
    for row in candidate_rows:
        row_cells = [""] * len(columns)
        for w in row:
            cx = _center(w)[0]
            best_col, best_dist = -1, float("inf")
            for ci, (c0, c1) in enumerate(columns):
                cc = (c0 + c1) / 2
                dist = abs(cx - cc)
                if dist < best_dist:
                    best_dist, best_col = dist, ci
            if best_col >= 0 and best_dist < 40:
                if row_cells[best_col]:
                    row_cells[best_col] += " "
                row_cells[best_col] += w["text"]
                used_word_ids.add(id(w))
        if sum(1 for c in row_cells if c.strip()) >= 2:
            grid_rows.append(row_cells)

    if len(grid_rows) < 3:
        return [], words

    ncols = len(columns)

    # Every column must have content in at least half the rows
    for c in range(ncols):
        filled = sum(1 for r in grid_rows if r[c].strip())
        if filled < len(grid_rows) * 0.5:
            return [], words

    grid = [["" for _ in range(ncols)] for _ in range(len(grid_rows))]
    for r, row_cells in enumerate(grid_rows):
        for c in range(ncols):
            grid[r][c] = row_cells[c]

    used_words = [w for w in words if id(w) in used_word_ids]
    table_bbox = (
        min(w["x0"] for w in used_words),
        min(w["y0"] for w in used_words),
        max(w["x1"] for w in used_words),
        max(w["y1"] for w in used_words),
    )

    table = Table(rows=grid, bbox=table_bbox)
    remaining = [w for w in words if id(w) not in used_word_ids]
    return [table], remaining


def _page_tables(page: pymupdf.Page, dpi: int) -> list[tuple[tuple, int, int, list]]:
    """Return (bbox, rows, cols, cells) for plausible tables only.

    PyMuPDF reports rectangles in PDF points; OCR words are in image pixels.
    Both use a top-left origin, so only scaling is needed.
    """
    try:
        found = page.find_tables()
    except Exception:
        return []
    scale = dpi / 72.0

    def to_px(rect):
        return tuple(v * scale for v in rect)

    out = []
    page_area = (page.rect.width * scale) * (page.rect.height * scale)
    for table in found.tables:
        try:
            rows, cols = table.row_count, table.col_count
            cells = [to_px(c) if c else None for c in table.cells]
        except Exception:
            continue
        if rows < 2 or cols < 2 or len(cells) < rows * cols:
            continue
        bbox = to_px(table.bbox)
        area = (bbox[2] - bbox[0]) * (bbox[3] - bbox[1])
        if page_area and area / page_area > 0.92:
            continue
        out.append((bbox, rows, cols, cells))
    return out


def _line_centers(mask, axis: int, span: float, min_frac: float = 0.55):
    """Centres of rows/columns that contain a long continuous dark run.

    `mask` is a 2-D boolean array, `axis` selects rows (0) or columns (1).
    A table rule is a run of dark pixels covering at least `min_frac` of
    `span` pixels, which text lines never do.
    """
    import numpy as np

    arr = mask if axis == 0 else mask.T
    hits = []
    for i, row in enumerate(arr):
        whites = np.flatnonzero(~row)
        if whites.size == 0:
            run = row.size
        else:
            edges = np.concatenate(([-1], whites, [row.size]))
            run = int(np.diff(edges).max()) - 1
        if run >= span * min_frac:
            hits.append(i)

    # collapse adjacent rows into one band
    bands: list[list[int]] = []
    for i in hits:
        if bands and i - bands[-1][-1] <= 3:
            bands[-1].append(i)
        else:
            bands.append([i])
    return [sum(b) / len(b) for b in bands]


def _image_tables(image) -> list[tuple[tuple, int, int, list]]:
    """Detect ruled tables in a rendered page.

    Scanned pages have no vector lines, so PyMuPDF finds nothing there. The
    rules are visible in the pixels, though, so the grid is rebuilt from long
    dark runs and each cell gets a rectangle.
    """
    import numpy as np

    gray = np.asarray(image.convert("L"))
    h, w = gray.shape
    dark = gray < 170

    # horizontal rules span a good part of the page width
    ys = _line_centers(dark, 0, w, 0.30)
    if len(ys) < 2:
        return []

    y0, y1 = int(round(ys[0])), int(round(ys[-1]))
    band = dark[max(0, y0) : y1 + 1, :]
    if band.shape[0] < 12:
        return []

    # vertical rules must run through the whole band
    xs = _line_centers(band, 1, band.shape[0], 0.70)
    if len(xs) < 2 or xs[-1] - xs[0] < 0.30 * w:
        return []

    # every horizontal rule must actually span the vertical ones
    left, right = int(round(xs[0])), int(round(xs[-1]))
    seg = dark[y0 : y1 + 1, left : right + 1]
    if seg.size == 0:
        return []
    cover = [
        seg[min(max(int(round(y)) - y0, 0), seg.shape[0] - 1)].mean() for y in ys
    ]
    if float(np.median(cover)) < 0.85:
        return []

    bbox = (xs[0], ys[0], xs[-1], ys[-1])
    area = (bbox[2] - bbox[0]) * (bbox[3] - bbox[1])
    if area <= 0 or area / (w * h) > 0.85 or area / (w * h) < 0.01:
        return []

    rows, cols = len(ys) - 1, len(xs) - 1
    if rows < 2 or cols < 2:
        return []

    cells = [
        (xs[c], ys[r], xs[c + 1], ys[r + 1])
        for r in range(rows)
        for c in range(cols)
    ]
    return [(bbox, rows, cols, cells)]


def _cell_grid(cells: list, rows: int, cols: int) -> dict[tuple[int, int], tuple]:
    """Map (row, col) -> cell rect.

    PyMuPDF returns cells in column-major order, so positions are derived
    from the geometry rather than from the list index.
    """
    xs = sorted({round(c[0], 1) for c in cells if c})
    ys = sorted({round(c[1], 1) for c in cells if c})
    grid: dict[tuple[int, int], tuple] = {}
    for cell in cells:
        if not cell:
            continue
        try:
            col = xs.index(round(cell[0], 1))
            row = ys.index(round(cell[1], 1))
        except ValueError:
            continue
        if row < rows and col < cols:
            grid[(row, col)] = cell
    return grid


def _in(bbox, x, y) -> bool:
    return bbox[0] <= x <= bbox[2] and bbox[1] <= y <= bbox[3]


def _cell_order(text: str) -> str:
    """Put an Arabic label before a Latin code inside a table cell.

    Cell OCR often returns "CE/2004/35 توجيه" (visual order) where the logical
    order is "توجيه CE/2004/35".
    """
    text = strip_bidi(text)
    if not ARABIC_RE.search(text) or not re.search(r"[A-Za-z]", text):
        return text
    m = ARABIC_RE.search(text)
    if m.start() == 0:
        return text
    arabic_part = text[m.start():].strip()
    latin_part = text[: m.start()].strip()
    return f"{arabic_part} {latin_part}".strip()


def ocr_page(
    page: pymupdf.Page,
    dpi: int = 300,
    lang: str = "ara",
    psm: int = 3,
    mixed: bool = True,
    timeout: int = 180,
) -> list[Element]:
    image = render(page, dpi)
    words = _words(image, lang, psm, timeout=timeout)
    if mixed and lang == "ara" and _has_lang("eng"):
        words = _merge_passes(
            words, _words(image, "ara+eng", psm, timeout=timeout)
        )
    if not words:
        raise OcrFailure("OCR produced no words; refusing to write an empty page")

    tables_meta = _page_tables(page, dpi)
    if not tables_meta:
        tables_meta = _image_tables(image)
    table_words: dict[int, list[dict]] = {i: [] for i in range(len(tables_meta))}
    free: list[dict] = []

    for w in words:
        cx, cy = _center(w)
        for idx, (bbox, *_rest) in enumerate(tables_meta):
            if _in(bbox, cx, cy):
                table_words[idx].append(w)
                break
        else:
            free.append(w)

    elements: list[Element] = list(
        _paragraphs(_cluster_lines(free, dpi, flag_numbers=True))
    )

    for idx, (bbox, rows, cols, cells) in enumerate(tables_meta):
        grid = [["" for _ in range(cols)] for _ in range(rows)]
        cell_of = _cell_grid(cells, rows, cols)
        buckets: dict[tuple[int, int], list[dict]] = {}
        for w in table_words[idx]:
            cx, cy = _center(w)
            best, best_d = None, None
            for (r, c), cell in cell_of.items():
                if _in(cell, cx, cy):
                    best = (r, c)
                    break
                d = min(abs(cx - cell[0]), abs(cx - cell[2])) + min(
                    abs(cy - cell[1]), abs(cy - cell[3])
                )
                if best_d is None or d < best_d:
                    best, best_d = (r, c), d
            if best:
                buckets.setdefault(best, []).append(w)
        for (r, c), ws in buckets.items():
            ordered = _order_row(ws)
            grid[r][c] = _cell_order(
                clean_text(" ".join(w["text"] for w in ordered))
            )

        # Cells are small and isolated, and page-level OCR tends to drop their
        # short contents (a number, a lone code). Every cell is re-read from a
        # tight crop; the crop wins when it is non-empty and the page pass had
        # nothing, or when it recovered Latin characters the page pass lost.
        lang_cell = "ara+eng" if _has_lang("eng") else lang
        for (r, c), cell in cell_of.items():
            pad = 2
            crop = image.crop(
                (cell[0] + pad, cell[1] + pad, cell[2] - pad, cell[3] - pad)
            )
            if crop.width < 10 or crop.height < 8:
                continue
            text = clean_text(
                pytesseract.image_to_string(
                    crop, lang=lang_cell, config="--psm 7", timeout=timeout
                )
            )
            if not (len(ARABIC_RE.findall(text)) or LATIN_TOKEN_RE.match(text)):
                continue
            current = grid[r][c]
            latin_missing = re.search(r"[A-Za-z]", text) and not re.search(
                r"[A-Za-z]", current
            )
            if not current.strip() or latin_missing:
                grid[r][c] = _cell_order(text)

        table = Table(rows=grid, bbox=bbox)
        for (r, c), cell in cell_of.items():
            text = grid[r][c]
            tokens = [t for t in text.split() if has_digit(t)]
            if not tokens:
                continue
            # Confidence of the page pass for this cell; None when the cell was
            # (re)read from a crop, which gives no per-word confidence.
            ws = buckets.get((r, c))
            conf = round(min(w.get("confidence", 100.0) for w in ws), 1) if ws else None
            table.flagged_cells.append(text)
            for tok in tokens:
                table.number_flags.append(
                    {
                        "word": tok.strip(_TOKEN_STRIP) or tok,
                        "confidence": conf,
                        "bbox": [round(v, 1) for v in cell],
                        "in_table": True,
                    }
                )
        elements.append(table)

    elements.sort(key=lambda e: (e.bbox[1], e.bbox[0]))
    return elements


def low_confidence_words(
    elements: list[Element], page: int | None = None
) -> tuple[list[dict], list[dict]]:
    """What the reviewer must check on OCR pages.

    Returns (low_conf, numbers):
      low_conf  words OCR read with under 30% confidence (per-word confidence)
      numbers   every token containing a digit, whatever its confidence

    Digital pages have no flagged tokens, so both lists come back empty for them.
    """
    low_conf: list[dict] = []
    numbers: list[dict] = []

    def entry(word, conf, bbox):
        item = {
            "word": word,
            "confidence": None if conf is None else round(float(conf), 1),
            "bbox": [round(v, 1) for v in bbox],
        }
        if page is not None:
            item["page"] = page
        return item

    for el in elements:
        if isinstance(el, Table):
            for flag in el.number_flags:
                item = dict(flag)
                if page is not None:
                    item["page"] = page
                numbers.append(item)
            continue
        for line in el.lines:
            if not line.words:
                # Hand-built lines (and old callers) only carry low_words.
                for word in line.low_words:
                    low_conf.append(entry(word, line.confidence or 0.0, line.bbox))
                continue
            for w in line.words:
                key = _key(w["text"])
                if not key:
                    continue
                if w["confidence"] < 30:
                    low_conf.append(entry(key, w["confidence"], w["bbox"]))
                if line.number_words and has_digit(w["text"]):
                    numbers.append(entry(key, w["confidence"], w["bbox"]))
    return low_conf, numbers


def _faint_regions(page: pymupdf.Page):
    """Faint text traces as (box in PDF points, set of whole-word tokens)."""
    # Imported lazily: layout imports this module at import time.
    from .layout import FAINT_OPACITY, _traces

    regions = []
    for rect, opacity, text in _traces(page):
        if opacity >= FAINT_OPACITY:
            continue
        marks = mark_tokens(text)
        if marks:
            regions.append((rect, marks))
    return regions


def _is_faint_word(bbox, text: str, faint) -> bool:
    """Only drop a word inside a faint box that is a whole word of that trace.

    The old 70%-letter-overlap rule deleted real content such as مدني and
    وأربعين on the court judgment, because their letters occur in the
    watermark. Position + whole-token match is exact enough to avoid that.
    """
    keys = {normalise_token(t) for t in split_tokens([text])}
    keys.discard("")
    if not keys:
        return False
    cx, cy = (bbox[0] + bbox[2]) / 2, (bbox[1] + bbox[3]) / 2
    for rect, marks in faint:
        # The whole word must be watermark text. Intersecting let a normal line
        # containing one "نموذج" be dropped along with the faint mark.
        if rect.x0 <= cx <= rect.x1 and rect.y0 <= cy <= rect.y1 and keys <= marks:
            return True
    return False


def _inside_box(box, x: float, y: float) -> bool:
    return box[0] <= x <= box[2] and box[1] <= y <= box[3]


def _page_chars(page: pymupdf.Page) -> list[dict]:
    chars: list[dict] = []
    for block in page.get_text("rawdict")["blocks"]:
        if block["type"] != 0:
            continue
        for line in block["lines"]:
            for span in line["spans"]:
                chars.extend(span["chars"])
    return chars


def _split_mixed_script_word(word: dict, words: list[dict], chars: list[dict]):
    """Split `صفحةMOCK` into positioned `صفحة` and `MOCK` words.

    PyMuPDF sometimes merges a Latin and an Arabic run into one word box that
    spans the whole footer. Sorting that box as one token puts MOCK at the
    wrong end. Character boxes let us recover each script run's real position.
    """
    raw = word["raw"]
    if not ARABIC_RE.search(raw) or not (
        re.search(r"[A-Za-z]", raw) or re.search(r"\d", raw)
    ):
        return [word]
    x0, y0, x1, y1 = word["x0"], word["y0"], word["x1"], word["y1"]
    area = max(x1 - x0, 1.0) * max(y1 - y0, 1.0)
    assigned: list[dict] = []
    for char in chars:
        ch = strip_bidi(unicodedata.normalize("NFKC", char["c"]))
        if not ch.strip():
            continue
        cx = (char["bbox"][0] + char["bbox"][2]) / 2
        cy = (char["bbox"][1] + char["bbox"][3]) / 2
        if not _inside_box((x0, y0, x1, y1), cx, cy):
            continue
        # Oversized decorative glyphs (a stamp's E) can share the box centre
        # without belonging to this word.
        if (char["bbox"][3] - char["bbox"][1]) > (y1 - y0) * 1.8:
            continue
        # A character inside a smaller word box belongs to that word, not to
        # this oversized mixed word (e.g. DOCUMENT inside صفحةMOCK's box).
        if any(
            other is not word
            and _inside_box((other["x0"], other["y0"], other["x1"], other["y1"]), cx, cy)
            and (other["x1"] - other["x0"]) * (other["y1"] - other["y0"]) < area
            for other in words
        ):
            continue
        assigned.append(char)
    if not assigned:
        return [word]

    norms = [strip_bidi(unicodedata.normalize("NFKC", c["c"])) for c in assigned]
    groups: list[tuple[str | None, list[dict]]] = []
    for idx, char in enumerate(assigned):
        ch = norms[idx]
        klass = "rtl" if ARABIC_RE.search(ch) else ("ltr" if ch.isalnum() else None)
        # A separator between digits is part of that number group, not a
        # neutral token that can be attached to the wrong side of the line.
        if (
            klass is None
            and ch in {"/", ".", "-", ":", ",", "%"}
            and idx > 0
            and idx + 1 < len(norms)
            and norms[idx - 1].isdigit()
            and norms[idx + 1].isdigit()
        ):
            klass = "ltr"
        # Neutral marks get their own group. Attaching them to whatever run
        # happens to be current gave `الولادة(` a box from x=70 to x=506 and
        # put the date back in front of the Arabic word.
        if klass is None or not groups or groups[-1][0] != klass:
            groups.append((klass, [char]))
        else:
            groups[-1][1].append(char)

    h = statistics.median(c["bbox"][3] - c["bbox"][1] for c in assigned) or 10.0
    script_groups = [i for i, (klass, _) in enumerate(groups) if klass is not None]
    kept: list[tuple[str | None, list[dict]]] = []
    for klass, members in groups:
        if klass is not None:
            kept.append((klass, members))
            continue
        best, best_d = None, None
        for j in script_groups:
            for other in groups[j][1]:
                for c in members:
                    dx = max(
                        0.0,
                        max(c["bbox"][0], other["bbox"][0])
                        - min(c["bbox"][2], other["bbox"][2]),
                    )
                    dy = max(
                        0.0,
                        max(c["bbox"][1], other["bbox"][1])
                        - min(c["bbox"][3], other["bbox"][3]),
                    )
                    d = max(dx, dy)
                    if best_d is None or d < best_d:
                        best, best_d = j, d
        if best is not None and best_d <= h * 1.2:
            groups[best][1].extend(members)
        else:
            kept.append((klass, members))
    groups = kept
    if len(groups) < 2:
        return [word]

    parts = []
    for klass, group in groups:
        group = sorted(
            group,
            key=lambda c: c["bbox"][0] if klass == "ltr" else -c["bbox"][2],
        )
        text = "".join(
            strip_bidi(unicodedata.normalize("NFKC", c["c"])) for c in group
        )
        if not text.strip():
            continue
        parts.append(
            {
                "raw": text,
                "x0": min(c["bbox"][0] for c in group),
                "y0": min(c["bbox"][1] for c in group),
                "x1": max(c["bbox"][2] for c in group),
                "y1": max(c["bbox"][3] for c in group),
            }
        )
    return parts or [word]


def _make_positioned_word(
    raw: str, boxes: list[tuple[float, float, float, float]]
) -> dict:
    """One positioned word: raw text plus the bbox in PDF points (union of char boxes)."""
    return {
        "raw": raw,
        "x0": min(b[0] for b in boxes),
        "y0": min(b[1] for b in boxes),
        "x1": max(b[2] for b in boxes),
        "y1": max(b[3] for b in boxes),
    }


def _merge_run(
    buffer: list[tuple[str, list[tuple[float, float, float, float]]]]
) -> dict:
    """Fuse a run of single-letter Arabic tokens into one positioned word."""
    raw = "".join(text for text, _ in buffer)
    all_boxes = [box for _, boxes in buffer for box in boxes]
    return _make_positioned_word(raw, all_boxes)


def _span_rejoin_words(page: pymupdf.Page, faint) -> list[dict]:
    """Positioned words from the text layer, fragmented Arabic letters rejoined.

    Some Arabic PDFs store each glyph as a separate spaced token ("ف ص ل")
    with double spaces between real words. This rebuilds whole words ("فصل")
    from the character positions so every letter stays editable as a whole word.
    Boxes are in PDF points, matching ``page.get_text("words")``; the caller
    scales them to the render DPI.
    """
    raw_words: list[dict] = []
    for block in page.get_text("rawdict")["blocks"]:
        if block["type"] != 0:
            continue
        for line in block["lines"]:
            for span in line["spans"]:
                chars = [c for c in span["chars"]]
                if not chars:
                    continue
                raw_text = strip_bidi(
                    unicodedata.normalize("NFKC", "".join(c["c"] for c in chars))
                )
                if not raw_text.strip():
                    continue
                if _is_faint_word(span["bbox"], raw_text, faint):
                    continue
                texts = [
                    strip_bidi(unicodedata.normalize("NFKC", c["c"])) for c in chars
                ]
                boxes = [c["bbox"] for c in chars]
                n = len(texts)
                i = 0
                new_group = True
                tokens: list[tuple[str, list, bool]] = []
                while i < n:
                    if texts[i] == " ":
                        i += 1
                        continue
                    tok_text, tok_boxes = [], []
                    while i < n and texts[i] != " ":
                        tok_text.append(texts[i])
                        tok_boxes.append(boxes[i])
                        i += 1
                    nspaces = 0
                    while i < n and texts[i] == " ":
                        nspaces += 1
                        i += 1
                    tokens.append(("".join(tok_text), tok_boxes, new_group))
                    new_group = nspaces >= 2
                buffer: list[tuple[str, list]] = []
                for text, tok_boxes, ng in tokens:
                    if ng and buffer:
                        raw_words.append(_merge_run(buffer))
                        buffer = []
                    if _is_single_arabic(text):
                        buffer.append((text, tok_boxes))
                    else:
                        if buffer:
                            raw_words.append(_merge_run(buffer))
                            buffer = []
                        raw_words.append(_make_positioned_word(text, tok_boxes))
                if buffer:
                    raw_words.append(_merge_run(buffer))
    return raw_words


def elements_from_text_page(
    page: pymupdf.Page, dpi: int = 300, faint=None
) -> list[Element]:
    """Build flowing paragraphs and tables from a *digital* text layer.

    Text mode used to turn every text page into one flat paragraph with no
    table structure. It now reuses the same clustering and table reconstruction
    as OCR, but feeds it the PDF's own words instead of Tesseract words.
    """
    scale = dpi / 72.0
    if faint is None:
        faint = _faint_regions(page)
    # Start from PDF *spans* and rejoin Arabic letters that the text layer
    # stored as separate spaced tokens ("ف ص ل" -> "فصل"). Plain word extraction
    # keeps those letters as separate tokens, which produces uneditable,
    # unreadable output; rejoining keeps every letter editable as a whole word.
    raw_words = _span_rejoin_words(page, faint)
    mixed = any(
        ARABIC_RE.search(word["raw"])
        and (re.search(r"[A-Za-z]", word["raw"]) or re.search(r"\d", word["raw"]))
        for word in raw_words
    )
    chars = _page_chars(page) if mixed else []
    words: list[dict] = []
    for raw_word in raw_words:
        for part in _split_mixed_script_word(raw_word, raw_words, chars):
            text = clean_text(part["raw"])
            if not text.strip():
                continue
            words.append(
                {
                    "text": text,
                    "x0": part["x0"] * scale,
                    "y0": part["y0"] * scale,
                    "x1": part["x1"] * scale,
                    "y1": part["y1"] * scale,
                    "confidence": 100.0,
                }
            )
    if not words:
        return []

    tables_meta = _page_tables(page, dpi)
    table_words: dict[int, list[dict]] = {i: [] for i in range(len(tables_meta))}
    free: list[dict] = []
    for word in words:
        cx, cy = _center(word)
        for idx, (bbox, *_rest) in enumerate(tables_meta):
            if _in(bbox, cx, cy):
                table_words[idx].append(word)
                break
        else:
            free.append(word)

    # Detect borderless tables (no vector rules) from the remaining free words.
    borderless_tables, free = _detect_borderless_tables(free, dpi)

    elements: list[Element] = list(_paragraphs(_cluster_lines(free, dpi)))
    elements.extend(borderless_tables)

    for idx, (bbox, rows, cols, cells) in enumerate(tables_meta):
        grid = [["" for _ in range(cols)] for _ in range(rows)]
        cell_of = _cell_grid(cells, rows, cols)
        buckets: dict[tuple[int, int], list[dict]] = {}
        for word in table_words[idx]:
            cx, cy = _center(word)
            best = None
            for key, cell in cell_of.items():
                if _in(cell, cx, cy):
                    best = key
                    break
            if best:
                buckets.setdefault(best, []).append(word)
        for (r, c), bucket in buckets.items():
            ordered = _order_row(bucket)
            grid[r][c] = _cell_order(
                tidy_line_spacing(" ".join(clean_text(w["text"]) for w in ordered))
            )
        elements.append(Table(rows=grid, bbox=bbox))

    elements.sort(key=lambda e: (e.bbox[1], e.bbox[0]))
    return elements
