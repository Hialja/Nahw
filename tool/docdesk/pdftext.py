"""Text-layer inspection.

We do not trust an Arabic PDF's text layer by default. This module decides
whether the embedded text is usable or whether the page must be OCR'd.
"""

from __future__ import annotations

import re
import unicodedata

ARABIC_RE = re.compile(r"[\u0600-\u06FF\u0750-\u077F\uFB50-\uFDFF\uFE70-\uFEFF]")
LETTER_RE = re.compile(r"[^\W\d_]", re.UNICODE)

# PyMuPDF returns "نوفمبر24" and "salahالحريف" as single words. Comparison must
# split Arabic, Latin and digit runs, including accented French/Latin letters.
# A generic \w class glues Latin to Arabic and hides the mismatch.
_TOKEN_RE = re.compile(
    r"[\u0600-\u06FF\u0750-\u077F\uFB50-\uFDFF\uFE70-\uFEFF]+"
    r"|[A-Za-z\u00C0-\u024F]+|\d+"
)
_TATWEEL = "\u0640"
_DIACRITICS = dict.fromkeys(range(0x064B, 0x0660))
BIDI_CONTROLS = dict.fromkeys(
    [0x200E, 0x200F, 0x202A, 0x202B, 0x202C, 0x202D, 0x202E,
     0x2066, 0x2067, 0x2068, 0x2069]
)


def strip_bidi(text: str) -> str:
    """Remove invisible bidi control characters that OCR engines emit."""
    return text.translate(BIDI_CONTROLS)


# Control characters (U+0000–U+001F except tab/newline/carriage-return, plus DEL)
# are not legal in XML text nodes. Stripping them prevents lxml from raising
# "All strings must be XML compatible" when writing DOCX.
_CONTROL_CHARS = dict.fromkeys(
    ch for ch in range(0x20) if ch not in (0x09, 0x0A, 0x0D)
)
_CONTROL_CHARS[0x7F] = None  # DEL


def strip_control_chars(text: str) -> str:
    """Remove NULL bytes and control characters that are not XML-compatible."""
    return text.translate(_CONTROL_CHARS)


def normalise_token(word: str) -> str:
    """Comparison form of one token: no bidi marks, diacritics or punctuation."""
    text = strip_bidi(unicodedata.normalize("NFKC", str(word)))
    text = text.translate(_DIACRITICS).replace(_TATWEEL, "")
    return "".join(ch for ch in text if ch.isalnum()).lower()


def split_tokens(words) -> list[str]:
    """Split PDF/DOCX words at Arabic, Latin and digit boundaries."""
    tokens: list[str] = []
    for word in words:
        tokens.extend(_TOKEN_RE.findall(strip_bidi(unicodedata.normalize("NFKC", str(word)))))
    return tokens


def mark_tokens(text: str) -> set[str]:
    """Whole tokens of a faint trace, including reversed visual order.

    Watermark text is sometimes stored right-to-left in the PDF content stream,
    so "نموذج تجريبي" appears as "تجريبي نموذج". Matching only the stored order
    made the coverage gate count real watermark text as missing editable words.
    """
    tokens = {n for t in split_tokens([text]) if (n := normalise_token(t))}
    return tokens | {t[::-1] for t in tokens}


def arabic_ratio(text: str) -> float:
    letters = LETTER_RE.findall(text)
    if not letters:
        return 0.0
    return len(ARABIC_RE.findall(text)) / len(letters)


def fragmentation_score(text: str) -> float:
    """Fraction of Arabic tokens that are a single letter.

    A healthy Arabic text layer has almost none: "الفصل" is one token.
    A broken one looks like "ا ل ف ص ل" or "الف صل" and scores high.
    """
    tokens = [t for t in text.split() if ARABIC_RE.search(t)]
    if not tokens:
        return 1.0
    single = sum(1 for t in tokens if len(ARABIC_RE.findall(t)) == 1)
    return single / len(tokens)


def _is_single_arabic(tok: str) -> bool:
    """True when `tok` is exactly one Arabic letter.

    A lone preposition such as و or ب stays a separate word when it sits between
    multi-letter tokens, but consecutive single letters are fused into one word.
    """
    return len(tok) == 1 and bool(ARABIC_RE.search(tok))


def _rejoin_tokens(tokens: list[str]) -> list[str]:
    """Fuse consecutive single Arabic letters into one word.

    Within one space-separated group, consecutive single letters belong to the
    same visual word ("ف ص ل" -> "فصل"). Anything else (a multi-letter word, a
    digit, punctuation, a Latin run) ends the current fuse and stays separate,
    so a legitimate standalone و between words is preserved.
    """
    result: list[str] = []
    buffer: list[str] = []
    for tok in tokens:
        if _is_single_arabic(tok):
            buffer.append(tok)
        else:
            if buffer:
                result.append("".join(buffer))
                buffer = []
            result.append(tok)
    if buffer:
        result.append("".join(buffer))
    return result


def rejoin_fragmented_text(text: str) -> str:
    """Rejoin Arabic letters that a PDF stored as separate spaced tokens.

    Some Arabic PDFs store each glyph separately ("ف ص ل" instead of "فصل").
    Double spaces mark real word boundaries; within a group, consecutive single
    Arabic letters are fused. Non-fragmented text (Latin, multi-letter words)
    is returned unchanged, so normal pages are unaffected.
    """
    groups = re.split(r" {2,}", text)
    out: list[str] = []
    for group in groups:
        group = group.strip(" ")
        if not group:
            continue
        out.extend(_rejoin_tokens(group.split(" ")))
    return " ".join(out)


def is_reversed(text: str) -> bool:
    """Cheap heuristic: Arabic text that starts with a final-form letter or
    whose first token is a lone 'ة' is usually stored in visual order."""
    stripped = text.strip()
    return bool(stripped) and stripped[0] in "ةى"


def _is_garbled(text: str) -> bool:
    """Heuristic: is the Arabic text layer encoded with a broken font map?

    When an embedded Arabic font has a missing or wrong ToUnicode CMap, PyMuPDF
    extracts the wrong code points (diacritics, Arabic-Indic digits,
    presentation forms) instead of real base letters. A clean, unvoweled Arabic
    text layer is almost entirely base letters (U+0621-U+064A) or their
    presentation forms (U+FB50-U+FDFF, U+FE70-U+FEFF), so a low "real letter"
    ratio means the text layer is not trustworthy and the page should be OCR'd
    from its visual rendering instead. Diacritics (U+064B-U+0660) and
    Arabic-Indic digits (U+0660-U+0669) are not counted as letters.
    """
    arabic = [c for c in text if ARABIC_RE.search(c)]
    if not arabic:
        return False
    real = sum(
        1
        for c in arabic
        if (0x0621 <= ord(c) <= 0x064A)
        or (0xFB50 <= ord(c) <= 0xFDFF)
        or (0xFE70 <= ord(c) <= 0xFEFF)
    )
    return (real / len(arabic)) < 0.90


def needs_ocr(text: str, min_chars: int = 40) -> tuple[bool, str]:
    """Return (should_ocr, reason).

    A fragmented Arabic text layer (each glyph stored separately) is not a
    reason to OCR: the letters are all there, they just need to be rejoined into
    words by :func:`rejoin_fragmented_text`. OCR is reserved for pages with no
    usable text layer at all, for text stored in visual (already-read) order,
    or for a text layer whose font encoding is broken (garbled code points).
    """
    if len(text.strip()) < min_chars:
        return True, "no text layer"
    if _is_garbled(text):
        return True, "text layer uses a broken font encoding; OCR required"
    if arabic_ratio(text) > 0.3 and is_reversed(text):
        return True, "text layer looks visually ordered"
    return False, "text layer usable"


# --- punctuation repair -------------------------------------------------

# OCR and broken text layers routinely emit Latin punctuation inside Arabic.
PUNCT_MAP = {
    ",": "،",
    ";": "؛",
    "?": "؟",
}


def normalize_arabic_punct(text: str) -> str:
    """Convert Latin punctuation to Arabic forms, but never inside numbers
    or Latin runs."""
    out = []
    for i, ch in enumerate(text):
        if ch in PUNCT_MAP:
            prev = text[i - 1] if i else ""
            nxt = text[i + 1] if i + 1 < len(text) else ""
            # keep the Latin form when it sits between digits or Latin letters
            if (prev.isdigit() and nxt.isdigit()) or (
                prev.isascii() and prev.isalpha() and nxt.isascii() and nxt.isalpha()
            ):
                out.append(ch)
            else:
                out.append(PUNCT_MAP[ch])
        else:
            out.append(ch)
    return "".join(out)


def tidy_spacing(text: str) -> str:
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\s+([،؛؟.!:])", r"\1", text)
    text = re.sub(r"([،؛])(?=\S)", r"\1 ", text)
    text = re.sub(r"([\u0621-\u064A])(\d)", r"\1 \2", text)
    text = re.sub(r"(\d)([\u0621-\u064A])", r"\1 \2", text)
    return text.strip()


def tidy_line_spacing(text: str) -> str:
    """Remove a space before Arabic punctuation on an Arabic-majority line.

    Words are cleaned individually and then joined with spaces, so a standalone
    Arabic comma/semicolon token comes back with a leading space:
    ``كلمة ، كلمة``. Arabic does not use a leading space before ``،``, ``؛``,
    ``؟``, ``:`` or ``.``. Only applied when Arabic letters dominate so Latin
    runs such as ``document . pdf`` keep their spacing.

    Returns the line unchanged when Arabic does not dominate.
    """
    if arabic_ratio(text) < 0.5:
        return text
    return re.sub(r"\s+([،؛؟!.:])", r"\1", text)


def normalize_presentation_forms(text: str) -> str:
    """Expand Arabic presentation forms without decomposing other scripts.

    Layout mode uses NFKC on individual glyphs. Compatible mode used NFC, so
    PDF words such as ﻗﺎﻧﻮﻧﻴﺔ stayed in presentation forms and could not be found
    by Word search, spell-check or CAT tools.
    """
    out = []
    for ch in text:
        cp = ord(ch)
        if 0xFB50 <= cp <= 0xFDFF or 0xFE70 <= cp <= 0xFEFF:
            out.append(unicodedata.normalize("NFKC", ch))
        else:
            out.append(ch)
    return "".join(out)


def clean_text(text: str) -> str:
    text = strip_bidi(unicodedata.normalize("NFC", text))
    text = strip_control_chars(text)
    text = normalize_presentation_forms(text)
    # A French sentence containing one Arabic comma must keep its Latin
    # punctuation. Only repair punctuation when Arabic letters dominate.
    if arabic_ratio(text) >= 0.5:
        text = normalize_arabic_punct(text)
    return tidy_spacing(text)


def split_mixed_script(text: str) -> list[tuple[str, bool]]:
    """Split text into segments that are all-RTL or all-Latin/neutral.

    Returns a list of (text, is_rtl) tuples. Consecutive segments with the
    same script are merged. Word needs Latin tokens in their own non-rtl run;
    otherwise Arabic text adjacent to Latin can reorder or strand.
    Neutral characters (digits, punctuation, spaces) follow the surrounding
    script; when none is yet established, they are treated as LTR/neutral.
    """
    RTL_RE = re.compile(r"[\u0600-\u06FF\u0750-\u077F\uFB50-\uFDFF\uFE70-\uFEFF\u0591-\u07FF]")
    LATIN_RE = re.compile(r"[A-Za-z]")

    segments: list[tuple[str, bool]] = []
    cur: list[str] = []
    cur_is_rtl: bool | None = None

    def flush() -> None:
        nonlocal cur, cur_is_rtl
        if cur:
            segments.append(("".join(cur), cur_is_rtl or False))
        cur = []
        cur_is_rtl = None

    for ch in text:
        if RTL_RE.search(ch):
            is_rtl = True
        elif LATIN_RE.search(ch):
            is_rtl = False
        else:
            is_rtl = cur_is_rtl if cur_is_rtl is not None else False
        if cur_is_rtl is None:
            cur_is_rtl = is_rtl
        elif is_rtl != cur_is_rtl:
            flush()
            cur_is_rtl = is_rtl
        cur.append(ch)
    flush()
    return segments
