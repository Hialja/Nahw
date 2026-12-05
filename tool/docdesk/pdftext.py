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


def is_reversed(text: str) -> bool:
    """Cheap heuristic: Arabic text that starts with a final-form letter or
    whose first token is a lone 'ة' is usually stored in visual order."""
    stripped = text.strip()
    return bool(stripped) and stripped[0] in "ةى"


def needs_ocr(text: str, min_chars: int = 40) -> tuple[bool, str]:
    """Return (should_ocr, reason)."""
    if len(text.strip()) < min_chars:
        return True, "no text layer"
    frag = fragmentation_score(text)
    if frag > 0.12:
        return True, f"fragmented text layer ({frag:.0%} single-letter tokens)"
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
    text = normalize_presentation_forms(text)
    # A French sentence containing one Arabic comma must keep its Latin
    # punctuation. Only repair punctuation when Arabic letters dominate.
    if arabic_ratio(text) >= 0.5:
        text = normalize_arabic_punct(text)
    return tidy_spacing(text)
