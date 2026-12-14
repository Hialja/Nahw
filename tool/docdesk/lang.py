"""Language detection for the OCR merge.

Consolidates the script-ratio and language heuristics that were previously
scattered across :mod:`docdesk.pdftext`, :mod:`docdesk.ocr` and
:mod:`docdesk.layout` into a single, unit-testable module.

Language detection here is purely about *classification*: given some text,
how much of it is Arabic-script vs Latin-script, and which language family
dominates. It does not assume any particular Tesseract model is installed;
callers use :func:`_has_lang` (or equivalent) to pick an available model.
The classification feeds the OCR merge so it can choose a sensible primary
model per page or per line instead of always defaulting to ``ara``.

Language detection alone is not sufficient to fix bug BV-10: the merge must
still assign each secondary token at most once and stop over-extending rows.
See :mod:`docdesk.ocr` ``_merge_passes``.
"""

from __future__ import annotations

import re
from dataclasses import dataclass

from .pdftext import ARABIC_RE, LETTER_RE

# French stopwords and accented-letter hints used to distinguish French from
# other Latin text. Kept small on purpose; this is a heuristic, not a
# dictionary, so it never misclassifies on its own.
FRENCH_STOPWORDS = {
    "le", "la", "les", "de", "des", "du", "et", "en", "un", "une",
    "à", "au", "aux", "ce", "cet", "cette", "ces", "dans", "pour",
    "par", "sur", "avec", "sans", "sous",
}

# Latin-script letters beyond ASCII that commonly appear in French.
LATIN_ACCENT_RE = re.compile(r"[À-ÿ]")


def _script_fractions(text: str) -> tuple[float, float]:
    """Return (arabic_fraction, latin_fraction) of letters in *text*.

    Fractions are computed over LETTER_RE letters only, so digits and
    punctuation do not dilute the ratio. Returns (0.0, 0.0) when there are
    no letters at all.
    """
    letters = LETTER_RE.findall(text)
    if not letters:
        return 0.0, 0.0
    arabic = sum(1 for ch in letters if ARABIC_RE.search(ch))
    latin = sum(1 for ch in letters if not ARABIC_RE.search(ch))
    return arabic / len(letters), latin / len(letters)


def dominant_script(text: str) -> str:
    """Classify the dominant script of *text*.

    Returns one of ``"rtl"`` (Arabic-dominant), ``"ltr"`` (Latin-dominant),
    ``"mixed"`` (neither script reaches 60%), or ``"none"`` (no letters).
    """
    arabic_frac, latin_frac = _script_fractions(text)
    if arabic_frac + latin_frac == 0.0:
        return "none"
    if arabic_frac >= 0.60:
        return "rtl"
    if latin_frac >= 0.60:
        return "ltr"
    return "mixed"


def french_likelihood(text: str) -> float:
    """Heuristic score in [0, 1] for French vs other Latin text.

    Counts French stopwords and accented letters among Latin tokens. Not a
    dictionary lookup: a text with no indicators scores 0.0 and is treated
    generically as Latin.
    """
    tokens = re.findall(r"[A-Za-zÀ-ÿ]+", text.lower())
    if not tokens:
        return 0.0
    stopword_hits = sum(1 for t in tokens if t in FRENCH_STOPWORDS)
    accent_hits = sum(1 for t in tokens if LATIN_ACCENT_RE.search(t))
    # Cap each component so one long text cannot dominate purely by length.
    return min(1.0, (stopword_hits + accent_hits) / max(1, len(tokens) * 0.4))


def page_language(text: str) -> str:
    """Classify the language family of a whole page.

    Returns one of:

    * ``"ara"``      — Arabic-dominant; primary model should be ``ara``.
    * ``"fra"``      — Latin-dominant with French indicators; primary model
      should be a Latin model (``fra`` if installed, else ``eng``).
    * ``"eng"``      — Latin-dominant without French indicators; primary model
      should be ``eng``.
    * ``"ara+fra"``  — Arabic and French both present; prefer a bilingual
      primary if available, else fall back per availability.
    * ``"ara+eng"``  — Arabic and English both present.
    * ``"mixed"``    — no script reaches 60%; caller should pick a safe
      default (typically ``ara`` when Arabic is present at all).
    """
    arabic_frac, latin_frac = _script_fractions(text)
    has_arabic = arabic_frac > 0.0
    has_latin = latin_frac > 0.0

    if not has_arabic and not has_latin:
        return "mixed"
    if has_arabic and not has_latin:
        return "ara"
    if not has_arabic and has_latin:
        return "fra" if french_likelihood(text) >= 0.25 else "eng"
    # Both scripts present.
    if arabic_frac >= 0.40 and latin_frac >= 0.20:
        return "ara+fra" if french_likelihood(text) >= 0.20 else "ara+eng"
    if has_arabic:
        return "ara+fra" if french_likelihood(text) >= 0.25 else "ara+eng"
    return "mixed"


def line_language(words: list[dict]) -> str:
    """Classify the language family of one OCR line (list of word dicts).

    Each word dict is expected to have a ``"text"`` key. Mirrors
    :func:`page_language` but operates on joined line text.
    """
    joined = " ".join(w.get("text", "") for w in words)
    return page_language(joined)


def primary_model_for(lang: str, eng_available: bool = False,
                      fra_available: bool = False) -> str:
    """Pick a Tesseract primary model for a classified language family.

    Falls back gracefully when the ideal model is not installed:
    * ``ara`` is assumed available (it is required for OCR at all).
    * Latin-only families use ``fra`` if available, else ``eng``.
    * Mixed families use a bilingual primary if available, else fall back.
    """
    if lang == "ara":
        return "ara"
    if lang == "fra":
        if fra_available:
            return "fra"
        if eng_available:
            return "eng"
        return "ara"
    if lang == "eng":
        if eng_available:
            return "eng"
        return "ara"
    if lang == "ara+fra":
        if fra_available:
            return "ara+fra"
        if eng_available:
            return "ara+eng"
        return "ara"
    if lang == "ara+eng":
        if eng_available:
            return "ara+eng"
        return "ara"
    # "mixed" or unknown: conservative default (Arabic model is required).
    return "ara"


@dataclass(frozen=True)
class LanguageHint:
    """Resolved hint for one page or line passed into the OCR merge.

    Attributes:
        family: output of :func:`page_language` / :func:`line_language`.
        primary: Tesseract model to use as the primary OCR pass.
        secondary: Tesseract model to use as the secondary pass, or ``None``.
        prefer_secondary_latin: when True, the merge should trust credible
            Latin tokens from the secondary pass over the primary's Latin
            hallucinations (the normal case for Latin-dominant pages).
    """
    family: str
    primary: str
    secondary: str | None
    prefer_secondary_latin: bool


def hint_for_page(text: str, eng_available: bool = False,
                  fra_available: bool = False) -> LanguageHint:
    """Build a :class:`LanguageHint` for a whole page of text.

    The ``secondary`` field is intentionally ``None`` here: callers already
    have :func:`docdesk.ocr._has_lang` and know which passes to run. This
    hint only classifies the page and recommends the *primary* model plus
    whether the merge should trust credible Latin tokens from a secondary
    pass over the primary's Latin hallucinations.
    """
    family = page_language(text)
    prefer_secondary_latin = family in ("fra", "eng", "ara+fra", "ara+eng")
    primary = primary_model_for(family, eng_available, fra_available)
    return LanguageHint(
        family=family,
        primary=primary,
        secondary=None,
        prefer_secondary_latin=prefer_secondary_latin,
    )
