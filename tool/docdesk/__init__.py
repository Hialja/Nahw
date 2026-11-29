"""docdesk — Arabic-first document conversion and cleanup.

The premise: Arabic PDFs are hostile to text extraction. Letters are often
stored as individually positioned glyphs, so naive extraction returns
"الف صل" instead of "الفصل", and the reading order is frequently visual
rather than logical. Off-the-shelf PDF->DOCX converters therefore produce
truncated, reordered text.

docdesk renders the page and reads it back with an Arabic OCR model, which
sidesteps the broken text layer entirely.
"""

__version__ = "0.1.0"
