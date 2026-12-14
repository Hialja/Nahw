"""Regression tests for font embedding (bug BV-02).

Font embedding is disabled because the previous implementation produced
DOCX files that refuse to open in LibreOffice/Word whenever Noto fonts
happened to be installed on the build machine. Until embedding is
re-implemented correctly per ECMA-376 (tracked as T-FONT-02),
``embed_fonts`` must be a no-op that leaves the package untouched so
output always opens.
"""

from __future__ import annotations

import re
import tempfile
import unittest
import zipfile
from pathlib import Path

import pymupdf

from docdesk.layout import build_layout


def _make_pdf(path: Path) -> None:
    doc = pymupdf.open()
    page = doc.new_page(width=595, height=842)
    page.insert_text((60, 100,), "المحكمة قررت", fontsize=13, fontname="helv")
    doc.save(str(path))
    doc.close()


class FontEmbeddingTests(unittest.TestCase):
    """embed_fonts must not corrupt the DOCX package when fonts are present."""

    def test_embed_fonts_is_a_no_op_when_fonts_present(self):
        # Noto Naskh Arabic is installed at the Arch-style path on this
        # machine, which was the BV-02 trigger: the old code would embed and
        # produce an unopenable file. With embedding disabled, the package
        # must be left byte-identical apart from the legitimate writers.
        with tempfile.TemporaryDirectory() as tmp:
            pdf = Path(tmp) / "in.pdf"
            out = Path(tmp) / "out.docx"
            _make_pdf(pdf)
            build_layout(str(pdf), str(out), no_ocr=True)

            with zipfile.ZipFile(out) as zf:
                # A valid package: no corrupt entries.
                self.assertIsNone(zf.testzip())
                names = set(zf.namelist())
                # No font parts may be added while embedding is disabled.
                self.assertFalse(any(n.startswith("word/fonts/") for n in names))
                settings = zf.read("word/settings.xml").decode("utf-8", "replace")
                # w:fontEmbed belongs nowhere (fonts go in fontTable.xml);
                # settings.xml must not declare embedded fonts.
                self.assertNotIn("fontEmbed", settings)
                rels = zf.read("word/_rels/document.xml.rels").decode("utf-8", "replace")

        # Every relationship Id must be unique and non-colliding.
        ids = re.findall(r'Id="(rId\d+)"', rels)
        self.assertTrue(ids, "expected relationship IDs in document.xml.rels")
        self.assertEqual(len(ids), len(set(ids)), "duplicate relationship Id: %r" % ids)

    def test_document_opens_after_font_step(self):
        # smoke: the post-processing pipeline (build_layout -> embed_fonts ->
        # harden_rtl -> split_mixed_runs) must yield a well-formed zip.
        with tempfile.TemporaryDirectory() as tmp:
            pdf = Path(tmp) / "in.pdf"
            out = Path(tmp) / "out.docx"
            _make_pdf(pdf)
            build_layout(str(pdf), str(out), no_ocr=True)
            self.assertTrue(out.is_file())
            self.assertGreater(out.stat().st_size, 0)
            with zipfile.ZipFile(out) as zf:
                self.assertIsNone(zf.testzip())
                self.assertIn("word/document.xml", zf.namelist())


if __name__ == "__main__":
    unittest.main()
