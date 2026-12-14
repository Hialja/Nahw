"""Production regression tests.

Run from the tool/ directory:

    python -m unittest discover -s tests -v

The suite deliberately covers the failures that a visual check cannot see:
uneditable text, broken input, lost word boundaries and invalid Word markup.
"""

from __future__ import annotations

import json
import os
import re
from copy import deepcopy
import shutil
import tempfile
import unittest
import zipfile
from unittest.mock import patch
from collections import Counter
from pathlib import Path

import pymupdf
from docx import Document
from docx.oxml.ns import qn
from lxml import etree

from docdesk.clean import DEFAULT_FONT
from docdesk.cli import CliError, _open, _tessdata, build_parser
from docdesk.coverage import (
    compare_number_groups,
    docx_words,
    measure,
    normalise,
    source_words,
)
from docdesk.docxbuild import build
from docdesk.layout import (
    FAINT_OPACITY,
    _logical_mixed,
    _logical_rtl,
    _trace_opacity,
    build_layout,
)
from docdesk.ocr import OcrFailure, Line, Para, elements_from_text_page, require_languages
from docdesk.pdftext import clean_text, mark_tokens, split_tokens

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
VML_NS = "urn:schemas-microsoft-com:vml"
WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
WPS_NS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"


def document_root(path: Path):
    with zipfile.ZipFile(path) as zf:
        return etree.fromstring(zf.read("word/document.xml"))


def word_xml_roots(path: Path):
    """Every XML part that could contain shapes or frames."""
    with zipfile.ZipFile(path) as zf:
        for name in zf.namelist():
            if name.startswith("word/") and name.endswith(".xml"):
                yield name, etree.fromstring(zf.read(name))


def find_naskh_font() -> Path | None:
    """Find a regular Naskh face wherever the distro installed it."""
    roots = [
        Path("/usr/share/fonts"),
        Path("/usr/local/share/fonts"),
        Path.home() / ".fonts",
        Path.home() / ".local/share/fonts",
    ]
    for root in roots:
        if not root.is_dir():
            continue
        for candidate in root.rglob("*Naskh*"):
            name = candidate.name.lower()
            if (
                candidate.is_file()
                and candidate.suffix.lower() in {".ttf", ".otf"}
                and "regular" in name
            ):
                return candidate
    return None


NUMBER_GROUP_RE = re.compile(r"\d+(?:[/.\-:,]\d+)+")


def docx_paragraph_texts(path: Path) -> list[str]:
    """Text one paragraph/text box at a time, without gluing adjacent boxes."""
    root = document_root(path)
    boxes = list(root.iter(f"{{{W_NS}}}txbxContent"))
    paragraphs = (
        [p for box in boxes for p in box.iter(f"{{{W_NS}}}p")]
        if boxes
        else list(root.iter(f"{{{W_NS}}}p"))
    )
    return [
        "".join(t.text or "" for t in para.iter(f"{{{W_NS}}}t"))
        for para in paragraphs
    ]


def number_groups_in_docx(path: Path) -> list[str]:
    """Whole number groups, read one paragraph/text box at a time."""
    groups: list[str] = []
    for text in docx_paragraph_texts(path):
        groups.extend(NUMBER_GROUP_RE.findall(text))
    return groups


def presentation_forms_in_docx(path: Path) -> list[str]:
    root = document_root(path)
    text = "".join(t.text or "" for t in root.iter(f"{{{W_NS}}}t"))
    return [
        ch
        for ch in text
        if 0xFB50 <= ord(ch) <= 0xFDFF or 0xFE70 <= ord(ch) <= 0xFEFF
    ]


def make_pdf(path: Path, lines: list[str], *, faint: bool = False) -> None:
    doc = pymupdf.open()
    page = doc.new_page(width=595, height=842)
    for i, line in enumerate(lines):
        page.insert_text((60, 100 + i * 30), line, fontsize=13, fontname="helv")
    if faint:
        page.insert_text(
            (60, 500),
            "COPIED DRAFT",
            fontsize=70,
            fontname="helv",
            color=(0.5, 0.5, 0.5),
            fill_opacity=0.1,
            morph=(
                pymupdf.Point(300, 500),
                pymupdf.Matrix(1, 1).prerotate(45),
            ),
        )
    doc.save(str(path))
    doc.close()


class TraceOpacityTests(unittest.TestCase):
    def test_large_watermark_does_not_steal_body_text(self):
        # A huge diagonal trace overlaps a body line more than the body's own
        # trace. The old largest-overlap rule baked that line into the image.
        body = (pymupdf.Rect(60, 100, 200, 115), 1.0, "الطرف الأول")
        watermark = (pymupdf.Rect(50, 50, 550, 550), 0.1, "DRAFT")
        self.assertEqual(_trace_opacity((60, 100, 200, 115), [watermark, body]), 1.0)

    def test_faint_word_excluded_from_source_coverage(self):
        with tempfile.TemporaryDirectory() as tmp:
            pdf = Path(tmp) / "faint.pdf"
            make_pdf(pdf, ["CONTRACT FINAL"], faint=True)
            with pymupdf.open(str(pdf)) as doc:
                words = source_words(doc)
        self.assertIn("CONTRACT", words)
        self.assertNotIn("COPIED", words)


class CoverageTests(unittest.TestCase):
    def test_missing_words_are_measured_not_assumed(self):
        result = measure(["المحكمة", "التاريخ", "القاضي"], ["المحكمة", "التاريخ"])
        self.assertEqual(result["source_words"], 3)
        self.assertEqual(result["missing_count"], 1)
        self.assertEqual(result["missing_words"], ["القاضي"])
        self.assertAlmostEqual(result["coverage"], 66.67, places=2)

    def test_punctuation_does_not_hide_a_word(self):
        self.assertEqual(normalise("ملف.docx"), normalise("ملف.docx "))
        self.assertEqual(normalise("إلى"), normalise("إلى"))

    def test_script_digit_boundaries_are_split_before_scoring(self):
        # PyMuPDF emits "نوفمبر24" as one word; the DOCX correctly holds two
        # editable boxes. The gate must not count that as a missing word.
        result = measure(["نوفمبر24", "جانفي10"], ["نوفمبر", "24", "جانفي", "10"])
        self.assertEqual(result["coverage"], 100.0)
        self.assertEqual(result["missing_count"], 0)

    def test_reversed_number_group_fails_runtime_check(self):
        result = compare_number_groups(["18642/2026"], ["2026/18642"])
        self.assertEqual(result["status"], "fail")
        self.assertEqual(result["missing"], ["18642/2026"])
        self.assertEqual(result["extra"], ["2026/18642"])

    def test_single_digits_are_not_ignored(self):
        # A digit-only token is a real legal value, not a single-letter token
        # to be discarded. Dropping the old len(n) > 1 filter keeps it visible.
        result = measure(["2026"], ["202"])
        self.assertEqual(result["missing_words"], ["2026"])
        self.assertEqual(result["coverage"], 0.0)

    def test_latin_and_arabic_are_split_even_when_glued(self):
        self.assertEqual(
            split_tokens(["salahالحريف"]), ["salah", "الحريف"]
        )
        self.assertEqual(
            measure(["salahالحريف"], ["salah", "الحريف"])["coverage"], 100.0
        )

    def test_reversed_watermark_tokens_are_recognised(self):
        # Watermark text can be stored in reversed visual order.
        marks = mark_tokens("تجريبي نموذج")
        self.assertIn("نموذج", marks)
        self.assertIn("تجريبي", marks)

    def test_docx_words_includes_textboxes(self):
        with tempfile.TemporaryDirectory() as tmp:
            pdf = Path(tmp) / "in.pdf"
            out = Path(tmp) / "out.docx"
            make_pdf(pdf, ["COURT DECISION", "PARTY NAME"])
            build_layout(str(pdf), str(out), no_ocr=True)
            words = docx_words(out)
        self.assertIn("COURT", words)
        self.assertIn("PARTY", words)


class RenderModeTests(unittest.TestCase):
    """The two writers are independent and must not leak each other's markup."""

    def test_layout_uses_drawingml_without_any_vml(self):
        with tempfile.TemporaryDirectory() as tmp:
            pdf, out = Path(tmp) / "in.pdf", Path(tmp) / "out.docx"
            make_pdf(pdf, ["المحكمة قررت", "التاريخ 2026"], faint=True)
            build_layout(str(pdf), str(out), no_ocr=True)
            parts = list(word_xml_roots(out))
            root = document_root(out)
        for _name, part in parts:
            self.assertEqual(len(part.findall(f".//{{{W_NS}}}pict")), 0)
            for element in part.iter():
                self.assertNotEqual(etree.QName(element).namespace, VML_NS)
        self.assertGreater(len(root.findall(f".//{{{W_NS}}}drawing")), 0)
        self.assertGreater(len(root.findall(f".//{{{WP_NS}}}anchor")), 0)
        self.assertGreater(len(root.findall(f".//{{{WPS_NS}}}wsp")), 0)
        self.assertGreater(len(root.findall(f".//{{{W_NS}}}txbxContent")), 0)
        self.assertGreater(len(root.findall(f".//{{{A_NS}}}blip")), 0)

    def test_compatible_uses_only_ordinary_paragraphs(self):
        with tempfile.TemporaryDirectory() as tmp:
            pdf, out = Path(tmp) / "in.pdf", Path(tmp) / "out.docx"
            make_pdf(pdf, ["COURT DECISION 2026", "PARTY NAME"])
            args = build_parser().parse_args(
                ["pdf2docx", str(pdf), "-o", str(out), "--no-ocr",
                 "--mode", "compatible"]
            )
            code = _run(args)
            parts = list(word_xml_roots(out))
            root = document_root(out)
            words = docx_words(out)
        self.assertEqual(code, 0)
        for _name, part in parts:
            for namespace in (VML_NS, WP_NS, WPS_NS):
                for element in part.iter():
                    self.assertNotEqual(etree.QName(element).namespace, namespace)
        self.assertEqual(len(root.findall(f".//{{{W_NS}}}drawing")), 0)
        self.assertEqual(len(root.findall(f".//{{{W_NS}}}framePr")), 0)
        self.assertGreater(len(root.findall(f".//{{{W_NS}}}p")), 0)
        self.assertIn("COURT", words)

    def test_text_alias_uses_compatible_writer(self):
        with tempfile.TemporaryDirectory() as tmp:
            pdf, out = Path(tmp) / "in.pdf", Path(tmp) / "out.docx"
            report = Path(tmp) / "report.json"
            make_pdf(pdf, ["COURT DECISION"])
            args = build_parser().parse_args(
                ["pdf2docx", str(pdf), "-o", str(out), "--no-ocr",
                 "--mode", "text", "--report", str(report)]
            )
            summary = args.func(args)
            root = document_root(out)
            mode = json.loads(report.read_text())["mode"]
        self.assertEqual(summary["mode"], "compatible")
        self.assertEqual(mode, "compatible")
        self.assertEqual(len(root.findall(f".//{{{W_NS}}}drawing")), 0)


class Docx2PdfTests(unittest.TestCase):
    """DOCX -> PDF must use ONLYOFFICE's headless converter."""

    def test_x2t_discovery_honours_env_override(self):
        from docdesk.cli import _x2t

        with tempfile.TemporaryDirectory() as tmp:
            fake = Path(tmp) / "x2t"
            fake.write_text("not executed")
            with patch.dict(os.environ, {"X2T_BIN": str(fake)}):
                self.assertEqual(_x2t(), fake.resolve())

    def test_onlyoffice_roundtrip(self):
        from docdesk.cli import _x2t

        try:
            _x2t()
        except CliError:
            self.skipTest("ONLYOFFICE x2t is not installed")
        with tempfile.TemporaryDirectory() as tmp:
            docx, pdf = Path(tmp) / "in.docx", Path(tmp) / "out.pdf"
            document = Document()
            document.add_paragraph("مرحبا ONLYOFFICE")
            document.save(docx)
            args = build_parser().parse_args(
                ["docx2pdf", str(docx), "-o", str(pdf)]
            )
            code = _run(args)
            self.assertEqual(code, 0)
            with pymupdf.open(pdf) as rendered:
                self.assertEqual(len(rendered), 1)
                self.assertIn("ONLYOFFICE", rendered[0].get_text())


class RtlTextTests(unittest.TestCase):
    """Visual PDF order must be converted back to logical RTL order."""

    def test_leading_pdf_period_moves_to_the_end(self):
        self.assertEqual(_logical_rtl(".الجملة"), "الجملة.")
        self.assertEqual(_logical_rtl("  ،كلمة"), "كلمة،")
        self.assertEqual(_logical_rtl("."), ".")

    def test_mixed_span_is_one_logical_box(self):
        pdf = FIXTURE_DIR / "mock_arabic_legal_contract.pdf"
        if not pdf.is_file():
            self.skipTest("contract fixture not present")
        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp) / "out.docx"
            build_layout(str(pdf), str(out), no_ocr=True)
            texts = [
                "".join(t.text or "" for t in tc.iter(qn("w:t")))
                for tc in document_root(out).iter(f"{{{W_NS}}}txbxContent")
            ]
        case = [t for t in texts if "0457" in t and "2026" in t]
        self.assertEqual(len(case), 1)
        self.assertIn("2026/ق/0457", case[0])
        self.assertNotIn("//", case[0])

    def test_logical_mixed_orders_date_runs(self):
        pdf = FIXTURE_DIR / "mock_arabic_court_judgment.pdf"
        if not pdf.is_file():
            self.skipTest("judgment fixture not present")
        doc = pymupdf.open(pdf)
        try:
            found = []
            for page in doc:
                for block in page.get_text("rawdict")["blocks"]:
                    if block["type"] != 0:
                        continue
                    for line in block["lines"]:
                        for span in line["spans"]:
                            if "2026/11/24" in "".join(c["c"] for c in span["chars"]):
                                found.append(_logical_mixed(span["chars"]))
        finally:
            doc.close()
        self.assertTrue(found)
        self.assertIn("2026/11/24", found[0])

    def test_layout_footer_latin_phrase_keeps_its_order_and_a_space(self):
        pdf = FIXTURE_DIR / "mock_arabic_court_judgment.pdf"
        if not pdf.is_file():
            self.skipTest("judgment fixture not present")
        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp) / "out.docx"
            build_layout(str(pdf), str(out), no_ocr=True)
            texts = [
                "".join(t.text or "" for t in tc.iter(qn("w:t")))
                for tc in document_root(out).iter(f"{{{W_NS}}}txbxContent")
            ]
        footers = [t for t in texts if "MOCK DOCUMENT" in t]
        self.assertTrue(footers)
        self.assertIn("MOCK DOCUMENT - FOR TESTING ONLY", footers[0])
        self.assertIn("له MOCK DOCUMENT", footers[0])
        self.assertNotIn("لهMOCK", footers[0])

    def test_compatible_footer_keeps_page_number_after_arabic_label(self):
        pdf = FIXTURE_DIR / "mock_arabic_legal_case_report.pdf"
        if not pdf.is_file():
            self.skipTest("case-report fixture not present")
        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp) / "out.docx"
            args = build_parser().parse_args(
                ["pdf2docx", str(pdf), "-o", str(out), "--no-ocr",
                 "--mode", "compatible"]
            )
            code = _run(args)
            text = "\n".join(docx_paragraph_texts(out))
        self.assertEqual(code, 0)
        self.assertIn("صفحة 1 من 4", text)
        self.assertIn("MOCK DOCUMENT - FOR TESTING ONLY", text)

    def test_mostly_latin_span_keeps_accented_words(self):
        pdf = FIXTURE_DIR / "mock_sworn_translator_file.pdf"
        if not pdf.is_file():
            self.skipTest("translator fixture not present")
        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp) / "out.docx"
            build_layout(str(pdf), str(out), no_ocr=True)
            words = docx_words(out)
        self.assertIn("étranger", words)
        self.assertIn("français", words)

    def test_adjacent_arabic_runs_do_not_glue(self):
        pdf = FIXTURE_DIR / "mock_arabic_legal_case_report.pdf"
        if not pdf.is_file():
            self.skipTest("case-report fixture not present")
        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp) / "out.docx"
            build_layout(str(pdf), str(out), no_ocr=True)
            words = docx_words(out)
        self.assertIn("البند", words)
        self.assertIn("المطلوب", words)

    def test_layout_runs_declare_complex_script_font(self):
        # Word reads w:cs for Arabic. Removing it cleaned up one renderer's
        # PDF text layer but changed the actual DOCX font and line wrapping, so
        # the DOCX keeps w:cs.
        pdf = FIXTURE_DIR / "mock_arabic_legal_contract.pdf"
        if not pdf.is_file():
            self.skipTest("contract fixture not present")
        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp) / "out.docx"
            build_layout(str(pdf), str(out), no_ocr=True)
            root = document_root(out)
        values = [
            fonts.get(qn("w:cs"))
            for fonts in root.iter(f"{{{W_NS}}}rFonts")
        ]
        self.assertTrue(values)
        self.assertTrue(all(value == DEFAULT_FONT for value in values if value))

    def test_tidy_line_spacing_removes_space_before_arabic_punct(self):
        from docdesk.pdftext import tidy_line_spacing

        # Arabic-majority: no space before the comma.
        self.assertEqual(
            tidy_line_spacing("للقضاء ، المنتضبة ، والعدالة"),
            "للقضاء، المنتضبة، والعدالة",
        )
        # A space after the comma is kept; only the leading one is removed.
        self.assertEqual(tidy_line_spacing("كلمة ، كلمة"), "كلمة، كلمة")
        # Latin-majority text keeps its spacing (e.g. "document . pdf").
        self.assertEqual(
            tidy_line_spacing("Item . Page . 1"), "Item . Page . 1"
        )
        # Non-Arabic punctuation is untouched.
        self.assertEqual(tidy_line_spacing("text . more"), "text . more")


class BadInputTests(unittest.TestCase):
    def test_truncated_pdf_is_rejected(self):
        with tempfile.TemporaryDirectory() as tmp:
            pdf = Path(tmp) / "bad.pdf"
            make_pdf(pdf, ["عقد"])
            pdf.write_bytes(pdf.read_bytes()[:400])
            with self.assertRaises(CliError) as caught:
                _open(str(pdf))
        self.assertIn("damaged", str(caught.exception))

    def test_encrypted_pdf_needs_password(self):
        with tempfile.TemporaryDirectory() as tmp:
            pdf = Path(tmp) / "locked.pdf"
            doc = pymupdf.open()
            doc.new_page().insert_text((50, 50), "secret")
            doc.save(
                str(pdf),
                encryption=pymupdf.PDF_ENCRYPT_AES_256,
                user_pw="s3cret",
                owner_pw="owner",
            )
            doc.close()
            with self.assertRaises(CliError):
                _open(str(pdf))
            with _open(str(pdf), password="s3cret") as unlocked:
                self.assertEqual(unlocked.page_count, 1)

    def test_page_limit_is_enforced(self):
        with tempfile.TemporaryDirectory() as tmp:
            pdf = Path(tmp) / "two.pdf"
            doc = pymupdf.open()
            doc.new_page()
            doc.new_page()
            doc.save(str(pdf))
            doc.close()
            with self.assertRaises(CliError):
                _open(str(pdf), max_pages=1)

    def test_cli_exits_nonzero_on_bad_input(self):
        parser = build_parser()
        with tempfile.TemporaryDirectory() as tmp:
            pdf = Path(tmp) / "bad.pdf"
            pdf.write_bytes(b"%PDF-1.7 truncated")
            args = parser.parse_args(["pdf2docx", str(pdf), "-o", str(Path(tmp) / "o.docx")])
            self.assertNotEqual(_run(args), 0)


def _run(args) -> int:
    try:
        args.func(args)
        return 0
    except CliError as exc:
        return exc.exit_code


FIXTURES = [
    "mock_arabic_court_judgment.pdf",
    "mock_arabic_legal_case_report.pdf",
    "mock_arabic_legal_contract.pdf",
    "mock_arabic_legal_notice.pdf",
    "mock_sworn_translator_file.pdf",
]
FIXTURE_DIR = Path(__file__).resolve().parents[1] / "test-files"


class RealFixtureTests(unittest.TestCase):
    """The gate must pass on the five real Arabic PDFs, in both modes.

    Tiny synthetic Helvetica PDFs cannot catch a fused "نوفمبر24" token or a
    watermark rule that deletes real words such as مدني. This test is the
    regression net for exactly those two failures.
    """

    def test_every_fixture_passes_the_98_percent_gate(self):
        missing = [name for name in FIXTURES if not (FIXTURE_DIR / name).is_file()]
        if missing:
            self.skipTest(f"fixtures not present: {', '.join(missing)}")
        parser = build_parser()
        for name in FIXTURES:
            source_groups: list[str] = []
            source_text: list[str] = []
            with pymupdf.open(FIXTURE_DIR / name) as pdf:
                for page in pdf:
                    text = page.get_text("text")
                    source_text.append(text)
                    source_groups.extend(NUMBER_GROUP_RE.findall(text))
            source = "\n".join(source_text)
            for mode in ("layout", "compatible"):
                with self.subTest(fixture=name, mode=mode), tempfile.TemporaryDirectory() as tmp:
                    out = Path(tmp) / "out.docx"
                    args = parser.parse_args(
                        [
                            "pdf2docx",
                            str(FIXTURE_DIR / name),
                            "-o",
                            str(out),
                            "--no-ocr",
                            "--mode",
                            mode,
                        ]
                    )
                    self.assertEqual(_run(args), 0)
                    report = json.loads(out.with_suffix(".report.json").read_text())
                    self.assertGreaterEqual(report["coverage"]["coverage"], 98.0)
                    self.assertEqual(report["coverage"]["status"], "pass")
                    # Word coverage is an unordered token set: a reversed
                    # `18642/2026` still scores 100%. Compare whole groups, not
                    # digits, so their internal order and spelling must match.
                    # Table cell order can differ in compatible mode, hence a
                    # multiset rather than a positional list.
                    self.assertEqual(
                        Counter(number_groups_in_docx(out)), Counter(source_groups)
                    )
                    self.assertFalse(presentation_forms_in_docx(out))
                    docx_text = "\n".join(docx_paragraph_texts(out))
                    if "MOCK DOCUMENT - FOR TESTING ONLY" in source:
                        self.assertIn(
                            "MOCK DOCUMENT - FOR TESTING ONLY", docx_text
                        )

    def test_faint_word_rule_keeps_real_content(self):
        # The old 70%-letter-overlap rule deleted مدني and وأربعين because
        # their letters occur in the watermark. Position plus whole-token
        # match must not do that.
        from docdesk.ocr import _faint_regions, _is_faint_word

        doc = pymupdf.open()
        page = doc.new_page()
        page.insert_text(
            (50, 50), "COPIED DRAFT", fontsize=40, fontname="helv", fill_opacity=0.1
        )
        faint = _faint_regions(page)
        doc.close()
        box = (50, 40, 300, 60)
        self.assertTrue(_is_faint_word(box, "COPIED", faint))
        self.assertFalse(_is_faint_word(box, "مدني", faint))
        self.assertFalse(_is_faint_word(box, "وأربعين", faint))

    def test_a_line_with_one_watermark_word_is_not_dropped(self):
        from docdesk.ocr import _faint_regions, _is_faint_word

        font = find_naskh_font()
        if font is None:
            self.skipTest("Noto Naskh Arabic font not installed")
        doc = pymupdf.open()
        page = doc.new_page()
        page.insert_font(fontname="naskh", fontfile=str(font))
        page.insert_text(
            (50, 50), "نموذج تجريبي", fontsize=40, fontname="naskh", fill_opacity=0.1
        )
        faint = _faint_regions(page)
        doc.close()
        box = (50, 40, 300, 60)
        self.assertTrue(_is_faint_word(box, "نموذج تجريبي", faint))
        self.assertFalse(_is_faint_word(box, "نموذج القرار", faint))


class TextModeTests(unittest.TestCase):
    def test_mixed_arabic_latin_word_is_split_by_character_position(self):
        pdf = FIXTURE_DIR / "mock_arabic_court_judgment.pdf"
        if not pdf.is_file():
            self.skipTest("judgment fixture not present")
        # Use the CLI so faint-word filtering and scaling match production.
        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp) / "out.docx"
            args = build_parser().parse_args(
                ["pdf2docx", str(pdf), "-o", str(out), "--no-ocr",
                 "--mode", "compatible"]
            )
            code = _run(args)
            text = "\n".join(docx_paragraph_texts(out))
        self.assertEqual(code, 0)
        self.assertIn("صفحة 1 MOCK DOCUMENT", text)

    def test_round_stamp_letters_are_read_in_order(self):
        pdf = FIXTURE_DIR / "mock_sworn_translator_file.pdf"
        if not pdf.is_file():
            self.skipTest("translator fixture not present")
        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp) / "out.docx"
            args = build_parser().parse_args(
                ["pdf2docx", str(pdf), "-o", str(out), "--no-ocr",
                 "--mode", "compatible"]
            )
            code = _run(args)
            text = "\n".join(docx_paragraph_texts(out))
        self.assertEqual(code, 0)
        self.assertIn("\nT R A D U C T R I C E A S S E R M E N T É E\n", text)
        self.assertIn("\nR I M B E N Y O U S S E F\n", text)

    def test_arabic_parenthesised_date_keeps_order(self):
        pdf = FIXTURE_DIR / "mock_sworn_translator_file.pdf"
        if not pdf.is_file():
            self.skipTest("translator fixture not present")
        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp) / "out.docx"
            args = build_parser().parse_args(
                ["pdf2docx", str(pdf), "-o", str(out), "--no-ocr",
                 "--mode", "compatible"]
            )
            code = _run(args)
            text = "\n".join(docx_paragraph_texts(out))
        self.assertEqual(code, 0)
        self.assertIn("(14/03/1991) مكان الولادة", text)
        self.assertNotIn("من E شهر", text)

    def test_presentation_forms_and_french_punctuation(self):
        self.assertEqual(clean_text("ﻗﺎﻧﻮﻧﻴﺔ"), "قانونية")
        self.assertEqual(
            clean_text("Je soussignée, Rim BEN YOUSSEF,"),
            "Je soussignée, Rim BEN YOUSSEF,",
        )

    def test_digital_page_keeps_word_boundaries(self):
        with tempfile.TemporaryDirectory() as tmp:
            pdf = Path(tmp) / "table.pdf"
            doc = pymupdf.open()
            page = doc.new_page(width=595, height=842)
            for r, row in enumerate(
                [("البند", "القيمة"), ("رسوم", "2026"), ("ضريبة", "1500")]
            ):
                for c, value in enumerate(row):
                    x, y = 60 + c * 200, 100 + r * 35
                    page.draw_rect(pymupdf.Rect(x, y, x + 200, y + 35), width=0.6)
                    page.insert_text((x + 5, y + 22), value, fontsize=12, fontname="helv")
            for i in range(3):
                page.insert_text(
                    (60, 260 + i * 30),
                    f"فقرة قانونية رقم {i} في المستند",
                    fontsize=12,
                    fontname="helv",
                )
            doc.save(str(pdf))
            doc.close()
            with pymupdf.open(str(pdf)) as opened:
                page = opened[0]
                elements = elements_from_text_page(page, dpi=300)
                self.assertGreaterEqual(
                    sum(1 for e in elements if isinstance(e, Para)), 2
                )
                self.assertTrue(any(not isinstance(e, Para) for e in elements))
                source = source_words(opened)

            out = Path(tmp) / "out.docx"
            build(elements, str(out))
            result = measure(source, docx_words(out))
            self.assertGreaterEqual(result["coverage"], 98.0)

    def test_low_confidence_words_are_highlighted(self):
        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp) / "hl.docx"
            build(
                [
                    Para(
                        lines=[
                            Line(
                                text="مشكوك 2026",
                                bbox=(0, 0, 40, 10),
                                size_pt=12,
                                confidence=12,
                                low_words=["مشكوك"],
                            )
                        ]
                    )
                ],
                str(out),
            )
            with zipfile.ZipFile(out) as zf:
                root = etree.fromstring(zf.read("word/document.xml"))
            highlights = root.findall(f".//{{{W_NS}}}highlight")
            self.assertTrue(highlights)
            self.assertEqual(highlights[0].get(f"{{{W_NS}}}val"), "yellow")
            joined = "".join(t.text or "" for t in root.findall(f".//{{{W_NS}}}t"))
            self.assertIn("2026", joined)


class SchemaTests(unittest.TestCase):
    def test_layout_output_has_no_known_invalid_markup(self):
        with tempfile.TemporaryDirectory() as tmp:
            pdf, out = Path(tmp) / "in.pdf", Path(tmp) / "out.docx"
            make_pdf(pdf, ["المحكمة قررت", "التاريخ 2026"])
            build_layout(str(pdf), str(out), no_ocr=True)
            with zipfile.ZipFile(out) as zf:
                xml = zf.read("word/document.xml")
        root = etree.fromstring(xml)
        for ppr in root.findall(f".//{{{W_NS}}}pPr"):
            self.assertIsNone(ppr.get(f"{{{W_NS}}}spacing"))
            self.assertIsNone(ppr.find(f"{{{W_NS}}}noWrap"))

    def test_schema_validation_when_xsd_available(self):
        xsd = os.environ.get("DOCDESK_WML_XSD") or str(
            Path(__file__).parent / "schemas" / "ooxml" / "wml.xsd"
        )
        if not Path(xsd).is_file():
            self.skipTest("ECMA-376 schemas are missing from tests/schemas")
        schema = etree.XMLSchema(etree.parse(xsd))
        for mode in ("layout", "compatible"):
            with self.subTest(mode=mode), tempfile.TemporaryDirectory() as tmp:
                pdf, out = Path(tmp) / "in.pdf", Path(tmp) / "out.docx"
                make_pdf(pdf, ["المحكمة قررت", "التاريخ 2026"])
                args = build_parser().parse_args(
                    ["pdf2docx", str(pdf), "-o", str(out), "--no-ocr",
                     "--mode", mode]
                )
                _run(args)
                root = document_root(out)
                # ECMA-376 does not publish the Microsoft wps extension schema.
                # The DrawingML structure is asserted in RenderModeTests, so
                # strip only that extension and strictly validate the WML layer.
                check = deepcopy(root)
                for data in check.iter(f"{{{A_NS}}}graphicData"):
                    for shape in data.findall(f"{{{WPS_NS}}}wsp"):
                        data.remove(shape)
                self.assertTrue(schema.validate(check), str(schema.error_log))


class OcrPathTests(unittest.TestCase):
    def test_ocr_path_is_exercised_with_ground_truth(self):
        if not shutil.which("tesseract"):
            self.skipTest("tesseract not installed")
        with tempfile.TemporaryDirectory() as tmp:
            pdf = Path(tmp) / "scan.pdf"
            # Rendered text, then re-read through OCR with --force-ocr: this is
            # a smoke test of the path, not a real-scan accuracy benchmark.
            doc = pymupdf.open()
            page = doc.new_page()
            page.insert_text((60, 100), "THE COURT DECIDED 2026", fontsize=16, fontname="helv")
            doc.save(str(pdf))
            doc.close()
            out = Path(tmp) / "o.docx"
            args = build_parser().parse_args(
                ["pdf2docx", str(pdf), "-o", str(out), "--force-ocr"]
            )
            code = _run(args)
            report = json.loads(out.with_suffix(".report.json").read_text())
        self.assertEqual(code, 0)
        # Exact OCR digits are not asserted here; this proves the review
        # report reads numbers back from the DOCX when there is no text layer.
        self.assertTrue(report["numbers"])

    def test_blank_scan_fails_instead_of_writing_empty_docx(self):
        if not shutil.which("tesseract"):
            self.skipTest("tesseract not installed")
        with tempfile.TemporaryDirectory() as tmp:
            pdf = Path(tmp) / "blank.pdf"
            out = Path(tmp) / "o.docx"
            doc = pymupdf.open()
            doc.new_page()
            doc.save(str(pdf))
            doc.close()
            args = build_parser().parse_args(
                ["pdf2docx", str(pdf), "-o", str(out), "--force-ocr"]
            )
            self.assertEqual(_run(args), 6)
            self.assertFalse(out.exists())

    def test_tessdata_discovery_honours_explicit_folder(self):
        old = os.environ.get("TESSDATA_PREFIX")
        try:
            with tempfile.TemporaryDirectory() as tmp:
                Path(tmp, "ara.traineddata").write_bytes(b"model")
                self.assertEqual(_tessdata(tmp), tmp)
                self.assertEqual(os.environ.get("TESSDATA_PREFIX"), tmp)
        finally:
            if old is None:
                os.environ.pop("TESSDATA_PREFIX", None)
            else:
                os.environ["TESSDATA_PREFIX"] = old

    def test_missing_language_fails_with_clean_error(self):
        with self.assertRaises(OcrFailure) as caught:
            require_languages(("no-such-language",))
        self.assertIn("language data missing", str(caught.exception))


class BenchmarkTests(unittest.TestCase):
    def test_failed_page_scores_zero_and_empty_numbers_are_none(self):
        import sys

        sys.path.insert(0, str(Path(__file__).resolve().parent))
        from benchmark_ocr import score_counts

        empty = score_counts(Counter(), Counter(), Counter(), Counter())
        self.assertEqual(empty["word_recall"], 0.0)
        self.assertIsNone(empty["number_accuracy"])

        failed = score_counts(
            Counter({"المحكمة": 2, "2026": 1}),
            Counter(),
            Counter({"2026": 1}),
            Counter(),
        )
        self.assertEqual(failed["word_recall"], 0.0)
        self.assertEqual(failed["number_accuracy"], 0.0)
        self.assertEqual(failed["missing_numbers"], ["2026"])


class Bv05PageLevelChecksTests(unittest.TestCase):
    """Bug BV-05: an OCR page must not switch off the coverage/number checks
    for the digital pages in a mixed document."""

    @staticmethod
    def _make_mixed_pdf(path: Path) -> None:
        """Page 1-2: digital Arabic (>40 chars so they use the text layer).
        Page 3: scanned (image-only, needs OCR)."""
        doc = pymupdf.open()
        for i in range(2):
            page = doc.new_page(width=595, height=842)
            page.insert_text(
                (60, 100 + i * 300),
                "المحكمة الابتدائية في القضية رقم 4815 والقرار النهائي الصادر عنها",
                fontsize=14,
                fontname="helv",
            )
        # Scanned page: render text to an image and insert it (no text layer).
        scan_src = pymupdf.open()
        spage = scan_src.new_page()
        spage.insert_text((60, 100), "قضية رقم 9991", fontsize=14, fontname="helv")
        pix = spage.get_pixmap(dpi=150, colorspace=pymupdf.csGRAY, alpha=False)
        scan_src.close()
        page = doc.new_page(width=595, height=842)
        page.insert_image(page.rect, stream=pix.tobytes("png"))
        doc.save(str(path))
        doc.close()

    def _run_compatible(self, pdf: Path, out: Path) -> int:
        args = build_parser().parse_args(
            ["pdf2docx", str(pdf), "-o", str(out), "--mode", "compatible"]
        )
        return _run(args)

    def test_mixed_document_checks_digital_pages_even_with_ocr_page(self):
        if not shutil.which("tesseract"):
            self.skipTest("tesseract not installed")
        with tempfile.TemporaryDirectory() as tmp:
            pdf = Path(tmp) / "mixed.pdf"
            out = Path(tmp) / "out.docx"
            self._make_mixed_pdf(pdf)
            code = self._run_compatible(pdf, out)
            self.assertEqual(code, 0, "mixed document should convert successfully")
            report = json.loads(out.with_suffix(".report.json").read_text())
            # A scanned page is present, so a review is required.
            self.assertTrue(report["review_required"])
            # Coverage is computed over the digital pages only; they all pass.
            self.assertEqual(report["coverage"]["status"], "pass")
            pages = report["coverage"]["pages"]
            kinds = {p["page"]: p["kind"] for p in pages}
            self.assertEqual(kinds.get(1), "digital")
            self.assertEqual(kinds.get(2), "digital")
            self.assertEqual(kinds.get(3), "ocr")
            # The OCR page is not_applicable individually; it did not disable
            # the digital pages' checks.
            ocr_page = next(p for p in pages if p["page"] == 3)
            self.assertEqual(ocr_page["status"], "not_applicable")
            for p in pages:
                if p["kind"] == "digital":
                    self.assertEqual(p["status"], "pass")

    def test_dropped_digital_page_fails_exit_4(self):
        if not shutil.which("tesseract"):
            self.skipTest("tesseract not installed")
        from docdesk import cli

        original = cli.elements_from_text_page

        def mock_elements(page, dpi=300, faint=None):
            # Simulate page 1's digital words being lost (BV-05 must catch it).
            if page.number == 0:
                return []
            return original(page, dpi=dpi, faint=faint)

        with tempfile.TemporaryDirectory() as tmp:
            pdf = Path(tmp) / "mixed.pdf"
            out = Path(tmp) / "out.docx"
            self._make_mixed_pdf(pdf)
            with patch(
                "docdesk.cli.elements_from_text_page", side_effect=mock_elements
            ):
                code = self._run_compatible(pdf, out)
            self.assertEqual(code, 4, "losing a digital page's words must fail exit 4")
            report = json.loads(out.with_suffix(".report.json").read_text())
            self.assertEqual(report["coverage"]["status"], "fail")
            pages = report["coverage"]["pages"]
            page1 = next(p for p in pages if p["page"] == 1)
            self.assertEqual(page1["kind"], "digital")
            self.assertEqual(page1["status"], "fail")
            # The OCR page is still reported, not_applicable, not the cause.
            ocr_page = next(p for p in pages if p["page"] == 3)
            self.assertEqual(ocr_page["kind"], "ocr")
            self.assertEqual(ocr_page["status"], "not_applicable")


class Bv01FallbackTests(unittest.TestCase):
    """Bug BV-01: an OCR-fallback page must not be dropped from the output."""

    @staticmethod
    def _make_pdf(path: Path, pages_text: list[str]) -> None:
        doc = pymupdf.open()
        for txt in pages_text:
            page = doc.new_page(width=595, height=842)
            page.insert_text((60, 100), txt, fontsize=13, fontname="helv")
        doc.save(str(path))
        doc.close()

    def _force_ocr_failure(self):
        from unittest.mock import patch
        from docdesk import cli
        from docdesk.ocr import OcrFailure

        def mock_ocr(page, **kwargs):
            raise OcrFailure("forced ocr failure")

        return patch("docdesk.cli.ocr_page", side_effect=mock_ocr)

    def test_fallback_page_is_included_and_coverage_checked(self):
        with tempfile.TemporaryDirectory() as tmp:
            pdf = Path(tmp) / "mixed.pdf"
            out = Path(tmp) / "out.docx"
            # Page 1 is long (digital path). Page 2 is short, so it goes to OCR;
            # OCR is forced to fail, so page 2 falls back to its text layer.
            self._make_pdf(
                pdf,
                ["The court hereby orders the defendant to pay the sum", "Contract"],
            )
            with self._force_ocr_failure():
                code = _run(
                    build_parser().parse_args(
                        ["pdf2docx", str(pdf), "-o", str(out), "--mode", "compatible"]
                    )
                )
            self.assertEqual(code, 0)
            self.assertTrue(out.exists())
            report = json.loads(out.with_suffix(".report.json").read_text())
            self.assertEqual(report["coverage"]["status"], "pass")
            kinds = {p["page"]: p["kind"] for p in report["coverage"]["pages"]}
            self.assertEqual(kinds.get(1), "digital")
            self.assertEqual(kinds.get(2), "digital")  # fallback uses text layer
            for p in report["coverage"]["pages"]:
                self.assertEqual(p["status"], "pass")
            with zipfile.ZipFile(out) as zf:
                xml = zf.read("word/document.xml").decode("utf-8", "replace")
            self.assertIn("court hereby orders", xml)
            self.assertIn("Contract", xml)  # fallback page not dropped

    def test_fallback_only_document_produces_non_empty_docx(self):
        with tempfile.TemporaryDirectory() as tmp:
            pdf = Path(tmp) / "fb.pdf"
            out = Path(tmp) / "out.docx"
            self._make_pdf(pdf, ["Contract"])
            with self._force_ocr_failure():
                code = _run(
                    build_parser().parse_args(
                        ["pdf2docx", str(pdf), "-o", str(out), "--mode", "compatible"]
                    )
                )
            self.assertEqual(code, 0)
            self.assertTrue(out.exists())
            self.assertGreater(out.stat().st_size, 0)
            report = json.loads(out.with_suffix(".report.json").read_text())
            self.assertEqual(report["coverage"]["status"], "pass")
            with zipfile.ZipFile(out) as zf:
                xml = zf.read("word/document.xml").decode("utf-8", "replace")
            self.assertIn("Contract", xml)


class LayoutBv05Tests(unittest.TestCase):
    """Bug BV-05 in layout mode: per-page quality checks must not be disabled
    just because another page requires OCR."""

    @staticmethod
    def _make_mixed_layout_pdf(path: Path) -> None:
        """Page 1-2: digital Arabic (>40 chars). Page 3: scanned image-only."""
        doc = pymupdf.open()
        for i in range(2):
            page = doc.new_page(width=595, height=842)
            page.insert_text(
                (60, 100 + i * 300),
                "المحكمة الابتدائية في القضية رقم 4815 والقرار النهائي الصادر عنها",
                fontsize=14,
                fontname="helv",
            )
        # Scanned page: render text to an image and insert it (no text layer).
        scan_src = pymupdf.open()
        spage = scan_src.new_page()
        spage.insert_text((60, 100), "قضية رقم 9991", fontsize=14, fontname="helv")
        pix = spage.get_pixmap(dpi=150, colorspace=pymupdf.csGRAY, alpha=False)
        scan_src.close()
        page = doc.new_page(width=595, height=842)
        page.insert_image(page.rect, stream=pix.tobytes("png"))
        doc.save(str(path))
        doc.close()

    def _run_layout(self, pdf: Path, out: Path) -> int:
        args = build_parser().parse_args(["pdf2docx", str(pdf), "-o", str(out), "--mode", "layout"])
        return _run(args)

    def test_mixed_layout_checks_digital_pages_even_with_ocr_page(self):
        if not shutil.which("tesseract"):
            self.skipTest("tesseract not installed")
        with tempfile.TemporaryDirectory() as tmp:
            pdf = Path(tmp) / "mixed.pdf"
            out = Path(tmp) / "out.docx"
            self._make_mixed_layout_pdf(pdf)
            code = self._run_layout(pdf, out)
            self.assertEqual(code, 0, "mixed layout document should convert successfully")
            report = json.loads(out.with_suffix(".report.json").read_text())
            self.assertTrue(report["review_required"])
            self.assertEqual(report["coverage"]["status"], "pass")
            pages = report["coverage"]["pages"]
            kinds = {p["page"]: p["kind"] for p in pages}
            self.assertEqual(kinds.get(1), "digital")
            self.assertEqual(kinds.get(2), "digital")
            self.assertEqual(kinds.get(3), "ocr")
            ocr_page = next(p for p in pages if p["page"] == 3)
            self.assertEqual(ocr_page["status"], "not_applicable")
            for p in pages:
                if p["kind"] == "digital":
                    self.assertEqual(p["status"], "pass")

    def test_layout_dropped_digital_text_fails_exit_4(self):
        if not shutil.which("tesseract"):
            self.skipTest("tesseract not installed")
        from docdesk import layout

        original = layout._text_spans

        def mock_text_spans(para, page, font, traces):
            if page.number == 0:
                # Simulate page 1's digital words being lost.
                return 0, []
            return original(para, page, font, traces)

        with tempfile.TemporaryDirectory() as tmp:
            pdf = Path(tmp) / "mixed.pdf"
            out = Path(tmp) / "out.docx"
            self._make_mixed_layout_pdf(pdf)
            with patch(
                "docdesk.layout._text_spans", side_effect=mock_text_spans
            ):
                code = self._run_layout(pdf, out)
            self.assertEqual(code, 4, "losing digital page text must fail exit 4")
            report = json.loads(out.with_suffix(".report.json").read_text())
            self.assertEqual(report["coverage"]["status"], "fail")
            page1 = next(p for p in report["coverage"]["pages"] if p["page"] == 1)
            self.assertEqual(page1["kind"], "digital")
            self.assertEqual(page1["status"], "fail")
            self.assertGreater(page1["missing_count"], 0)
            ocr_page = next(p for p in report["coverage"]["pages"] if p["page"] == 3)
            self.assertEqual(ocr_page["kind"], "ocr")
            self.assertEqual(ocr_page["status"], "not_applicable")

    def test_layout_missing_number_fails_exit_5(self):
        if not shutil.which("tesseract"):
            self.skipTest("tesseract not installed")
        from docdesk import layout

        original = layout._text_spans

        def mock_text_spans(para, page, font, traces):
            count, words = original(para, page, font, traces)
            if page.number == 0:
                # Replace the single number group in page 1's editable output
                # so the source number is missing while word coverage stays
                # above 98% (the number is one token out of a long text).
                words = [w.replace("4815", "9999") for w in words]
            return count, words

        with tempfile.TemporaryDirectory() as tmp:
            pdf = Path(tmp) / "number.pdf"
            out = Path(tmp) / "out.docx"
            doc = pymupdf.open()
            # Page 1: long digital English text containing a single number
            # group 4815/2026 on one line, so replacing it keeps coverage
            # above 98% while the number check fails.
            page1 = doc.new_page(width=595, height=842)
            lines = [
                "The court hereby orders the defendant to pay the sum specified "
                "in the judgment and to appear before the court."
            ] * 25
            lines.insert(10, "The case number is 4815/2026.")
            y = 100
            for line in lines:
                page1.insert_text((60, y), line, fontsize=10, fontname="helv")
                y += 14
            # Page 2: scanned image-only.
            scan_src = pymupdf.open()
            spage = scan_src.new_page()
            spage.insert_text((60, 100), "قضية رقم 9991", fontsize=14, fontname="helv")
            pix = spage.get_pixmap(dpi=150, colorspace=pymupdf.csGRAY, alpha=False)
            scan_src.close()
            page2 = doc.new_page(width=595, height=842)
            page2.insert_image(page2.rect, stream=pix.tobytes("png"))
            doc.save(str(pdf))
            doc.close()
            with patch(
                "docdesk.layout._text_spans", side_effect=mock_text_spans
            ):
                code = self._run_layout(pdf, out)
            self.assertEqual(code, 5, "missing number must fail exit 5")
            report = json.loads(out.with_suffix(".report.json").read_text())
            self.assertEqual(report["number_groups"]["status"], "fail")
            self.assertIn("4815/2026", report["number_groups"]["missing"])

    def test_layout_fallback_page_included_exactly_once(self):
        from unittest.mock import patch
        from docdesk import layout
        from docdesk.ocr import OcrFailure

        original_ocr_lines = layout._ocr_lines

        def mock_ocr_lines(para, page, font, dpi, lang, psm, **kwargs):
            if page.number == 1:
                raise OcrFailure("forced ocr failure")
            return original_ocr_lines(para, page, font, dpi, lang, psm, **kwargs)

        with tempfile.TemporaryDirectory() as tmp:
            # Page 1 long (digital). Page 2 short -> OCR -> forced failure -> fallback.
            pdf = Path(tmp) / "mixed.pdf"
            out = Path(tmp) / "out.docx"
            doc = pymupdf.open()
            page = doc.new_page(width=595, height=842)
            page.insert_text((60, 100), "The court hereby orders the defendant to pay the sum", fontsize=13, fontname="helv")
            page2 = doc.new_page(width=595, height=842)
            page2.insert_text((60, 100), "Contract", fontsize=13, fontname="helv")
            doc.save(str(pdf))
            doc.close()
            with patch("docdesk.layout._ocr_lines", side_effect=mock_ocr_lines):
                code = self._run_layout(pdf, out)
            self.assertEqual(code, 0)
            self.assertTrue(out.exists())
            report = json.loads(out.with_suffix(".report.json").read_text())
            self.assertEqual(report["coverage"]["status"], "pass")
            pages = report["coverage"]["pages"]
            kinds = {p["page"]: p["kind"] for p in pages}
            self.assertEqual(kinds.get(1), "digital")
            self.assertEqual(kinds.get(2), "fallback")
            # Fallback page appears exactly once.
            self.assertEqual(sum(1 for p in pages if p["page"] == 2), 1)
            fallback_page = next(p for p in pages if p["page"] == 2)
            self.assertEqual(fallback_page["status"], "pass")
            with zipfile.ZipFile(out) as zf:
                xml = zf.read("word/document.xml").decode("utf-8", "replace")
            self.assertIn("court hereby orders", xml)
            self.assertIn("Contract", xml)

    def test_layout_ocr_only_document_not_applicable(self):
        if not shutil.which("tesseract"):
            self.skipTest("tesseract not installed")
        with tempfile.TemporaryDirectory() as tmp:
            pdf = Path(tmp) / "scan.pdf"
            out = Path(tmp) / "out.docx"
            # Build a single-page image-only PDF (no text layer).
            scan_src = pymupdf.open()
            spage = scan_src.new_page()
            spage.insert_text((60, 100), "قضية رقم 9991", fontsize=14, fontname="helv")
            pix = spage.get_pixmap(dpi=150, colorspace=pymupdf.csGRAY, alpha=False)
            scan_src.close()
            doc = pymupdf.open()
            page = doc.new_page(width=595, height=842)
            page.insert_image(page.rect, stream=pix.tobytes("png"))
            doc.save(str(pdf))
            doc.close()
            code = self._run_layout(pdf, out)
            self.assertEqual(code, 0)
            report = json.loads(out.with_suffix(".report.json").read_text())
            self.assertEqual(report["coverage"]["status"], "not_applicable")
            for p in report["coverage"]["pages"]:
                self.assertEqual(p["kind"], "ocr")
                self.assertEqual(p["status"], "not_applicable")

    def test_layout_all_digital_document_no_regression(self):
        with tempfile.TemporaryDirectory() as tmp:
            pdf = Path(tmp) / "digital.pdf"
            out = Path(tmp) / "out.docx"
            doc = pymupdf.open()
            page = doc.new_page(width=595, height=842)
            page.insert_text(
                (60, 100),
                "المحكمة الابتدائية في القضية رقم 4815 والقرار النهائي الصادر عنها",
                fontsize=14,
                fontname="helv",
            )
            doc.save(str(pdf))
            doc.close()
            code = self._run_layout(pdf, out)
            self.assertEqual(code, 0)
            report = json.loads(out.with_suffix(".report.json").read_text())
            self.assertEqual(report["coverage"]["status"], "pass")
            for p in report["coverage"]["pages"]:
                self.assertEqual(p["kind"], "digital")
                self.assertEqual(p["status"], "pass")


class LangTests(unittest.TestCase):
    """Unit tests for :mod:`docdesk.lang` language detection.

    Language detection is zero-dependency and offline. These tests assert the
    classification heuristics behave as documented; they do not exercise OCR.
    """

    def test_dominant_script_arabic_only(self):
        from docdesk.lang import dominant_script
        self.assertEqual(dominant_script("المحكمة الابتدائية"), "rtl")
        self.assertEqual(dominant_script("قضية رقم 4815"), "rtl")

    def test_dominant_script_latin_only(self):
        from docdesk.lang import dominant_script
        self.assertEqual(dominant_script("The court hereby orders"), "ltr")
        self.assertEqual(dominant_script("Le tribunal de première instance"), "ltr")

    def test_dominant_script_mixed(self):
        from docdesk.lang import dominant_script
        # Roughly balanced Arabic/Latin -> mixed (neither reaches 60%).
        self.assertEqual(dominant_script("المحكمة The court affair القانون"), "mixed")

    def test_dominant_script_empty(self):
        from docdesk.lang import dominant_script
        self.assertEqual(dominant_script("12345 !@#"), "none")
        self.assertEqual(dominant_script(""), "none")

    def test_french_likelihood_detects_stopwords_and_accents(self):
        from docdesk.lang import french_likelihood
        self.assertGreater(
            french_likelihood("Le tribunal de première instance a rendu son arrêt"),
            french_likelihood("The court hereby orders the defendant to appear"),
        )
        self.assertEqual(french_likelihood("12345"), 0.0)
        self.assertEqual(french_likelihood(""), 0.0)

    def test_page_language_arabic_only(self):
        from docdesk.lang import page_language
        self.assertEqual(
            page_language("المحكمة الابتدائية في القضية رقم 4815"), "ara"
        )

    def test_page_language_french_only(self):
        from docdesk.lang import page_language
        self.assertEqual(
            page_language("Le tribunal de première instance de Sousse"), "fra"
        )

    def test_page_language_english_only(self):
        from docdesk.lang import page_language
        self.assertEqual(
            page_language("The court hereby orders the defendant to pay"), "eng"
        )

    def test_page_language_arabic_french_mixed(self):
        from docdesk.lang import page_language
        result = page_language(
            "المحكمة الابتدائية Le tribunal de première instance"
        )
        self.assertIn(result, ("ara+fra", "ara+eng"))

    def test_page_language_arabic_english_mixed(self):
        from docdesk.lang import page_language
        result = page_language(
            "المحكمة الابتدائية The court hereby orders"
        )
        self.assertIn(result, ("ara+fra", "ara+eng", "mixed"))

    def test_primary_model_for_fallbacks(self):
        from docdesk.lang import primary_model_for
        # ara always available.
        self.assertEqual(primary_model_for("ara"), "ara")
        # Latin prefers fra if available, else eng, else ara.
        self.assertEqual(primary_model_for("fra", fra_available=True), "fra")
        self.assertEqual(primary_model_for("fra", eng_available=True), "eng")
        self.assertEqual(primary_model_for("fra"), "ara")
        self.assertEqual(primary_model_for("eng", eng_available=True), "eng")
        self.assertEqual(primary_model_for("eng"), "ara")
        # Mixed: ara+fra if fra available, else ara+eng if eng available, else ara.
        self.assertEqual(
            primary_model_for("ara+fra", fra_available=True), "ara+fra"
        )
        self.assertEqual(
            primary_model_for("ara+fra", eng_available=True), "ara+eng"
        )
        self.assertEqual(primary_model_for("ara+fra"), "ara")
        self.assertEqual(
            primary_model_for("ara+eng", eng_available=True), "ara+eng"
        )
        self.assertEqual(primary_model_for("ara+eng"), "ara")
        # Unknown/mixed -> ara.
        self.assertEqual(primary_model_for("mixed"), "ara")

    def test_hint_for_page_prefers_secondary_latin(self):
        from docdesk.lang import hint_for_page
        hint = hint_for_page("Le tribunal de première instance", eng_available=True)
        self.assertEqual(hint.family, "fra")
        self.assertTrue(hint.prefer_secondary_latin)
        hint = hint_for_page("المحكمة الابتدائية", eng_available=True)
        self.assertEqual(hint.family, "ara")
        self.assertFalse(hint.prefer_secondary_latin)

    def test_line_language_matches_page_language(self):
        from docdesk.lang import line_language
        words = [
            {"text": "Le"}, {"text": "tribunal"}, {"text": "de"}, {"text": "première"},
        ]
        self.assertEqual(line_language(words), "fra")

    def test_script_ratio_zero_dependency(self):
        # Confirm lang imports only from pdftext (no new heavy deps).
        import docdesk.lang as lang
        import inspect
        src = inspect.getsource(lang)
        self.assertNotIn("langdetect", src)
        self.assertNotIn("cld3", src)


if __name__ == "__main__":
    unittest.main()


class ScanReviewTests(unittest.TestCase):
    """What a reviewer is told about scanned pages (numbers and doubtful words)."""

    @staticmethod
    def _synthetic_scan(tmp: Path) -> Path:
        pdf = Path(tmp) / "scan.pdf"
        doc = pymupdf.open()
        page = doc.new_page()
        page.insert_text((60, 100), "CASE 4417 DATED 2026", fontsize=18, fontname="helv")
        doc.save(str(pdf))
        doc.close()
        return pdf

    def test_every_digit_token_is_reported_whatever_its_confidence(self):
        from docdesk.ocr import low_confidence_words

        def word(text, conf):
            return {"text": text, "confidence": conf, "bbox": (0.0, 0.0, 10.0, 5.0)}

        line = Line(
            text="abc 2026 4417",
            bbox=(0, 0, 40, 10),
            size_pt=12,
            confidence=10,
            low_words=["abc"],
            words=[word("abc", 10.0), word("2026", 99.0), word("4417", 95.0)],
            number_words=["2026", "4417"],
        )
        low, numbers = low_confidence_words([Para(lines=[line])], page=3)
        self.assertEqual([x["word"] for x in low], ["abc"])
        self.assertEqual([x["word"] for x in numbers], ["2026", "4417"])
        self.assertEqual(numbers[0]["confidence"], 99.0)
        self.assertEqual({x["page"] for x in numbers}, {3})

    def test_digital_lines_are_never_reported(self):
        from docdesk.ocr import low_confidence_words

        line = Line(
            text="2026", bbox=(0, 0, 40, 10), size_pt=12, confidence=100,
            words=[{"text": "2026", "confidence": 100.0, "bbox": (0.0, 0.0, 9.0, 5.0)}],
        )
        self.assertEqual(low_confidence_words([Para(lines=[line])]), ([], []))

    def test_flagged_numbers_and_table_cells_are_highlighted_in_docx(self):
        from docdesk.ocr import Table

        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp) / "n.docx"
            build(
                [
                    Para(lines=[Line(text="رقم 2026 تم", bbox=(0, 0, 40, 10),
                                     size_pt=12, number_words=["2026"])]),
                    Table(rows=[["أ", "ب"], ["1500", "نص"]], bbox=(0, 20, 40, 60),
                          flagged_cells=["1500"]),
                ],
                str(out),
            )
            root = document_root(out)
        highlighted = []
        for run in root.iter(f"{{{W_NS}}}r"):
            if run.find(f".//{{{W_NS}}}highlight") is not None:
                highlighted.append("".join(t.text or "" for t in run.iter(f"{{{W_NS}}}t")))
        self.assertIn("2026", "".join(highlighted))
        self.assertIn("1500", highlighted)
        self.assertNotIn("نص", highlighted)

    def test_scan_report_lists_numbers_in_every_mode(self):
        if not shutil.which("tesseract"):
            self.skipTest("tesseract not installed")
        for mode in ("layout", "compatible", "text"):
            with self.subTest(mode=mode), tempfile.TemporaryDirectory() as tmp:
                pdf = self._synthetic_scan(Path(tmp))
                out = Path(tmp) / "o.docx"
                args = build_parser().parse_args(
                    ["pdf2docx", str(pdf), "-o", str(out), "--force-ocr",
                     "--lang", "eng", "--mode", mode]
                )
                self.assertEqual(_run(args), 0)
                report = json.loads(out.with_suffix(".report.json").read_text())
                self.assertTrue(report["numbers_ocr"], "no numbers reported")
                for entry in report["low_confidence"] + report["numbers_ocr"]:
                    self.assertIsInstance(entry, dict)
                    self.assertTrue({"word", "confidence", "bbox", "page"} <= set(entry))
                digits = "".join(e["word"] for e in report["numbers_ocr"])
                self.assertTrue(any(ch.isdigit() for ch in digits))
                self.assertTrue(report["review_required"])
                root = document_root(out)
                self.assertTrue(root.findall(f".//{{{W_NS}}}highlight"),
                                "numbers are not highlighted in the DOCX")

    def test_digital_pdf_has_nothing_to_review(self):
        for mode in ("layout", "compatible"):
            with self.subTest(mode=mode), tempfile.TemporaryDirectory() as tmp:
                out = Path(tmp) / "o.docx"
                args = build_parser().parse_args(
                    ["pdf2docx", str(FIXTURE_DIR / "mock_arabic_legal_contract.pdf"),
                     "-o", str(out), "--mode", mode, "--no-ocr"]
                )
                self.assertEqual(_run(args), 0)
                report = json.loads(out.with_suffix(".report.json").read_text())
                self.assertEqual(report["low_confidence"], [])
                self.assertEqual(report["numbers_ocr"], [])
                self.assertFalse(report["review_required"])


class PostprocessTests(unittest.TestCase):
    """A failing post-processing step must be visible and change the exit code.

    Runs the CLI in a subprocess against a copy of the package whose
    harden_rtl.py always fails, so no module state leaks into other tests.
    """

    def _run_broken(self, *extra):
        import subprocess
        import sys

        pkg = Path(__file__).resolve().parents[1] / "docdesk"
        with tempfile.TemporaryDirectory() as tmp:
            tmp = Path(tmp)
            shutil.copytree(pkg, tmp / "docdesk", ignore=shutil.ignore_patterns("__pycache__"))
            (tmp / "docdesk" / "harden_rtl.py").write_text(
                "import sys\nsys.stderr.write('forced failure')\nsys.exit(3)\n"
            )
            out = tmp / "o.docx"
            proc = subprocess.run(
                [sys.executable, "-m", "docdesk.cli", "pdf2docx",
                 str(FIXTURE_DIR / "mock_arabic_legal_contract.pdf"),
                 "-o", str(out), "--no-ocr", *extra],
                capture_output=True, text=True, cwd=tmp,
                env={**os.environ, "PYTHONPATH": str(tmp)},
            )
            report = json.loads(out.with_suffix(".report.json").read_text())
            return proc.returncode, report

    def test_harden_rtl_failure_exits_7_and_is_in_the_report(self):
        code, report = self._run_broken()
        self.assertEqual(code, 7)
        steps = {s["step"]: s for s in report["postprocess"]}
        self.assertEqual(steps["harden_rtl"]["result"], "failed")
        self.assertIn("forced failure", steps["harden_rtl"]["reason"])

    def test_allow_flag_keeps_exit_zero_but_still_reports_failure(self):
        code, report = self._run_broken("--allow-postprocess-failure")
        self.assertEqual(code, 0)
        self.assertEqual(
            {s["step"]: s["result"] for s in report["postprocess"]}["harden_rtl"], "failed"
        )

    def test_healthy_run_reports_ok(self):
        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp) / "o.docx"
            args = build_parser().parse_args(
                ["pdf2docx", str(FIXTURE_DIR / "mock_arabic_legal_contract.pdf"),
                 "-o", str(out), "--no-ocr"]
            )
            self.assertEqual(_run(args), 0)
            report = json.loads(out.with_suffix(".report.json").read_text())
        self.assertTrue(report["postprocess"])
        self.assertTrue(all(s["result"] == "ok" for s in report["postprocess"]))


class DigitScriptTests(unittest.TestCase):
    def test_mixed_digit_tokens_are_unified_and_clean_tokens_untouched(self):
        from docdesk.ocr import unify_digit_script

        self.assertEqual(unify_digit_script("101٠"), "1010")        # mostly Western
        self.assertEqual(unify_digit_script("٢٠٢6"), "٢٠٢٦")        # mostly Arabic-Indic
        self.assertEqual(unify_digit_script("1٢"), "12")            # tie -> Western
        self.assertEqual(unify_digit_script("2026"), "2026")
        self.assertEqual(unify_digit_script("٢٠٢٦"), "٢٠٢٦")
        self.assertEqual(unify_digit_script("مادة"), "مادة")
        self.assertEqual(unify_digit_script("مادة 5"), "مادة 5")
