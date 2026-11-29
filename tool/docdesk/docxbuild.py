"""Write reconstructed elements into a right-to-left DOCX."""

from __future__ import annotations

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

from .ocr import Element, Para, Table

DEFAULT_FONT = "Noto Naskh Arabic"


def _flag(parent, tag: str, val: str = "1"):
    el = OxmlElement(tag)
    el.set(qn("w:val"), val)
    parent.append(el)
    return el


# Word Online validates element order; appending <w:bidi> to <w:sectPr> puts
# it after <w:docGrid>, which the schema forbids.
_SECT_AFTER_BIDI = ("w:rtlGutter", "w:docGrid", "w:printerSettings", "w:sectPrChange")


def _sect_bidi(sectPr):
    if sectPr.find(qn("w:bidi")) is not None:
        return
    el = OxmlElement("w:bidi")
    el.set(qn("w:val"), "1")
    for tag in _SECT_AFTER_BIDI:
        found = sectPr.find(qn(tag))
        if found is not None:
            sectPr.insert(list(sectPr).index(found), el)
            return
    sectPr.append(el)


_PPR_AFTER_BIDI = (
    "w:adjustRightInd",
    "w:snapToGrid",
    "w:spacing",
    "w:ind",
    "w:contextualSpacing",
    "w:mirrorIndents",
    "w:suppressOverlap",
    "w:jc",
    "w:textDirection",
    "w:textAlignment",
    "w:textboxTightWrap",
    "w:outlineLvl",
    "w:divId",
    "w:cnfStyle",
    "w:rPr",
    "w:sectPr",
    "w:pPrChange",
)


def _p_bidi(pPr):
    if pPr.find(qn("w:bidi")) is not None:
        return
    el = OxmlElement("w:bidi")
    el.set(qn("w:val"), "1")
    for tag in _PPR_AFTER_BIDI:
        found = pPr.find(qn(tag))
        if found is not None:
            pPr.insert(list(pPr).index(found), el)
            return
    pPr.append(el)


def _rtl_para(par, align=WD_ALIGN_PARAGRAPH.JUSTIFY):
    pPr = par._p.get_or_add_pPr()
    _p_bidi(pPr)
    par.alignment = align


def _rtl_run(run, font: str, size_pt: float, bold: bool = False,
             highlight: bool = False):
    run.font.name = font
    run.font.size = Pt(size_pt)
    run.bold = bold
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    # w:cs makes LibreOffice's PDF export duplicate dotted Arabic glyphs.
    for attr in ("w:ascii", "w:hAnsi", "w:eastAsia"):
        rFonts.set(qn(attr), font)
    szCs = OxmlElement("w:szCs")
    szCs.set(qn("w:val"), str(int(round(size_pt * 2))))
    rPr.append(szCs)
    if highlight:
        _flag(rPr, "w:highlight", "yellow")
    _flag(rPr, "w:rtl")


def _setup(doc: Document, font: str):
    section = doc.sections[0]
    section.page_width, section.page_height = Cm(21), Cm(29.7)
    for side in ("left_margin", "right_margin", "top_margin", "bottom_margin"):
        setattr(section, side, Cm(2.5))
    _sect_bidi(section._sectPr)

    style = doc.styles["Normal"]
    style.font.name = font
    style.font.size = Pt(12)
    rPr = style.element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    # The Normal style must not declare w:cs either; it would reintroduce the
    # doubled-glyph PDF export bug for any run that inherits this font.
    for attr in ("w:ascii", "w:hAnsi"):
        rFonts.set(qn(attr), font)


def _body_size(elements: list[Element]) -> float:
    sizes = [p.size_pt for e in elements if isinstance(e, Para) for p in [e]]
    if not sizes:
        return 12.0
    sizes.sort()
    return sizes[len(sizes) // 2]


def _add_para_runs(par, el: Para, font: str, size: float, bold: bool):
    """Split a paragraph so OCR-uncertain words can be highlighted."""
    low = {w for line in el.lines for w in line.low_words}
    if not low:
        _rtl_run(par.add_run(el.text), font, size, bold=bold)
        return
    tokens = el.text.split(" ")
    for i, token in enumerate(tokens):
        key = token.strip("().،؛؟!:\"'")
        # Keep the delimiter: python-docx concatenates run text without it.
        text = token + (" " if i < len(tokens) - 1 else "")
        _rtl_run(par.add_run(text), font, size, bold=bold, highlight=key in low)


def build(
    elements: list[Element], out_path: str, font: str = DEFAULT_FONT
) -> dict:
    doc = Document()
    _setup(doc, font)
    body = _body_size(elements)

    for el in elements:
        if isinstance(el, Para):
            heading = el.size_pt >= body * 1.25
            par = doc.add_paragraph()
            _rtl_para(par, WD_ALIGN_PARAGRAPH.RIGHT if heading else WD_ALIGN_PARAGRAPH.JUSTIFY)
            par.paragraph_format.space_after = Pt(6)
            par.paragraph_format.line_spacing = 1.5
            _add_para_runs(
                par, el, font, max(9.0, round(el.size_pt, 1)), bold=heading
            )
        else:
            _spacer(doc)
            _add_table(doc, el, font)
            _spacer(doc)

    doc.save(out_path)
    return {
        "paragraphs": sum(1 for e in elements if isinstance(e, Para)),
        "tables": sum(1 for e in elements if isinstance(e, Table)),
        "body_size_pt": round(body, 1),
    }


def _spacer(doc: Document):
    par = doc.add_paragraph()
    par.paragraph_format.space_after = Pt(0)
    par.paragraph_format.line_spacing = 1.0
    run = par.add_run("")
    run.font.size = Pt(4)


def _add_table(doc: Document, table: Table, font: str):
    rows = [r for r in table.rows if any(c.strip() for c in r)]
    if not rows:
        return
    cols = max(len(r) for r in rows)
    if cols < 2:
        for r in rows:
            par = doc.add_paragraph()
            _rtl_para(par)
            _rtl_run(par.add_run(" ".join(c for c in r if c)), font, 11)
        return

    docx_table = doc.add_table(rows=len(rows), cols=cols)
    docx_table.style = "Table Grid"
    docx_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    docx_table._tbl.tblPr.get_or_add_bidiVisual().val = True

    for r, row in enumerate(rows):
        for c in range(cols):
            cell = docx_table.cell(r, c)
            par = cell.paragraphs[0]
            _rtl_para(par, WD_ALIGN_PARAGRAPH.RIGHT)
            text = row[c] if c < len(row) else ""
            run = par.add_run(text)
            _rtl_run(run, font, 10.5, bold=(r == 0))
