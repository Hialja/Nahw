"""Normalise an existing Arabic DOCX: direction, punctuation, fonts, spacing."""

from __future__ import annotations

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from .docxbuild import _p_bidi, _sect_bidi
from .pdftext import clean_text

DEFAULT_FONT = "Noto Naskh Arabic"


def _flag(parent, tag: str, val: str = "1"):
    if parent.find(qn(tag)) is None:
        el = OxmlElement(tag)
        el.set(qn("w:val"), val)
        parent.append(el)


def _fix_run(run, font: str):
    if not run.text.strip():
        return
    cleaned = clean_text(run.text)
    if cleaned != run.text:
        run.text = cleaned
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    # Keep w:cs so Word uses the Arabic font on edited runs.
    for attr in ("w:ascii", "w:hAnsi", "w:cs"):
        rFonts.set(qn(attr), font)
    _flag(rPr, "w:rtl")
    if run.font.size is not None:
        szCs = OxmlElement("w:szCs")
        szCs.set(qn("w:val"), str(int(run.font.size.pt * 2)))
        rPr.append(szCs)


def clean_docx(path: str, out_path: str, font: str = DEFAULT_FONT) -> dict:
    doc = Document(path)
    changed_runs = 0
    paragraphs = 0

    for section in doc.sections:
        _sect_bidi(section._sectPr)

    for par in doc.paragraphs:
        if not par.text.strip():
            continue
        paragraphs += 1
        pPr = par._p.get_or_add_pPr()
        _p_bidi(pPr)
        if par.alignment is None:
            par.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        for run in par.runs:
            before = run.text
            _fix_run(run, font)
            if run.text != before:
                changed_runs += 1

    tables = 0
    for table in doc.tables:
        tables += 1
        table._tbl.tblPr.get_or_add_bidiVisual().val = True
        for row in table.rows:
            for cell in row.cells:
                for par in cell.paragraphs:
                    _p_bidi(par._p.get_or_add_pPr())
                    for run in par.runs:
                        _fix_run(run, font)

    doc.save(out_path)
    return {
        "paragraphs": paragraphs,
        "tables": tables,
        "runs_changed": changed_runs,
        "font": font,
    }
