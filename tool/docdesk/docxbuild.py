"""Write reconstructed elements into a right-to-left DOCX."""

from __future__ import annotations

import re
import shutil
import copy
import subprocess
import sys
import zipfile
from pathlib import Path

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt
from lxml import etree

from .ocr import Element, Para, Table
from .pdftext import split_mixed_script

DEFAULT_FONT = "Noto Naskh Arabic"

# Font files shipped with the Docker image / installed on the host.
# Only styles that exist on the system are embedded.
_FONT_FILES = {
    "Regular": "/usr/share/fonts/noto/NotoNaskhArabic-Regular.ttf",
    "Bold": "/usr/share/fonts/noto/NotoNaskhArabic-Bold.ttf",
}

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
XML_NS = "http://www.w3.org/XML/1998/namespace"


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
             highlight: bool = False, is_rtl: bool = True):
    run.font.name = font
    run.font.size = Pt(size_pt)
    run.bold = bold
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    # Word needs w:cs to use the Arabic font; see drawing.py for the tradeoff.
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rFonts.set(qn(attr), font)
    szCs = OxmlElement("w:szCs")
    szCs.set(qn("w:val"), str(int(round(size_pt * 2))))
    rPr.append(szCs)
    if highlight:
        _flag(rPr, "w:highlight", "yellow")
    if is_rtl:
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
    # Inherit the same complex-script font in the document defaults too.
    for attr in ("w:ascii", "w:hAnsi", "w:cs"):
        rFonts.set(qn(attr), font)


def _body_size(elements: list[Element]) -> float:
    sizes = [p.size_pt for e in elements if isinstance(e, Para) for p in [e]]
    if not sizes:
        return 12.0
    sizes.sort()
    return sizes[len(sizes) // 2]


def _add_para_runs(par, el: Para, font: str, size: float, bold: bool):
    """Split a paragraph so OCR-uncertain words can be highlighted."""
    low = {
        w for line in el.lines for w in (*line.low_words, *line.number_words)
    }
    if not low:
        for seg_text, is_rtl in split_mixed_script(el.text):
            run = par.add_run(seg_text)
            _rtl_run(run, font, size, bold=bold, highlight=False,
                     is_rtl=is_rtl)
        return
    tokens = el.text.split(" ")
    for i, token in enumerate(tokens):
        key = token.strip("().،؛؟!:\"'")
        # Keep the delimiter: python-docx concatenates run text without it.
        text = token + (" " if i < len(tokens) - 1 else "")
        for seg_text, is_rtl in split_mixed_script(text):
            run = par.add_run(seg_text)
            _rtl_run(run, font, size, bold=bold, highlight=key in low,
                     is_rtl=is_rtl)


def embed_fonts(docx_path: str, font_name: str = DEFAULT_FONT) -> None:
    """Font embedding is disabled.

    The previous implementation declared fonts in ``word/settings.xml`` via
    ``w:fontEmbed`` (fonts belong in ``word/fontTable.xml``) and wrote
    relationship IDs as namespaced ``{ns}Id`` attributes while restarting the
    ID counter at ``rId1``. The result was a DOCX that LibreOffice (and
    potentially Word) refuses to open ("source file could not be loaded")
    whenever Noto fonts happened to be installed on the build machine
    (bug BV-02).

    Embedding is therefore disabled until it can be re-implemented correctly
    per ECMA-376 (``word/fonts/``, ``word/fontTable.xml``, unique non-colliding
    relationship IDs, correct content types). A correct re-implementation is
    tracked as T-FONT-02 and must not silently turn a font omission into an
    unopenable file.
    """
    # Font embedding disabled: see BV-02 / T-FONT-02. Return without modifying
    # the package so output always opens. Do not merely correct the font path:
    # that would turn silent font omission into unopenable files (BV-03 depends
    # on BV-02 being resolved first).
    return

    tmp_path = docx_path + ".tmp"
    try:
        with zipfile.ZipFile(docx_path, "r") as zin:
            entries: dict[str, bytes] = {
                item.filename: zin.read(item.filename)
                for item in zin.infolist()
            }

        settings_xml = entries.get("word/settings.xml")
        if settings_xml is None:
            return

        settings_root = etree.fromstring(settings_xml)

        # Read or create [Content_Types].xml and add font overrides.
        ct_xml = entries.get("[Content_Types].xml")
        ct_root = None
        if ct_xml:
            ct_root = etree.fromstring(ct_xml)

        # Find or create w:fontEmbed
        font_embed = settings_root.find(f"{{{W_NS}}}fontEmbed")
        if font_embed is None:
            font_embed = etree.SubElement(settings_root, f"{{{W_NS}}}fontEmbed")

        # Read or create document.xml.rels
        rels_xml = entries.get("word/_rels/document.xml.rels")
        if rels_xml:
            rels_root = etree.fromstring(rels_xml)
        else:
            rels_root = etree.Element(f"{{{R_NS}}}Relationships")

        # Determine next relationship id
        next_id = 1
        for rel in rels_root:
            rid = rel.get(f"{{{R_NS}}}Id", "")
            if rid.startswith("rId"):
                try:
                    next_id = max(next_id, int(rid[3:]) + 1)
                except ValueError:
                    pass

        for style, font_path in available.items():
            font_filename = Path(font_path).name
            font_entry = f"word/fonts/{font_filename}"
            entries[font_entry] = Path(font_path).read_bytes()

            rel_id = f"rId{next_id}"
            next_id += 1

            rel = etree.SubElement(rels_root, f"{{{R_NS}}}Relationship")
            rel.set(f"{{{R_NS}}}Id", rel_id)
            rel.set(
                "Type",
                "http://schemas.openxmlformats.org/officeDocument/2006/"
                "relationships/fonts",
            )
            rel.set("Target", f"fonts/{font_filename}")

            embed_el = etree.SubElement(
                font_embed, f"{{{W_NS}}}embed{style}"
            )
            embed_el.set(f"{{{R_NS}}}id", rel_id)

            # Add content-type override for this font file.
            if ct_root is not None:
                nsmap = {"ct": "http://schemas.openxmlformats.org/package/2006/content-types"}
                existing = ct_root.find(
                    f"ct:Override[@PartName='/word/fonts/{font_filename}']",
                    namespaces=nsmap,
                )
                if existing is None:
                    override = etree.SubElement(
                        ct_root,
                        "{http://schemas.openxmlformats.org/package/2006/content-types}Override",
                    )
                    override.set(
                        "PartName",
                        f"/word/fonts/{font_filename}",
                    )
                    override.set("ContentType", "application/vnd.ms-opentype")

        entries["word/settings.xml"] = etree.tostring(
            settings_root,
            xml_declaration=True,
            encoding="UTF-8",
            standalone=True,
        )
        entries["word/_rels/document.xml.rels"] = etree.tostring(
            rels_root,
            xml_declaration=True,
            encoding="UTF-8",
            standalone=True,
        )
        if ct_root is not None:
            entries["[Content_Types].xml"] = etree.tostring(
                ct_root,
                xml_declaration=True,
                encoding="UTF-8",
                standalone=True,
            )

        with zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for filename, data in entries.items():
                zout.writestr(filename, data)

        shutil.move(tmp_path, docx_path)
    except Exception:
        # Font embedding is a best-effort improvement. A failure here must not
        # break the conversion: the DOCX is still usable without embedded fonts.
        Path(tmp_path).unlink(missing_ok=True)


_HARDEN_SCRIPT = Path(__file__).with_name("harden_rtl.py")


def harden_rtl(docx_path: str) -> dict[str, str]:
    """Run the RTL structural hardener on the finished DOCX.

    Returns a status dict: {"step": "harden_rtl", "result": "ok" | "failed"}.
    Best-effort: a failure here must not break the conversion, but the report
    must record it so callers can decide whether to proceed.
    """
    try:
        result = subprocess.run(
            [sys.executable, str(_HARDEN_SCRIPT), docx_path, "--lang", "ar-SA"],
            capture_output=True,
            text=True,
            timeout=60,
        )
        if result.returncode != 0:
            return {"step": "harden_rtl", "result": "failed", "reason": result.stderr.strip()[:120]}
        return {"step": "harden_rtl", "result": "ok"}
    except Exception as e:
        return {"step": "harden_rtl", "result": "failed", "reason": f"{type(e).__name__}: {str(e)[:120]}"}


def split_mixed_runs(docx_path: str) -> dict[str, str]:
    """Split any runs that mix Arabic and Latin text into separate runs.

    Returns a status dict: {"step": "split_mixed_runs", "result": "ok" | "failed"}.
    Word needs Latin tokens in their own non-rtl run; otherwise Arabic text
    adjacent to Latin can reorder or strand. This is a safety net for any
    mixed-script runs that survive the per-writer splitting.
    """
    from lxml import etree

    W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    q = lambda t: f"{{{W}}}{t}"
    RTL_RE = re.compile(r"[\u0600-\u06FF\u0750-\u077F\uFB50-\uFDFF\uFE70-\uFEFF\u0591-\u07FF]")
    LATIN_RE = re.compile(r"[A-Za-z]")

    try:
        with zipfile.ZipFile(docx_path) as zin:
            entries = {item.filename: zin.read(item.filename) for item in zin.infolist()}
        xml = entries.get("word/document.xml")
        if xml is None:
            return {"step": "split_mixed_runs", "result": "skipped", "reason": "no document.xml"}
        root = etree.fromstring(xml)

        changed = False
        # Collect all mixed runs first, then split them. Iterating while
        # modifying the tree would skip elements.
        mixed_runs = []
        for r in root.iter(q("r")):
            t = r.find(q("t"))
            if t is None or not t.text:
                continue
            txt = t.text
            if RTL_RE.search(txt) and LATIN_RE.search(txt):
                mixed_runs.append(r)

        for r in mixed_runs:
            parent = r.getparent()
            if parent is None:
                continue
            txt = "".join(t.text or "" for t in r.iter(q("t")))
            segments = split_mixed_script(txt)
            if len(segments) <= 1:
                continue

            rpr = r.find(q("rPr"))
            idx = list(parent).index(r)
            for seg_text, seg_is_rtl in reversed(segments):
                new_r = etree.SubElement(parent, q("r"))
                if rpr is not None:
                    new_r.append(copy.deepcopy(rpr))
                new_rpr = new_r.find(q("rPr"))
                if seg_is_rtl:
                    _flag(new_rpr, "w:rtl")
                else:
                    rtl_el = new_rpr.find(q("rtl"))
                    if rtl_el is not None:
                        new_rpr.remove(rtl_el)
                new_t = etree.SubElement(new_r, q("t"))
                if seg_text != seg_text.strip():
                    new_t.set(f"{{{XML_NS}}}space", "preserve")
                new_t.text = seg_text
                parent.insert(idx, new_r)
            parent.remove(r)
            changed = True

        if changed:
            tmp_path = docx_path + ".tmp"
            entries["word/document.xml"] = etree.tostring(
                root, xml_declaration=True, encoding="UTF-8", standalone=True
            )
            with zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
                for filename, data in entries.items():
                    zout.writestr(filename, data)
            shutil.move(tmp_path, docx_path)

        return {"step": "split_mixed_runs", "result": "ok"}
    except Exception as e:
        # Best-effort: a failure here must not break the conversion,
        # but the report must record it.
        return {"step": "split_mixed_runs", "result": "failed", "reason": f"{type(e).__name__}: {str(e)[:120]}"}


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
    embed_fonts(out_path, font)

    rtl_status = harden_rtl(out_path)
    mixed_status = split_mixed_runs(out_path)

    result = {
        "paragraphs": sum(1 for e in elements if isinstance(e, Para)),
        "tables": sum(1 for e in elements if isinstance(e, Table)),
        "body_size_pt": round(body, 1),
        "postprocess": [rtl_status, mixed_status],
    }
    return result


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
            _rtl_run(run, font, 10.5, bold=(r == 0),
                     highlight=text in table.flagged_cells)
