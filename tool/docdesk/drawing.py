"""Modern DrawingML shapes for the exact-layout writer.

Word Online and mobile Word do not render legacy VML (``w:pict``/``v:shape``).
Every shape here is a ``w:drawing`` with ``wp:anchor``, which Word Desktop,
Word Online and ONLYOFFICE all understand. Geometry is given in PDF points
relative to the page, so the existing PDF-coordinate pipeline stays unchanged.
"""

from __future__ import annotations

from itertools import count

from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt
from lxml import etree

from .pdftext import split_mixed_script

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
PIC = "http://schemas.openxmlformats.org/drawingml/2006/picture"
WPS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
XML = "http://www.w3.org/XML/1998/namespace"

EMU_PER_PT = 12700
_IDS = count(1000)


def _emu(pt: float) -> int:
    return int(round(pt * EMU_PER_PT))


def prepare(doc) -> None:
    """Mark the Microsoft shape namespace ignorable for older consumers."""
    root = doc.element
    key = f"{{{MC}}}Ignorable"
    names = (root.get(key) or "").split()
    if "wps" not in names:
        names.append("wps")
        root.set(key, " ".join(names))


def _anchor(para, x: float, y: float, width: float, height: float, *,
            z: int, behind: bool, name: str):
    """Start an anchored DrawingML shape and return its ``wp:anchor``."""
    run = para.add_run()
    run.font.size = Pt(1)  # keeps the host paragraph from adding visible text
    drawing = OxmlElement("w:drawing")
    run._r.append(drawing)
    anchor = etree.SubElement(
        drawing,
        f"{{{WP}}}anchor",
        {
            "distT": "0", "distB": "0", "distL": "0", "distR": "0",
            "simplePos": "0", "relativeHeight": str(z),
            "behindDoc": "1" if behind else "0", "locked": "0",
            "layoutInCell": "1", "allowOverlap": "1",
        },
    )
    etree.SubElement(anchor, f"{{{WP}}}simplePos", {"x": "0", "y": "0"})
    horiz = etree.SubElement(anchor, f"{{{WP}}}positionH", {"relativeFrom": "page"})
    etree.SubElement(horiz, f"{{{WP}}}posOffset").text = str(_emu(x))
    vert = etree.SubElement(anchor, f"{{{WP}}}positionV", {"relativeFrom": "page"})
    etree.SubElement(vert, f"{{{WP}}}posOffset").text = str(_emu(y))
    etree.SubElement(
        anchor, f"{{{WP}}}extent", {"cx": str(_emu(width)), "cy": str(_emu(height))}
    )
    etree.SubElement(
        anchor, f"{{{WP}}}effectExtent", {"l": "0", "t": "0", "r": "0", "b": "0"}
    )
    etree.SubElement(anchor, f"{{{WP}}}wrapNone")
    etree.SubElement(anchor, f"{{{WP}}}docPr", {"id": str(next(_IDS)), "name": name})
    etree.SubElement(anchor, f"{{{WP}}}cNvGraphicFramePr")
    return anchor


def _xfrm(parent, width: float, height: float) -> None:
    xfrm = etree.SubElement(parent, f"{{{A}}}xfrm")
    etree.SubElement(xfrm, f"{{{A}}}off", {"x": "0", "y": "0"})
    etree.SubElement(
        xfrm, f"{{{A}}}ext", {"cx": str(_emu(width)), "cy": str(_emu(height))}
    )


def _text_paragraph(text: str, size: float, bold: bool, italic: bool,
                    color: int, font: str, rtl: bool, highlight: bool):
    """The editable paragraph that lives inside ``w:txbxContent``."""
    para = etree.Element(f"{{{W}}}p")
    ppr = etree.SubElement(para, f"{{{W}}}pPr")
    # Schema order matters to Word Online: bidi, spacing, then jc.
    if rtl:
        etree.SubElement(ppr, f"{{{W}}}bidi").set(qn("w:val"), "1")
    spacing = etree.SubElement(ppr, f"{{{W}}}spacing")
    spacing.set(qn("w:before"), "0")
    spacing.set(qn("w:after"), "0")
    spacing.set(qn("w:line"), "240")
    spacing.set(qn("w:lineRule"), "auto")
    # With w:bidi, Word inverts jc: "left" is the physical right edge of an
    # RTL box, and it is also correct for LTR spans.
    etree.SubElement(ppr, f"{{{W}}}jc").set(qn("w:val"), "left")

    # Split mixed Arabic/Latin text into separate runs so Word doesn't
    # reorder or strand Latin tokens adjacent to Arabic.
    segments = split_mixed_script(text) if rtl else [(text, rtl)]
    for seg_text, seg_is_rtl in segments:
        run = etree.SubElement(para, f"{{{W}}}r")
        rpr = etree.SubElement(run, f"{{{W}}}rPr")
        rfonts = etree.SubElement(rpr, f"{{{W}}}rFonts")
        for attr in ("ascii", "hAnsi", "cs", "eastAsia"):
            rfonts.set(qn(f"w:{attr}"), font)
        if bold:
            etree.SubElement(rpr, f"{{{W}}}b")
            etree.SubElement(rpr, f"{{{W}}}bCs")
        if italic:
            etree.SubElement(rpr, f"{{{W}}}i")
            etree.SubElement(rpr, f"{{{W}}}iCs")
        etree.SubElement(rpr, f"{{{W}}}color").set(qn("w:val"), "%06x" % (color & 0xFFFFFF))
        half_points = str(int(round(size * 2)))
        etree.SubElement(rpr, f"{{{W}}}sz").set(qn("w:val"), half_points)
        etree.SubElement(rpr, f"{{{W}}}szCs").set(qn("w:val"), half_points)
        if highlight:
            etree.SubElement(rpr, f"{{{W}}}highlight").set(qn("w:val"), "yellow")
        if seg_is_rtl:
            etree.SubElement(rpr, f"{{{W}}}rtl").set(qn("w:val"), "1")

        node = etree.SubElement(run, f"{{{W}}}t")
        if seg_text != seg_text.strip():
            node.set(f"{{{XML}}}space", "preserve")
        node.text = seg_text
    return para


def add_textbox(para, text: str, x: float, y: float, width: float, height: float,
                size: float, bold: bool, italic: bool, color: int, font: str,
                *, rtl: bool, highlight: bool = False) -> None:
    """Place one editable text box at an absolute page position."""
    z = next(_IDS)
    anchor = _anchor(para, x, y, width, height, z=z, behind=False,
                     name=f"TextBox {z}")
    graphic = etree.SubElement(
        anchor, f"{{{A}}}graphic", nsmap={"a": A, "r": R, "wps": WPS}
    )
    data = etree.SubElement(graphic, f"{{{A}}}graphicData", {"uri": WPS})
    wsp = etree.SubElement(data, f"{{{WPS}}}wsp")
    etree.SubElement(wsp, f"{{{WPS}}}cNvSpPr", {"txBox": "1"})
    sppr = etree.SubElement(wsp, f"{{{WPS}}}spPr")
    _xfrm(sppr, width, height)
    geom = etree.SubElement(sppr, f"{{{A}}}prstGeom", {"prst": "rect"})
    etree.SubElement(geom, f"{{{A}}}avLst")
    etree.SubElement(sppr, f"{{{A}}}noFill")
    line = etree.SubElement(sppr, f"{{{A}}}ln")
    etree.SubElement(line, f"{{{A}}}noFill")

    box = etree.SubElement(wsp, f"{{{WPS}}}txbx")
    content = etree.SubElement(box, f"{{{W}}}txbxContent")
    content.append(
        _text_paragraph(text, size, bold, italic, color, font, rtl, highlight)
    )
    etree.SubElement(
        wsp, f"{{{WPS}}}bodyPr",
        {
            "rot": "0", "vert": "horz", "wrap": "square",
            "lIns": "0", "tIns": "0", "rIns": "0", "bIns": "0",
            "anchor": "t", "anchorCtr": "0",
        },
    )


def add_picture(para, rid: str, x: float, y: float, width: float, height: float,
                name: str = "Page background") -> None:
    """Place the rasterised graphic layer behind all editable text."""
    anchor = _anchor(para, x, y, width, height, z=0, behind=True, name=name)
    graphic = etree.SubElement(
        anchor, f"{{{A}}}graphic", nsmap={"a": A, "r": R, "pic": PIC}
    )
    data = etree.SubElement(
        graphic, f"{{{A}}}graphicData", {"uri": PIC}
    )
    pic = etree.SubElement(data, f"{{{PIC}}}pic")
    nv = etree.SubElement(pic, f"{{{PIC}}}nvPicPr")
    etree.SubElement(nv, f"{{{PIC}}}cNvPr", {"id": str(next(_IDS)), "name": name})
    etree.SubElement(nv, f"{{{PIC}}}cNvPicPr")
    fill = etree.SubElement(pic, f"{{{PIC}}}blipFill")
    etree.SubElement(fill, f"{{{A}}}blip").set(qn("r:embed"), rid)
    stretch = etree.SubElement(fill, f"{{{A}}}stretch")
    etree.SubElement(stretch, f"{{{A}}}fillRect")
    sppr = etree.SubElement(pic, f"{{{PIC}}}spPr")
    _xfrm(sppr, width, height)
    geom = etree.SubElement(sppr, f"{{{A}}}prstGeom", {"prst": "rect"})
    etree.SubElement(geom, f"{{{A}}}avLst")
