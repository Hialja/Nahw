"""Regenerate Nahw-Office-Pilot.pdf from the two print-ready HTML pages.

Run with the tool's virtualenv, which has weasyprint and pymupdf:

    tool/.venv/bin/python make-pilot.py
"""

from __future__ import annotations

import tempfile
from pathlib import Path

import pymupdf
import weasyprint

ROOT = Path(__file__).resolve().parent
PAGES = ("pilot", "sample-before-after")
OUT = ROOT / "Nahw-Office-Pilot.pdf"


def main() -> None:
    merged = pymupdf.open()
    with tempfile.TemporaryDirectory(prefix="nahw-pilot-") as tmp:
        for name in PAGES:
            html = ROOT / f"{name}.html"
            pdf = Path(tmp) / f"{name}.pdf"
            weasyprint.HTML(filename=str(html)).write_pdf(str(pdf))
            doc = pymupdf.open(str(pdf))
            if len(doc) != 1:
                raise SystemExit(
                    f"{html.name} produced {len(doc)} pages; it must fit on one A4 page"
                )
            merged.insert_pdf(doc)
            doc.close()

    merged.set_metadata(
        {
            "title": "نحو — عرض لمكاتب الترجمة والمكاتب القانونية",
            "author": "الجزائري — Nahw",
            "subject": "PDF to Word for Arabic legal documents",
        }
    )
    merged.save(str(OUT), garbage=4, deflate=True)
    merged.close()
    print(f"wrote {OUT} ({len(PAGES)} pages)")


if __name__ == "__main__":
    main()
