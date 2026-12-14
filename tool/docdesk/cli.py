"""Command line interface."""

from __future__ import annotations

import argparse
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import xml.etree.ElementTree as ET
from pathlib import Path

import pymupdf

from . import __version__
from .clean import DEFAULT_FONT, clean_docx
from .coverage import (
    NUMBER_GROUP_RE,
    compare_number_groups,
    docx_number_groups,
    docx_words,
    measure,
    source_number_groups,
    source_words,
    write_report,
    _page_source_words,
)
from .docxbuild import build
from .layout import build_layout
from .ocr import (
    OcrFailure,
    Para,
    Table,
    _available_languages,
    elements_from_text_page,
    low_confidence_words,
    ocr_page,
    require_languages,
)
from .pdftext import clean_text, needs_ocr

MIN_COVERAGE = 98.0
_NUMBER_RE = re.compile(r"(?<![\w])[+]?\d[\d\u0660-\u0669/,.\-]*(?![\w])")


class CliError(Exception):
    """A user-facing failure with a clean message and a non-zero exit code."""

    def __init__(self, message: str, *, exit_code: int = 2, summary=None):
        super().__init__(message)
        self.exit_code = exit_code
        self.summary = summary


def _tessdata(value: str | None) -> str | None:
    """Find tessdata for editable, system and container installs alike."""
    candidates = []
    if value:
        candidates.append(Path(value))
    elif os.environ.get("TESSDATA_PREFIX"):
        candidates.append(Path(os.environ["TESSDATA_PREFIX"]))
    candidates.extend(
        [
            Path(__file__).resolve().parent.parent / "tessdata",
            Path("/opt/docdesk/tessdata"),
            Path("/usr/local/share/tessdata"),
            Path("/usr/share/tessdata"),
            Path.home() / ".local/share/tessdata",
        ]
    )
    for candidate in candidates:
        if (candidate / "ara.traineddata").is_file():
            os.environ["TESSDATA_PREFIX"] = str(candidate)
            # The available-language cache depends on this environment variable.
            _available_languages.cache_clear()
            return str(candidate)
    return None


def _require_ocr_if_needed(doc, args) -> None:
    """Verify the Arabic model before any page is actually sent to Tesseract."""
    if getattr(args, "no_ocr", False):
        return
    if getattr(args, "force_ocr", False) or any(
        needs_ocr(page.get_text("text"))[0] for page in doc
    ):
        require_languages(("ara",))


def _open(
    path: str,
    *,
    password: str | None = None,
    max_pages: int | None = None,
    max_mb: float | None = None,
    allow_repaired: bool = False,
) -> pymupdf.Document:
    """Open a PDF, failing loudly on every bad-input case we can detect."""
    source = Path(path)
    if not source.is_file():
        raise CliError(f"file not found: {path}")
    if max_mb and source.stat().st_size > max_mb * 1024 * 1024:
        raise CliError(
            f"file is larger than the {max_mb:g} MB limit: {path}; "
            "raise --max-mb if this is expected"
        )
    try:
        doc = pymupdf.open(str(source))
    except (pymupdf.FileDataError, pymupdf.EmptyFileError, OSError) as exc:
        raise CliError(f"cannot read PDF {path}: {exc}") from exc

    if doc.needs_pass:
        if not password or not doc.authenticate(password):
            doc.close()
            raise CliError(
                f"PDF is encrypted: {path}; pass --password (or decrypt it first)",
                exit_code=3,
            )
    if getattr(doc, "is_repaired", False) and not allow_repaired:
        doc.close()
        raise CliError(
            f"PDF is damaged or truncated: {path}; MuPDF had to repair it. "
            "Re-export the file, or pass --allow-repaired to accept the damage."
        )
    if doc.page_count == 0:
        doc.close()
        raise CliError(f"PDF has 0 pages: {path}; refusing to write an empty DOCX")
    count = doc.page_count
    if max_pages and count > max_pages:
        doc.close()
        raise CliError(
            f"PDF has {count} pages, above the {max_pages}-page limit; "
            "raise --max-pages if this is expected"
        )
    return doc


def _numbers(elements=None, words=None) -> list[str]:
    found = set()
    if elements is not None:
        for el in elements:
            if hasattr(el, "text"):
                found.update(_NUMBER_RE.findall(el.text))
            else:
                for row in el.rows:
                    for cell in row:
                        found.update(_NUMBER_RE.findall(cell))
    for word in words or []:
        found.update(_NUMBER_RE.findall(word))
    return sorted(found)


def _element_words(elements: list) -> list[str]:
    """Every editable word in a list of Para/Table elements (one page's output)."""
    words: list[str] = []
    for el in elements:
        if isinstance(el, Para):
            for line in el.lines:
                if line.text:
                    words.append(line.text)
        else:
            for row in el.rows:
                for cell in row:
                    if cell:
                        words.append(cell)
    return words


def _element_number_groups(elements: list) -> list[str]:
    """Number groups in a list of Para/Table elements (one page's output)."""
    groups: list[str] = []
    for el in elements:
        if isinstance(el, Para):
            for line in el.lines:
                groups.extend(NUMBER_GROUP_RE.findall(line.text))
        else:
            for row in el.rows:
                for cell in row:
                    groups.extend(NUMBER_GROUP_RE.findall(cell))
    return groups


def _report_and_check(
    args,
    out: str,
    doc: pymupdf.Document,
    *,
    mode: str,
    pages_ocr: int,
    low_confidence: list[dict],
    numbers: list[str],
    postprocess: list[dict] | None = None,
    numbers_ocr: list[dict] | None = None,
    coverage: dict | None = None,
    number_groups: dict | None = None,
) -> dict:
    """Write report.json, apply post-processing checks, refuse silent loss.

    `coverage` and `number_groups` are pre-computed by the caller. In
    compatible mode they are computed per digital page (bug BV-05: an OCR page
    must not switch off the checks for the digital pages). In layout mode, or
    when omitted here, the legacy document-level computation is used.
    """
    numbers_ocr = numbers_ocr or []
    # A scan is a draft: the reviewer must check every number and every word OCR
    # was unsure about. Digital PDFs have neither list, so this stays False.
    review_required = bool(pages_ocr) and bool(numbers_ocr or low_confidence)

    if coverage is None:
        editable = docx_words(out)
        if pages_ocr:
            coverage = {
                "status": "not_applicable",
                "reason": "OCR pages have no source text layer to compare against",
                "source_words": 0,
                "editable_words": len(editable),
            }
            numbers = numbers or _numbers(words=editable)
        else:
            coverage = measure(source_words(doc), editable)
            coverage["status"] = (
                "pass" if coverage["coverage"] >= args.min_coverage else "fail"
            )

    if number_groups is None:
        if pages_ocr:
            number_groups = {
                "status": "not_applicable",
                "reason": "OCR pages have no source number groups",
            }
        else:
            number_groups = compare_number_groups(
                source_number_groups(doc), docx_number_groups(out)
            )

    report_path = args.report or str(Path(out).with_name(Path(out).stem + ".report.json"))
    write_report(
        report_path,
        coverage,
        low_confidence=low_confidence,
        numbers=numbers,
        number_groups=number_groups,
        pages=doc.page_count,
        mode=mode,
        postprocess=postprocess,
        review_required=review_required,
        numbers_ocr=numbers_ocr,
    )

    # Post-processing status check: a failed RTL/mixed-run step can leave the
    # DOCX with wrong bidi behaviour, so it fails the run unless the caller
    # explicitly accepts it. The failure is in the report either way.
    warning = None
    for step in postprocess or []:
        if step.get("result") == "failed":
            msg = f"post-processing step '{step.get('step', 'unknown')}' failed"
            if not getattr(args, "allow_postprocess_failure", False):
                raise CliError(msg, exit_code=7)
            warning = msg

    result = {
        "coverage": coverage,
        "number_groups": number_groups,
        "report": report_path,
        "low_confidence_count": len(low_confidence),
        "numbers_flagged": len(numbers),
        "numbers_ocr_count": len(numbers_ocr),
        "review_required": review_required,
    }
    if warning:
        result["warning"] = warning
    return result


def cmd_info(args) -> dict:
    with _open(
        args.pdf,
        password=args.password,
        max_pages=args.max_pages,
        max_mb=args.max_mb,
        allow_repaired=args.allow_repaired,
    ) as doc:
        pages = []
        for i, page in enumerate(doc):
            text = page.get_text("text")
            flag, reason = needs_ocr(text)
            pages.append(
                {
                    "page": i + 1,
                    "chars": len(text.strip()),
                    "needs_ocr": flag,
                    "reason": reason,
                }
            )
        return {"file": args.pdf, "pages": len(doc), "analysis": pages}


def cmd_pdf2docx(args) -> dict:
    _tessdata(args.tessdata)
    # "text" is kept as a legacy alias; both names use the same compatible
    # writer, independent of the layout writer.
    mode = getattr(args, "mode", "layout")
    mode = "compatible" if mode == "text" else mode
    out = args.out or str(Path(args.pdf).with_suffix(".docx"))
    doc = _open(
        args.pdf,
        password=args.password,
        max_pages=args.max_pages,
        max_mb=args.max_mb,
        allow_repaired=args.allow_repaired,
    )
    _require_ocr_if_needed(doc, args)

    all_elements = []
    # coverage/number_groups are computed per-mode below; default to None so
    # _report_and_check falls back to the legacy document-level computation
    # (layout mode keeps its existing behaviour).
    coverage = None
    number_groups = None
    try:
        if mode == "layout":
            summary = build_layout(
                args.pdf,
                out,
                font=args.font,
                dpi=args.dpi,
                lang=args.lang,
                psm=args.psm,
                force_ocr=args.force_ocr,
                no_ocr=args.no_ocr,
                source=doc,
                timeout=args.timeout,
            )
            pages_ocr = int(summary.get("pages_ocr", 0))
            low_confidence = list(summary.get("low_confidence", []))
            numbers_ocr = list(summary.get("numbers_ocr", []))
            pages_detail = summary.get("pages_detail", [])
            # Per-page coverage/number checks for digital/fallback pages. OCR
            # pages are marked not_applicable individually and never disable
            # the checks for the other pages (bug BV-05).
            digital = [
                c for c in pages_detail if c["kind"] in ("digital", "fallback")
            ]
            page_results: list[dict] = []
            all_pass = True
            total_source = 0
            total_matched = 0
            total_missing = 0
            missing_words: list[str] = []
            for c in digital:
                page = doc[c["page"] - 1]
                source = _page_source_words(page)
                cov = measure(source, c["element_words"])
                status = "pass" if cov["coverage"] >= args.min_coverage else "fail"
                if status == "fail":
                    all_pass = False
                total_source += cov["source_words"]
                total_matched += cov["matched_words"]
                total_missing += cov["missing_count"]
                missing_words.extend(cov["missing_words"])
                page_results.append(
                    {
                        "page": c["page"],
                        "kind": c["kind"],
                        "coverage": cov["coverage"],
                        "status": status,
                        "source_words": cov["source_words"],
                        "editable_words": cov["editable_words"],
                        "missing_count": cov["missing_count"],
                        "missing_words": cov["missing_words"],
                    }
                )
            non_digital = [
                {
                    "page": c["page"],
                    "kind": c["kind"],
                    "status": "not_applicable",
                    "reason": "OCR page: no source text layer",
                }
                for c in pages_detail
                if c["kind"] not in ("digital", "fallback")
            ]
            page_results.extend(non_digital)
            page_results.sort(key=lambda item: item["page"])

            if digital:
                overall_pct = (
                    round(100.0 * total_matched / total_source, 2)
                    if total_source
                    else 100.0
                )
                coverage = {
                    "status": "pass" if all_pass else "fail",
                    "pages": page_results,
                    "source_words": total_source,
                    "editable_words": sum(
                        r.get("editable_words", 0)
                        for r in page_results
                        if r.get("kind") in ("digital", "fallback")
                    ),
                    "coverage": overall_pct,
                    "missing_count": total_missing,
                    "missing_words": missing_words,
                }
                src_numbers = [
                    g
                    for c in digital
                    for g in NUMBER_GROUP_RE.findall(doc[c["page"] - 1].get_text("text"))
                ]
                editable_numbers = [
                    g
                    for c in digital
                    for g in NUMBER_GROUP_RE.findall(" ".join(c["element_words"]))
                ]
                number_groups = compare_number_groups(src_numbers, editable_numbers)
            else:
                coverage = {
                    "status": "not_applicable",
                    "reason": "no digital pages with a text layer to compare against",
                    "pages": page_results,
                    "source_words": 0,
                    "editable_words": 0,
                }
                number_groups = {
                    "status": "not_applicable",
                    "reason": "no digital pages with number groups to compare against",
                }
        else:
            elements = []
            low_confidence = []
            numbers_ocr = []
            ocr_pages = 0
            text_pages = 0
            ocr_fallback = 0
            # Per-page check data for bug BV-05: an OCR page must not switch
            # off the coverage/number checks for the digital pages. Each page
            # is recorded individually (digital pages checked, OCR/fallback
            # pages reported as not_applicable).
            page_checks: list[dict] = []
            for page in doc:
                pageno = page.number + 1
                flag, _reason = needs_ocr(page.get_text("text"))
                if args.no_ocr:
                    flag = False
                if args.force_ocr:
                    flag = True
                if flag:
                    ocr_pages += 1
                    page_elements = None
                    page_kind = None
                    page_reason = None
                    try:
                        page_elements = ocr_page(
                            page,
                            dpi=args.dpi,
                            lang=args.lang,
                            psm=args.psm,
                            timeout=args.timeout,
                        )
                        page_kind = "ocr"
                        page_reason = "OCR page: no source text layer"
                    except OcrFailure as exc:
                        # OCR failed on this page. If the page has an embedded
                        # text layer (even a fragmented one), fall back to it so
                        # the document is not lost entirely. A truly blank page
                        # with no text layer still fails loudly.
                        if page.get_text("text").strip():
                            text_pages += 1
                            ocr_fallback += 1
                            page_elements = elements_from_text_page(
                                page, dpi=args.dpi
                            )
                            page_kind = "digital"
                            page_reason = "OCR fallback to text layer"
                        else:
                            raise
                else:
                    text_pages += 1
                    page_elements = elements_from_text_page(page, dpi=args.dpi)
                    page_kind = "digital"
                    page_reason = "text layer"

                # Every page that produced elements is now included in the
                # output (bug BV-01: the OCR-fallback page is no longer
                # dropped by a stray `continue`). Fallback and digital pages
                # use the text layer, so they are coverage-checked like any
                # digital page; OCR pages are reported as not_applicable
                # individually and never disable the digital pages' checks
                # (bug BV-05).
                elements.extend(page_elements)
                low, nums = low_confidence_words(page_elements, page=pageno)
                low_confidence.extend(low)
                numbers_ocr.extend(nums)
                if page_kind == "digital":
                    source = _page_source_words(page)
                    page_checks.append(
                        {
                            "page": pageno,
                            "kind": "digital",
                            "source_words": source,
                            "element_words": _element_words(page_elements),
                            "source_number_groups": NUMBER_GROUP_RE.findall(
                                page.get_text("text")
                            ),
                            "element_number_groups": _element_number_groups(
                                page_elements
                            ),
                        }
                    )
                else:
                    page_checks.append(
                        {
                            "page": pageno,
                            "kind": page_kind,
                            "status": "not_applicable",
                            "reason": page_reason,
                        }
                    )

            # Per-page coverage/number checks for digital pages. Digital pages
            # include OCR-fallback pages (they use the text layer, bug BV-01).
            # OCR pages are reported as not_applicable individually and never
            # disable the checks for the digital pages (bug BV-05).
            digital = [c for c in page_checks if c["kind"] == "digital"]
            page_results: list[dict] = []
            all_pass = True
            total_source = 0
            total_matched = 0
            total_missing = 0
            missing_words: list[str] = []
            for c in digital:
                cov = measure(c["source_words"], c["element_words"])
                status = "pass" if cov["coverage"] >= args.min_coverage else "fail"
                if status == "fail":
                    all_pass = False
                total_source += cov["source_words"]
                total_matched += cov["matched_words"]
                total_missing += cov["missing_count"]
                missing_words.extend(cov["missing_words"])
                page_results.append(
                    {
                        "page": c["page"],
                        "kind": "digital",
                        "coverage": cov["coverage"],
                        "status": status,
                        "source_words": cov["source_words"],
                        "editable_words": cov["editable_words"],
                        "missing_count": cov["missing_count"],
                        "missing_words": cov["missing_words"],
                    }
                )
            non_digital = [
                {
                    "page": c["page"],
                    "kind": c["kind"],
                    "status": c.get("status", "not_applicable"),
                    "reason": c.get("reason"),
                }
                for c in page_checks
                if c["kind"] != "digital"
            ]
            page_results.extend(non_digital)
            page_results.sort(key=lambda item: item["page"])

            if digital:
                overall_pct = (
                    round(100.0 * total_matched / total_source, 2)
                    if total_source
                    else 100.0
                )
                coverage = {
                    "status": "pass" if all_pass else "fail",
                    "pages": page_results,
                    "source_words": total_source,
                    "editable_words": sum(
                        r.get("editable_words", 0)
                        for r in page_results
                        if r.get("kind") == "digital"
                    ),
                    "coverage": overall_pct,
                    "missing_count": total_missing,
                    "missing_words": missing_words,
                }
                src_numbers = [
                    g
                    for c in digital
                    for g in NUMBER_GROUP_RE.findall(
                        doc[c["page"] - 1].get_text("text")
                    )
                ]
                editable_numbers = [
                    g
                    for c in digital
                    for g in NUMBER_GROUP_RE.findall(
                        " ".join(c["element_words"])
                    )
                ]
                number_groups = compare_number_groups(src_numbers, editable_numbers)
            else:
                coverage = {
                    "status": "not_applicable",
                    "reason": "no digital pages with a text layer to compare against",
                    "pages": page_results,
                    "source_words": 0,
                    "editable_words": 0,
                }
                number_groups = {
                    "status": "not_applicable",
                    "reason": "no digital pages with number groups to compare against",
                }

            all_elements = elements
            summary = build(elements, out, font=args.font)
            summary.update(
                {
                    "pages": doc.page_count,
                    "pages_ocr": ocr_pages,
                    "pages_text_layer": text_pages,
                    "pages_ocr_fallback": ocr_fallback,
                }
            )
            pages_ocr = ocr_pages

        summary.update({"file": args.pdf, "out": out, "mode": mode})
        # Numbers for the report: layout mode with OCR pages reads them back
        # from the DOCX (no element list to scan); compatible mode uses the
        # element list / source text layer as before.
        if mode == "layout" and pages_ocr:
            numbers = _numbers(words=docx_words(out))
        else:
            numbers = _numbers(
                elements=all_elements or None,
                words=source_words(doc) if not pages_ocr else None,
            )
        summary.update(
            _report_and_check(
                args,
                out,
                doc,
                mode=mode,
                pages_ocr=pages_ocr,
                low_confidence=low_confidence,
                numbers_ocr=numbers_ocr,
                numbers=numbers,
                coverage=coverage,
                number_groups=number_groups,
                postprocess=summary.get("postprocess", []),
            )
        )

        cov = summary["coverage"]
        if cov["status"] == "fail":
            message = (
                f"editable coverage {cov['coverage']}% is below "
                f"{args.min_coverage}% ({cov['missing_count']} words missing)"
            )
            if args.allow_low_coverage:
                summary["warning"] = message
            else:
                raise CliError(message, exit_code=4, summary=summary)

        numbers_check = summary["number_groups"]
        if numbers_check["status"] == "fail":
            missing = ", ".join(numbers_check["missing"][:5]) or "none"
            extra = ", ".join(numbers_check["extra"][:5]) or "none"
            raise CliError(
                "number groups differ from the source "
                f"(missing: {missing}; extra: {extra})",
                exit_code=5,
                summary=summary,
            )
        return summary
    except OcrFailure as exc:
        raise CliError(str(exc), exit_code=6) from exc
    finally:
        doc.close()


def cmd_pdf2txt(args) -> dict:
    _tessdata(args.tessdata)
    with _open(
        args.pdf,
        password=args.password,
        max_pages=args.max_pages,
        max_mb=args.max_mb,
        allow_repaired=args.allow_repaired,
    ) as doc:
        _require_ocr_if_needed(doc, args)
        chunks = []
        ocr_pages = 0
        for page in doc:
            text = page.get_text("text")
            flag, _reason = needs_ocr(text)
            if args.force_ocr:
                flag = True
            if args.no_ocr:
                flag = False
            if flag:
                ocr_pages += 1
                elements = ocr_page(
                    page,
                    dpi=args.dpi,
                    lang=args.lang,
                    psm=args.psm,
                    timeout=args.timeout,
                )
                body = "\n\n".join(
                    e.text if hasattr(e, "text") else "" for e in elements
                )
            else:
                body = "\n".join(ln.strip() for ln in text.splitlines() if ln.strip())
            chunks.append(clean_text(body))

        out = args.out or str(Path(args.pdf).with_suffix(".txt"))
        Path(out).write_text("\n\n".join(chunks), encoding="utf-8")
        return {
            "file": args.pdf,
            "out": out,
            "pages": len(doc),
            "pages_ocr": ocr_pages,
            "chars": sum(len(c) for c in chunks),
        }


def cmd_clean(args) -> dict:
    src = Path(args.docx)
    if not src.is_file():
        raise CliError(f"file not found: {args.docx}")
    out = args.out or str(src.with_name(src.stem + "-clean.docx"))
    summary = clean_docx(str(src), out, font=args.font)
    summary.update({"file": str(src), "out": out})
    return summary


def _x2t() -> Path:
    """Find ONLYOFFICE's headless `x2t` converter."""
    candidates: list[Path] = []
    if os.environ.get("X2T_BIN"):
        candidates.append(Path(os.environ["X2T_BIN"]))
    found = shutil.which("x2t")
    if found:
        candidates.append(Path(found))
    candidates.extend(
        [
            Path("/opt/onlyoffice/desktopeditors/converter/x2t"),
            Path("/usr/lib/onlyoffice/documentserver/server/FileConverter/bin/x2t"),
            Path("/usr/bin/x2t"),
        ]
    )
    for candidate in candidates:
        if candidate.is_file():
            return candidate.resolve()
    raise CliError(
        "ONLYOFFICE x2t is required for DOCX -> PDF; install ONLYOFFICE "
        "Desktop Editors or set X2T_BIN to the converter path"
    )


def _all_fonts_js(converter_dir: Path) -> Path:
    """Locate the font catalogue x2t needs to render Arabic text."""
    config = converter_dir / "DoctRenderer.config"
    if config.is_file():
        try:
            declared = ET.parse(config).getroot().findtext("allfonts")
        except ET.ParseError:
            declared = None
        if declared:
            candidate = Path(declared)
            if not candidate.is_absolute():
                candidate = (converter_dir / candidate).resolve()
            if candidate.is_file():
                return candidate
    data_home = os.environ.get("XDG_DATA_HOME") or str(
        Path.home() / ".local" / "share"
    )
    candidates = [
        Path(data_home)
        / "onlyoffice"
        / "desktopeditors"
        / "data"
        / "fonts"
        / "AllFonts.js",
        Path("/opt/onlyoffice/desktopeditors/editors/sdkjs/common/AllFonts.js"),
    ]
    for candidate in candidates:
        if candidate.is_file():
            return candidate.resolve()
    raise CliError(
        "ONLYOFFICE font catalogue (AllFonts.js) was not found; open the "
        "document once in ONLYOFFICE so it can build the font list"
    )


def _private_x2t(tmp: Path) -> Path:
    """Copy x2t into a private directory with an absolute-path config.

    Desktop Editors ships a config whose `allfonts` path does not exist on a
    fresh Linux install. Running the binary in place then fails with
    `DoctRenderer: error code="open"`. A private copy lets us point every
    resource at an existing absolute path without touching system files.
    """
    real = _x2t()
    source = real.parent
    private = tmp / "converter"
    private.mkdir(parents=True, exist_ok=True)
    shutil.copy2(real, private / "x2t")
    for item in source.iterdir():
        if item.name in {"x2t", "DoctRenderer.config"} or not item.is_file():
            continue
        try:
            os.symlink(item, private / item.name)
        except OSError:
            shutil.copy2(item, private / item.name)

    fonts = _all_fonts_js(source)
    config = source / "DoctRenderer.config"
    if config.is_file():
        try:
            root = ET.parse(config).getroot()
        except ET.ParseError as exc:
            raise CliError(f"invalid ONLYOFFICE converter config: {config}") from exc
        for child in root:
            if child.text and child.tag != "allfonts":
                candidate = Path(child.text)
                if not candidate.is_absolute():
                    child.text = str((source / candidate).resolve())
        node = root.find("allfonts")
        if node is None:
            node = ET.SubElement(root, "allfonts")
        node.text = str(fonts)
    else:
        install = source.parent
        root = ET.Element("Settings")
        for path in (
            install / "editors/sdkjs/common/Native/native.js",
            install / "editors/sdkjs/common/Native/jquery_native.js",
            install / "editors/web-apps/vendor/xregexp/xregexp-all-min.js",
        ):
            ET.SubElement(root, "file").text = str(path)
        ET.SubElement(root, "allfonts").text = str(fonts)
        ET.SubElement(root, "sdkjs").text = str(install / "editors/sdkjs")
        ET.SubElement(root, "dictionaries").text = str(install / "dictionaries")
    ET.ElementTree(root).write(private / "DoctRenderer.config", encoding="utf-8")
    return private / "x2t"


def cmd_docx2pdf(args) -> dict:
    src = Path(args.docx).resolve()
    if not src.is_file():
        raise CliError(f"file not found: {args.docx}")
    out = Path(args.out).resolve() if args.out else src.with_suffix(".pdf")
    out.parent.mkdir(parents=True, exist_ok=True)
    out.unlink(missing_ok=True)

    with tempfile.TemporaryDirectory() as tmp:
        x2t = _private_x2t(Path(tmp))
        try:
            proc = subprocess.run(
                [str(x2t), str(src), str(out)],
                cwd=tmp,
                capture_output=True,
                text=True,
                timeout=args.timeout,
            )
        except subprocess.TimeoutExpired as exc:
            raise CliError(
                f"ONLYOFFICE timed out after {args.timeout}s converting {src}"
            ) from exc
        if proc.returncode != 0 or not out.is_file() or out.stat().st_size == 0:
            detail = (proc.stderr or proc.stdout).strip()
            message = "ONLYOFFICE could not convert the file"
            raise CliError(message + (f": {detail}" if detail else ""))

    with _open(str(out), max_pages=args.max_pages, max_mb=args.max_mb) as pdf:
        pages = len(pdf)
    return {"file": str(src), "out": str(out), "pages": pages, "mode": "docx2pdf"}


def cmd_batch(args) -> dict:
    """Convert a folder of PDFs, reporting each file on its own line."""
    root = Path(args.directory)
    if not root.is_dir():
        raise CliError(f"directory not found: {args.directory}")
    files = sorted(
        p for p in root.rglob(args.pattern) if p.is_file()
    ) if args.recursive else sorted(p for p in root.glob(args.pattern) if p.is_file())
    if not files:
        raise CliError(f"no files matching {args.pattern!r} in {args.directory}")

    results = []
    for pdf in files:
        per = argparse.Namespace(**vars(args))
        per.pdf = str(pdf)
        per.out = str(Path(args.out_dir) / (pdf.stem + "-nahw.docx")) if args.out_dir else None
        per.report = None
        try:
            summary = cmd_pdf2docx(per)
            results.append(
                {
                    "file": str(pdf),
                    "status": "ok",
                    "out": summary["out"],
                    "coverage": summary["coverage"]["status"],
                }
            )
        except CliError as exc:
            results.append({"file": str(pdf), "status": "error", "error": str(exc)})
        print(json.dumps(results[-1], ensure_ascii=False), flush=True)

    failed = sum(1 for r in results if r["status"] == "error")
    return {"files": len(results), "failed": failed, "results": results}


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="docdesk",
        description="Arabic-first PDF/DOCX conversion and cleanup.",
    )
    p.add_argument("--version", action="version", version=f"docdesk {__version__}")
    sub = p.add_subparsers(dest="command", required=True)

    common = argparse.ArgumentParser(add_help=False)
    common.add_argument("--dpi", type=int, default=300, help="render DPI (default 300)")
    common.add_argument("--lang", default="ara", help="tesseract language (default ara)")
    common.add_argument("--psm", type=int, default=3, help="tesseract page mode")
    common.add_argument("--tessdata", default=None, help="path to tessdata folder")
    common.add_argument("--font", default=DEFAULT_FONT, help="complex-script font")
    common.add_argument("--password", default=None, help="password for an encrypted PDF")
    common.add_argument(
        "--allow-repaired",
        action="store_true",
        help="accept a damaged PDF that MuPDF must repair (not recommended)",
    )
    common.add_argument("--max-pages", type=int, default=500)
    common.add_argument("--max-mb", type=float, default=200.0)
    common.add_argument("--timeout", type=int, default=180, help="seconds per tool call")
    common.add_argument(
        "--min-coverage",
        type=float,
        default=MIN_COVERAGE,
        help="fail below this editable-word coverage (default 98; 0 disables)",
    )
    common.add_argument("--report", default=None, help="path for review JSON")
    common.add_argument(
        "--allow-postprocess-failure",
        action="store_true",
        help="exit 0 even if an RTL/mixed-run post-processing step failed "
        "(the failure is still written to the report)",
    )
    common.add_argument(
        "--allow-low-coverage",
        action="store_true",
        help="warn instead of failing when coverage is below --min-coverage",
    )

    i = sub.add_parser("info", help="report whether each page needs OCR", parents=[common])
    i.add_argument("pdf")
    i.set_defaults(func=cmd_info)

    d = sub.add_parser("pdf2docx", parents=[common], help="PDF -> editable DOCX")
    d.add_argument("pdf")
    d.add_argument("-o", "--out")
    d.add_argument("--force-ocr", action="store_true")
    d.add_argument("--no-ocr", action="store_true")
    d.add_argument(
        "--mode",
        choices=("layout", "compatible", "text"),
        default="layout",
        help=(
            "layout keeps the original design with DrawingML shapes; "
            "compatible uses only paragraphs and tables (text is a legacy alias)"
        ),
    )
    d.set_defaults(func=cmd_pdf2docx)

    t = sub.add_parser("pdf2txt", parents=[common], help="PDF -> clean UTF-8 text")
    t.add_argument("pdf")
    t.add_argument("-o", "--out")
    t.add_argument("--force-ocr", action="store_true")
    t.add_argument("--no-ocr", action="store_true")
    t.set_defaults(func=cmd_pdf2txt)

    c = sub.add_parser("clean", parents=[common], help="normalise an Arabic DOCX")
    c.add_argument("docx")
    c.add_argument("-o", "--out")
    c.set_defaults(func=cmd_clean)

    x = sub.add_parser(
        "docx2pdf",
        parents=[common],
        help="DOCX -> PDF through ONLYOFFICE (for round-trip checks)",
    )
    x.add_argument("docx")
    x.add_argument("-o", "--out")
    x.set_defaults(func=cmd_docx2pdf)

    b = sub.add_parser("batch", parents=[common], help="convert every PDF in a folder")
    b.add_argument("directory")
    b.add_argument("--pattern", default="*.pdf")
    b.add_argument("--out-dir", default=None)
    b.add_argument("--recursive", action="store_true")
    b.add_argument("--force-ocr", action="store_true")
    b.add_argument("--no-ocr", action="store_true")
    b.add_argument(
        "--mode", choices=("layout", "compatible", "text"), default="layout"
    )
    b.set_defaults(func=cmd_batch)
    return p


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    try:
        summary = args.func(args)
    except CliError as exc:
        if exc.summary is not None:
            print(json.dumps(exc.summary, ensure_ascii=False, indent=2))
        print(f"error: {exc}", file=sys.stderr)
        return exc.exit_code
    except OcrFailure as exc:
        print(f"error: {exc}", file=sys.stderr)
        return 6
    except (pymupdf.FileDataError, pymupdf.EmptyFileError, OSError) as exc:
        print(f"error: cannot read file: {exc}", file=sys.stderr)
        return 2
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    if isinstance(summary, dict) and summary.get("failed"):
        return 5
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
