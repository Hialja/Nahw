"""Measure OCR recall/precision against real scans with ground truth.

This is a harness, not a result. Supply 20–30 real scanned PDFs and a matching
UTF-8 .txt transcript for each one, then run:

    python tests/benchmark_ocr.py --scans ./real-scans --truth ./real-scans/truth \
        --out ocr-benchmark.json

Ground-truth files must have the same stem as the PDF. Tokens are compared the
same way as editable coverage: Unicode-normalised, diacritic-free, split at
Arabic/Latin/digit boundaries. Numbers are scored separately because a confident
digit error is exactly the failure a reviewer cannot see.

OCR failures are scored as zero, counts are pooled before percentages are
computed, and files with no numbers do not contribute a 0% number score.
"""

from __future__ import annotations

import argparse
import json
import sys
from collections import Counter
from pathlib import Path

import pymupdf

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from docdesk.cli import _tessdata  # noqa: E402
from docdesk.ocr import OcrFailure, ocr_page  # noqa: E402
from docdesk.pdftext import normalise_token, split_tokens  # noqa: E402

def tokens(text: str) -> Counter:
    return Counter(
        n for t in split_tokens([text]) if (n := normalise_token(t))
    )


def numbers(text: str) -> Counter:
    return Counter(n for t in split_tokens([text]) if (n := normalise_token(t)) and n.isdigit())


def score_counts(ref: Counter, got: Counter, ref_numbers: Counter,
                 got_numbers: Counter) -> dict:
    """Score from counts so the aggregate can pool files instead of averaging."""
    matched = sum((ref & got).values())
    number_matched = sum((ref_numbers & got_numbers).values())
    source_words, ocr_words = sum(ref.values()), sum(got.values())
    source_numbers = sum(ref_numbers.values())
    return {
        "source_words": source_words,
        "ocr_words": ocr_words,
        "matched_words": matched,
        "word_recall": round(100 * matched / source_words, 2) if source_words else 0.0,
        "word_precision": round(100 * matched / ocr_words, 2) if ocr_words else 0.0,
        "source_numbers": source_numbers,
        "matched_numbers": number_matched,
        # A file with no numbers has no number accuracy, not 0% accuracy.
        "number_accuracy": (
            round(100 * number_matched / source_numbers, 2) if source_numbers else None
        ),
        "missing_numbers": (
            sorted((ref_numbers - got_numbers).elements()) if source_numbers else []
        ),
    }


def score_pair(truth: str, predicted: str) -> dict:
    return score_counts(
        tokens(truth), tokens(predicted), numbers(truth), numbers(predicted)
    )


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--scans", required=True, help="folder of scanned PDFs")
    parser.add_argument("--truth", help="folder of .txt transcripts (default: scans)")
    parser.add_argument("--dpi", type=int, default=300)
    parser.add_argument("--lang", default="ara")
    parser.add_argument("--psm", type=int, default=3)
    parser.add_argument("--timeout", type=int, default=180)
    parser.add_argument("--out", help="write aggregate JSON report here")
    parser.add_argument("--tessdata", help="folder containing ara.traineddata")
    args = parser.parse_args()
    _tessdata(args.tessdata)

    scan_dir = Path(args.scans)
    truth_dir = Path(args.truth) if args.truth else scan_dir
    if not scan_dir.is_dir():
        parser.error(f"scans folder not found: {scan_dir}")
    pdfs = sorted(scan_dir.glob("*.pdf"))
    if not pdfs:
        parser.error(f"no PDFs found in {scan_dir}")

    results = []
    for pdf in pdfs:
        truth_file = truth_dir / f"{pdf.stem}.txt"
        if not truth_file.is_file():
            print(f"skip {pdf.name}: no ground truth {truth_file}", file=sys.stderr)
            continue
        truth_text = truth_file.read_text(encoding="utf-8")
        ref, ref_numbers = tokens(truth_text), numbers(truth_text)
        got, got_numbers, error = Counter(), Counter(), None
        try:
            with pymupdf.open(str(pdf)) as doc:
                chunks = []
                for page in doc:
                    elements = ocr_page(
                        page,
                        dpi=args.dpi,
                        lang=args.lang,
                        psm=args.psm,
                        timeout=args.timeout,
                    )
                    chunks.extend(
                        e.text if hasattr(e, "text") else " ".join(
                            cell for row in e.rows for cell in row
                        )
                        for e in elements
                    )
            predicted = "\n".join(chunks)
            got, got_numbers = tokens(predicted), numbers(predicted)
        except OcrFailure as exc:
            # A failed page is a 0% result, not a missing file. Skipping it
            # would make the aggregate better than the actual service.
            error = str(exc)
            print(f"OCR FAILED {pdf.name}: {exc}", file=sys.stderr)

        result = score_counts(ref, got, ref_numbers, got_numbers)
        result["file"] = pdf.name
        if error:
            result["error"] = error
        results.append(result)
        print(
            f"{pdf.name}: recall {result['word_recall']}% "
            f"precision {result['word_precision']}% "
            f"numbers {result['number_accuracy']}%"
            + ("  [FAILED]" if error else ""),
            flush=True,
        )

    if not results:
        parser.error("no PDF/ground-truth pairs were scored")
    source_words = sum(r["source_words"] for r in results)
    ocr_words = sum(r["ocr_words"] for r in results)
    matched_words = sum(r["matched_words"] for r in results)
    source_numbers = sum(r["source_numbers"] for r in results)
    matched_numbers = sum(r["matched_numbers"] for r in results)
    aggregate = {
        "files": len(results),
        "failed_files": sum(1 for r in results if r.get("error")),
        "files_with_numbers": sum(1 for r in results if r["source_numbers"]),
        "source_words": source_words,
        "matched_words": matched_words,
        "word_recall": round(100 * matched_words / source_words, 2) if source_words else 0.0,
        "word_precision": round(100 * matched_words / ocr_words, 2) if ocr_words else 0.0,
        "number_accuracy": (
            round(100 * matched_numbers / source_numbers, 2) if source_numbers else None
        ),
        "results": results,
    }
    if len(results) < 20:
        aggregate["warning"] = (
            f"only {len(results)} files scored; a production OCR claim needs 20–30 "
            "real scans with ground truth"
        )
    report = json.dumps(aggregate, ensure_ascii=False, indent=2)
    print(report)
    if args.out:
        Path(args.out).write_text(report + "\n", encoding="utf-8")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
