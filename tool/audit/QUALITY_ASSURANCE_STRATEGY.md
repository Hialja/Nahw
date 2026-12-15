# Nahw — Quality Assurance Strategy

**Phase 3 — Production Remediation Planning.** This document is a plan only. No application source code is modified here.

**References:** `Downloads/BUG_VERIFICATION.md` (findings BV-01..BV-12) and `tool/tests/` (existing scan-measurement harness: `make_degraded.py`, `measure_scans.py`, `benchmark_ocr.py`, `baseline_scans.json`, `after_scans.json`).

**Goal:** a measurable, repeatable validation system for Arabic PDF-to-DOCX conversion, with separate scores for word errors, character errors, numbers/dates, reading order, table structure, editable coverage, visual similarity, and DOCX structural validity.

---

## 1. The eight quality metrics

Each metric below states: what it measures, how it is calculated, the ground truth it needs, whether it can be automatic, and what it cannot tell us.

### 1.1 Word Error Rate (WER)

**What:** percentage of source words that are missing, substituted, or inserted in the editable DOCX output.

**Calculation:**
1. Extract source words from the PDF text layer using `coverage.source_words` (fragmented Arabic rejoined via `rejoin_fragmented_text`; watermarks excluded).
2. Extract editable words from the DOCX using `coverage.docx_words` (paragraphs, tables, DrawingML text boxes).
3. Normalise both sides: NFC/NFKC, strip bidi and control chars, drop diacritics and tatweel, lowercase, split at Arabic/Latin/digit boundaries (`split_tokens`).
4. Compute multiset overlap: matched = sum(min(source_count, editable_count)) over tokens.
5. WER = 100 × (1 − matched / source_words). Equivalently WER = 100 − coverage%.

**Ground truth:** the PDF's own text layer (digital documents). For scanned documents, a human transcript.

**Automatic:** yes, for digital documents and for scanned documents that have a transcript.

**Cannot tell us:** reading order, table structure, visual layout, or whether a wrong number is "close enough" to pass legal review.

### 1.2 Character Error Rate (CER)

**What:** character-level accuracy, catching errors that word-level matching hides (e.g. a single wrong letter inside a name, or joined/split words).

**Calculation:**
1. Join normalised source tokens into one string per page; join normalised editable tokens into one string per page.
2. Compute Levenshtein edit distance (substitutions + deletions + insertions) between the two strings.
3. CER = 100 × distance / source_characters.

**Ground truth:** same as WER.

**Automatic:** yes.

**Cannot tell us:** which character errors matter (a digit error in an amount matters more than a vowel in prose).

### 1.3 Number and date accuracy

**What:** whether every number, date, amount, and case reference in the source appears correctly in the output — the highest-stakes content in legal documents.

**Calculation:**
1. Extract number groups from the source PDF using `NUMBER_GROUP_RE` (`\d+(?:[/.\-:,]\d+)+`) per page, in reading order (`coverage.source_number_groups`).
2. Extract number groups from the DOCX, one paragraph/text box at a time (not glued across boxes — `coverage.docx_number_groups` already does this).
3. Normalise Arabic-Indic digits to Western before comparison.
4. Report: correct (multiset match), missing (in source, absent from output), wrong (in output, not in source, or in a different position).
5. Accuracy = 100 × matched_numbers / source_numbers. Documents with no numbers are excluded from this metric (not scored as 0%).

**Ground truth:** source text layer or human transcript.

**Automatic:** yes.

**Cannot tell us:** whether a number is in the right *column* of a table (covered by table-structure accuracy) or whether a date is semantically valid.

### 1.4 Reading-order accuracy

**What:** whether blocks, paragraphs, table rows, and lines appear in the output in the same logical sequence as the source — critical for Arabic (RTL) and multi-column documents.

**Calculation (two levels):**
1. Block/paragraph level: extract the sequence of non-empty blocks from the source (PyMuPDF blocks in reading order) and from the DOCX (paragraphs + table rows in document order). Compare sequences with an edit-distance / longest-common-subsequence score; report block-level recall and position displacement.
2. Line level (scanned/OCR pages): compare the sequence of OCR line texts against the transcript lines; report line-order recall.

**Ground truth:** source block order (digital) or human-annotated line order (scanned).

**Automatic:** block-level yes; line-level yes when a transcript exists.

**Human review required:** yes — a machine cannot judge whether a two-column contract was read left-column-then-right-column correctly without seeing the layout. Block-level automatic score is a screen; final sign-off is human.

### 1.5 Table structure accuracy

**What:** whether tables keep the same rows, columns, and cell contents.

**Calculation:**
1. Detect tables in the source (PyMuPDF `find_tables` for digital; ruled-grid detection for scanned).
2. For each table: compare row count, column count, and each cell's normalised text against the DOCX table (python-docx `doc.tables`).
3. Report: tables detected, tables reproduced, cell-level exact match %, missing/extra rows/columns.

**Ground truth:** source table structure.

**Automatic:** yes.

**Cannot tell us:** merged-cell semantics, header-row identification, or whether a table that spans a page break stayed intact.

### 1.6 Editable-content coverage

**What:** the share of source words that survive as *editable* DOCX text (not baked into a background image). This is the existing 98% gate.

**Calculation:** `coverage.measure(source_words(doc), docx_words(out))` → `coverage`%. Report also `missing_words` and `missing_count`.

**Ground truth:** source text layer (digital only). Scored `not_applicable` for documents with OCR pages (BV-05 fix makes this per-page, so digital pages in a mixed document are still scored).

**Automatic:** yes.

**Cannot tell us:** visual placement, reading order, or numbers inside images.

### 1.7 Visual similarity

**What:** whether the rendered DOCX looks like the source PDF (stamps, signatures, logos, watermarks, layout) — the only metric that catches graphics loss (BV-06).

**Calculation:**
1. Render source PDF pages to PNG at 150 dpi.
2. Convert DOCX back to PDF (ONLYOFFICE `x2t` or LibreOffice headless) and render to PNG at the same dpi.
3. Compare page images: structural similarity (SSIM) or pixel-difference percentage, aligned by page size; report per-page and document-average similarity.
4. Additionally, verify presence of expected media: extract DOCX embedded images and confirm stamp/logo blobs exist (pixel check).

**Ground truth:** source PDF render.

**Automatic:** yes (image diff + media presence).

**Human review required:** yes — SSIM cannot tell whether a stamp is *legible* or in the right place; a human must confirm stamps/signatures/logos survived.

### 1.8 DOCX structural validity

**What:** whether the output is a well-formed OOXML package that office suites can open — the unopenable-file bug (BV-02).

**Calculation:**
1. ZIP well-formedness: `zipfile.testzip` / open all parts.
2. Required parts present: `[Content_Types].xml`, `word/document.xml`, `word/_rels/document.xml.rels`, `docProps`.
3. Relationships: every `Id` attribute is unique and namespaced correctly (`{package ns}Id`); every `Target` resolves to an existing part.
4. Schema validation: `word/document.xml` against the vendored ECMA-376 `wml.xsd` (strip the Microsoft `wps` extension before strict validation, as existing tests do).
5. Open-in-suite smoke test: convert DOCX → PDF with ONLYOFFICE/LibreOffice and confirm it opens and page count > 0.

**Ground truth:** none needed (property-based).

**Automatic:** yes.

**Human review required:** spot check in Word desktop/mobile and ONLYOFFICE for a sample of outputs.

---

## 2. Automatic vs human review

| Metric | Automatic? | Human review? |
|---|---|---|
| WER | Yes | No |
| CER | Yes | No |
| Number/date accuracy | Yes | Yes (critical amounts/dates spot-checked) |
| Reading-order accuracy | Partially (block-level) | Yes (layout judgement) |
| Table structure accuracy | Yes | Yes (merged cells, headers) |
| Editable-content coverage | Yes | No |
| Visual similarity | Yes (SSIM + media presence) | Yes (stamp/signature legibility) |
| DOCX structural validity | Yes | Yes (spot check in Word/ONLYOFFICE) |

**Rule:** nothing reaches a customer with `review_required = false` unless every automatic metric passes *and* a human has signed off on any OCR/scanned page, every table, and every stamp or signature.

---

## 3. Acceptance thresholds (proposed targets)

These thresholds are **starting targets**, not proven claims. They must be validated against the representative test corpus (section 4) before any release. Where the existing scan harness has measured values, they are noted; otherwise the threshold is explicitly marked "to be validated."

### Digital-only documents (text layer present)

| Document type | Editable coverage | Number/date accuracy | WER | CER | Table structure | DOCX validity |
|---|---|---|---|---|---|---|
| Arabic-only | ≥ 98% (existing gate) | 100% | ≤ 2% | ≤ 1% | 100% cell match | Valid, opens |
| French-only | ≥ 98% | 100% | ≤ 2% | ≤ 1% | 100% cell match | Valid, opens |
| English-only | ≥ 98% | 100% | ≤ 2% | ≤ 1% | 100% cell match | Valid, opens |
| Arabic/French bilingual | ≥ 95% (to be validated) | 100% | ≤ 5% | ≤ 2% | 100% cell match | Valid, opens |

**Rationale:** digital Arabic already passes 98% on the five mock fixtures (existing suite). Bilingual is lower because French stopwords (`le`, `de`, `la`) are dropped by the OCR merge's credibility filter (BV-10 evidence). These are targets to confirm, not guarantees.

### Mixed scanned and digital documents

| Document type | WER (clean scan ≥300 dpi) | WER (degraded scan ~150–200 dpi) | Number/date accuracy | Editable coverage (digital pages only) | review_required |
|---|---|---|---|---|---|
| Arabic-only scanned | ≤ 15% (to be validated) | ≤ 25% (to be valid) | ≥ 90% | n/a | true |
| French/bilingual scanned | ≤ 20% (to be validated) | ≤ 30% (to be validated) | ≥ 85% (to be validated) | n/a | true |
| Mixed digital + scanned | digital pages ≥ 98% | scanned pages as above | ≥ 90% overall | ≥ 98% digital pages | true if any OCR page |

**Measured baseline (synthetic degraded scans of the five mock fixtures, pooled, layout mode):**
- clean300: recall 86.1%, precision 80.5%, numbers 73/94 correct
- scan200: recall 80.9%, precision 76.5%, numbers 70/94
- scan150_bad: recall 76.7%, precision 76.6%, numbers 61/94

These are *synthetic* damage on five documents. They indicate the current rough range but are **not** a production accuracy claim. The sworn-translator fixture (78% Latin) scores far worse (word recall ~60%), confirming BV-10 hits bilingual/French scans hardest.

**Policy:** all scanned output is delivered as a reviewed draft with `review_required = true`. No scanned document reaches a customer without human sign-off on numbers, tables, and stamps, regardless of automatic scores.

---

## 4. Building a representative, legally safe test corpus

Do not rely exclusively on artificially generated PDFs (they cannot capture real font embedding, skewed scans, stamps, or two-column layouts).

### Corpus composition (fixture matrix)

| Category | Examples | Minimum count |
|---|---|---|
| Arabic-only digital | contracts, court judgments, legal notices | 5 |
| French-only digital | letters, forms | 3 |
| English-only digital | contracts, correspondence | 3 |
| Arabic/French bilingual | sworn translator files, court docs | 5 |
| Scanned Arabic (clean 300 dpi) | re-renders of the above | 5 |
| Scanned Arabic (degraded 150–200 dpi, noise/skew/JPEG) | `make_degraded` levels | 5 |
| Scanned French/bilingual | sworn translator scans | 3 |
| Digital with tables | invoices, fee schedules | 4 |
| Scanned with tables (ruled + borderless) | `scan_table`-type fixtures | 3 |
| Stamps / signatures / logos | court seals, signature pages | 5 |
| Mixed pages (digital + scanned in one file) | annexes, exhibits | 3 |
| Blank pages, cover pages, image-only pages | edge cases | 3 |

**Total target:** 40–60 documents.

### How to build it legally (no client data)

1. **Use existing mock fixtures.** The five `mock_*.pdf` files in `tool/test-files/` are synthetic ("MOCK DOCUMENT - FOR TESTING ONLY") and carry no client data. Extend this family with more synthetic legal-looking documents that contain no real names, numbers, or cases.
2. **Generate from public-domain text.** Use out-of-copyright legislation, official gazettes, or public templates; redact or fictionalise all names, amounts, dates, and ID numbers.
3. **Create scans intentionally.** Render digital PDFs to images and re-wrap as image-only PDFs (`make_degraded.py`), plus apply rotation, noise, blur, JPEG compression to simulate real scanner output.
4. **Never include real client documents.** The repository currently holds business documents (outreach CSVs, invoices) that must not become test fixtures (SEC-01).
5. **Keep ground-truth transcripts.** For every scanned fixture, store a matching UTF-8 `.txt` transcript (same stem) so `benchmark_ocr.py` can score WER/CER/numbers automatically.
6. **Version and checksum the corpus.** Record each fixture's source and degradation parameters so regressions are reproducible.

---

## 5. Measurement process

1. Convert each fixture in both modes (`layout`, `compatible`) plus `pdf2txt`.
2. Run all eight metrics; record in `audit/qa-results.json` (or similar).
3. Compare against the previous run (baseline stored in `tests/baseline_scans.json` style).
4. Any metric below threshold, or any regression vs. baseline, blocks release.
5. Re-measure after every OCR/layout change; never tune against a single file.
