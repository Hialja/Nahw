# Nahw — Fix Roadmap (P0–P3)

**Phase 3 — Production Remediation Planning.** This document is a plan only. No application source code is modified here.

**References:** `Downloads/BUG_VERIFICATION.md` (findings BV-01..BV-12, SEC-01), `Downloads/Nahw architecture overview and audit checklist.md` (Phase 1), `tool/audit/ARCHITECTURE_RECOMMENDATIONS.md`, `tool/audit/QUALITY_ASSURANCE_STRATEGY.md`.

**How to read:** every task lists exact source files, functions/modules, current vs required behavior, dependencies, complexity (S/M/L), regression tests, and acceptance criteria. A developer or coding agent should be able to implement any task from this document alone. Implementation order is defined in `IMPLEMENTATION_ORDER.md`; do not implement out of order.

**Conventions:** paths are relative to `tool/`. `S` = small (1–2 days), `M` = medium (3–5 days), `L` = large (1–2 weeks). Exit codes: 0 ok, 2 bad input, 3 encrypted, 4 coverage, 5 numbers, 6 OCR, 7 post-processing.

---

## How findings map to tasks

| Finding | Severity | Roadmap task(s) | Priority |
|---|---|---|---|
| SEC-01 | Security/privacy | T-SEC-01 | P0 |
| BV-01 | Critical (silent page loss) | T-BV-01 | P0 |
| BV-10 | Critical (invented/corrupted text) | T-BV-10 | P0 |
| BV-05 | Critical enabler (checks off → hides BV-01/BV-10) | T-BV-05 | P0 |
| BV-02 | Critical (unopenable files) | T-BV-02 | P0 |
| BV-04 | High (blank page aborts doc) | T-BV-04 | P1 |
| BV-06 | High (stamps/signatures lost) | T-BV-06 | P1 |
| BV-12 | High (Docker build) | T-BV-12 | P1 |
| BV-03 | Medium (font path; depends on BV-02) | T-BV-03 | P1 |
| BV-07 | Medium (pdf2txt tables) | T-BV-07 | P1 |
| BV-09 | Medium (packaging) | T-BV-09 | P1 |
| BV-11 | Low (timeout traceback) | T-BV-11 | P2 |
| BV-08 | Legal (PyMuPDF licence) | T-BV-08 | P3 (legal gate before sale) |
| — | Quality measurement (BV-10 regression strategy) | T-QA-01 | P2 |
| — | Language detection module | T-ARCH-01 | P2 |

**Shared underlying causes (do not treat these as independent):**
- BV-01 + BV-05: same page loop in `cli.cmd_pdf2docx`. BV-05 switches off *all* checks when any page is OCR, which hides BV-01's silent page loss. Fix BV-05 first so BV-01's loss becomes measurable.
- BV-02 + BV-03: same font module (`docxbuild.py`). BV-03's fix (correct path) would turn silent font omission into unopenable files unless BV-02's broken embedding is fixed/removed first. BV-02 before BV-03.
- BV-04 + BV-11: both are OCR-failure handling (blank page → `OcrFailure` aborts doc; timeout → uncaught `RuntimeError`). Fix both under one exception-handling pass.
- BV-10 corrupts output; BV-05 disables the checks that would catch it. They compound on scanned/French pages.

---

## P0 — Immediate blockers

Anything that can cause silent content loss, invented/corrupted text, unopenable documents, or security/privacy breaches.

### T-SEC-01 — Make the repository private and rotate exposed secrets (SEC-01)

- **Related bug IDs:** SEC-01
- **Exact source files:** repository (GitHub), `tool/sys`, `nahw.zip`, `07-outreach-list.csv`, `06-tracker.csv`
- **Exact functions/modules:** N/A (repository hygiene)
- **Current behavior:** repository is public and contains client-facing business data plus an 11 MB screen capture (`tool/sys`) that may show passwords/tokens/client data, and an unopened `nahw.zip`.
- **Required behavior:** repository private; no credentials, tokens, or client data committed; anything already exposed rotated.
- **Implementation approach:**
  1. Make the GitHub repository private immediately.
  2. Inspect `tool/sys` and `nahw.zip` for passwords, tokens, or client data (do not open `nahw.zip` contents broadly; scan for secrets).
  3. Rotate any credential or token found anywhere it was used.
  4. Remove `tool/sys` and `nahw.zip` from history (rewrite history or contact GitHub support; deleting in a new commit does not remove them from history).
  5. Add a secret-scan step to CI so future commits cannot add secrets.
- **Dependencies:** none. Must be done today, before any code work.
- **Complexity:** S
- **Regression tests:** none (operational). CI secret-scan job added.
- **Acceptance criteria:** repository is private; `tool/sys` and `nahw.zip` inspected; exposed secrets rotated; CI blocks commits containing secrets.

### T-BV-02 — Remove broken font embedding so outputs open (BV-02)

- **Related bug IDs:** BV-02
- **Exact source files:** `docdesk/docxbuild.py` — `embed_fonts` (lines ~175–305), `_FONT_FILES` (lines ~28–31)
- **Exact functions/modules:** `embed_fonts(docx_path, font_name)`
- **Current behavior:** when Noto fonts exist at `/usr/share/fonts/noto/` (Arch layout), `embed_fonts` writes font relationships as namespaced `{ns}Id` attributes, declares `w:fontEmbed` in `settings.xml` instead of `fontTable.xml`, and restarts the relationship ID counter at `rId1`, colliding with existing IDs. Result: LibreOffice reports "source file could not be loaded". CLI exits 0, coverage passes, python-docx reopens without complaint — silent failure.
- **Required behavior:** every output DOCX opens in LibreOffice (and Word/ONLYOFFICE). Fonts are either embedded correctly per ECMA-376 (`word/fonts/`, `word/fontTable.xml`, relationships, content types) or not embedded at all, with no silent corruption and exit 0 only for valid files.
- **Implementation approach:** (chosen for P0 speed/safety) remove the current embedding body so `embed_fonts` is a no-op that returns without modifying the package, and document that fonts are not embedded (matching the old README). Do NOT merely fix the path — that converts silent omission into unopenable files. A correct re-implementation via `fontTable.xml` is a P2/P3 task.
- **Dependencies:** none (but must precede T-BV-03).
- **Complexity:** S
- **Regression tests:**
  - Add `tests/test_font_embedding.py`: with fonts present, convert a document, unzip, assert every relationship has a unique `Id`, assert `word/fontTable.xml` exists or embedding is explicitly off, and assert the file opens in LibreOffice headless (`soffice --convert-to pdf` or `x2t`) with exit 0 and non-zero page count.
  - Re-run existing `tests/test_production.py` (SchemaTests, RealFixtureTests).
- **Acceptance criteria:** on a machine with Noto fonts installed, every compatible and layout output opens in LibreOffice with exit 0; no `w:fontEmbed` in `settings.xml` unless `fontTable.xml` and correct relationships also exist.

### T-BV-05 — Run quality checks page by page; never disable all checks (BV-05)

- **Related bug IDs:** BV-05 (masks BV-01; allows BV-10 corruption to go undetected)
- **Exact source files:** `docdesk/cli.py` — `_report_and_check` (lines ~152–230), specifically the `if pages_ocr:` block (lines ~166–179)
- **Exact functions/modules:** `_report_and_check(args, out, doc, mode, pages_ocr, low_confidence, numbers, postprocess, numbers_ocr)`
- **Current behavior:** if `pages_ocr > 0`, coverage and number-group checks are set to `not_applicable` for *every* page, including digital pages. `review_required` only becomes true when OCR numbers exist. One scanned annex removes protection for the whole file (BV-01's dropped page scores nothing because checks are off).
- **Required behavior:** digital pages are still checked for coverage and numbers even when OCR pages exist; OCR pages are reported separately; `review_required` reflects per-page status; the report lists which pages were checked and which were OCR.
- **Implementation approach:** split `_report_and_check` into per-page measurement: for each page, determine if it was OCR or text-layer; run `measure`/`compare_number_groups` on text-layer pages only; aggregate results; mark OCR pages `not_applicable` individually, not wholesale. `review_required = true` if any page was OCR or any check failed.
- **Dependencies:** T-BV-01 (so the fallback page is present and can be checked). T-BV-05 should be implemented before or together with T-BV-01 verification.
- **Complexity:** M
- **Regression tests:**
  - `tests/test_production.py`: mixed document (2 readable digital pages + 1 OCR page) with a deliberately removed digital word must fail exit 4; report shows the digital page checked and the OCR page `not_applicable`.
  - `fallback-only.pdf` (OCR page with text layer) must not produce `not_applicable` for the whole doc.
- **Acceptance criteria:** a mixed document fails exit 4 when a digital page loses words; OCR pages are marked `not_applicable` individually; `review_required` is true whenever any page is OCR.

### T-BV-01 — Stop dropping the OCR-fallback page in compatible mode (BV-01)

- **Related bug IDs:** BV-01 (silent content loss), enabled by BV-05
- **Exact source files:** `docdesk/cli.py` — `cmd_pdf2docx` compatible loop (lines ~297–339), the `continue` at ~line 329 skips `elements.extend(page_elements)` at ~line 336
- **Exact functions/modules:** `cmd_pdf2docx` compatible branch
- **Current behavior:** when OCR raises `OcrFailure` and the page has a text layer, the handler builds `page_elements` from the text layer then executes `continue`, skipping `elements.extend`. That page is absent from the DOCX; exit 0; `review_required` false. `fallback_only.pdf` yields an empty DOCX with exit 0.
- **Required behavior:** the fallback page's elements are appended like any text page; fallback pages are recorded in the report; a fallback-only document produces a non-empty DOCX.
- **Implementation approach:** remove the separate `continue` path; after building `page_elements` from the text layer, fall through to the shared `elements.extend(page_elements)` and the low-confidence/number recording. Track `ocr_fallback` count and include fallback pages in the report.
- **Dependencies:** T-BV-05 must be in place (or verified together) so the fallback page's presence is actually checked.
- **Complexity:** S
- **Regression tests:**
  - Both modes keep the fallback page's words (including `fallbackclause`, `penalty`, `4815` from the reproduction fixture); exit 0.
  - Fallback-only document produces a non-empty DOCX with the text-layer words.
- **Acceptance criteria:** no page is silently dropped in either mode; fallback pages appear in `report.json`; exit 0 only when all pages are represented.

### T-BV-10 — Stop duplicating and corrupting Latin text on scans (BV-10)

- **Related bug IDs:** BV-10 (invented numbers on French/bilingual scans); detection depends on T-BV-05
- **Exact source files:** `docdesk/ocr.py` — `_merge_passes` (lines ~238–301), used by `ocr_page` (lines ~864–867) and `layout._ocr_lines` (lines ~466–469)
- **Exact functions/modules:** `_merge_passes(primary, secondary)`; `ocr_page`; `layout._ocr_lines`
- **Current behavior:** each word from the `ara+eng` pass is assigned to the nearest `ara` word; groups grow along the row taking every nearby Latin word; words already used by one group are not excluded from the next. On mostly-Latin pages (French/sworn translator), `--lang ara` is primary, so the merge duplicates whole lines (French: 30 source words → 43, invented numbers `18`, `171871`).
- **Required behavior:** each second-pass word is consumed at most once; page/line language selects the primary model; Arabic pages keep the merge benefit; Latin/French pages do not duplicate or invent text; no invented numbers.
- **Implementation approach:**
  1. Add page/line language detection (see T-ARCH-01) to choose `ara` vs `ara+eng` vs `fra+eng` primary per page.
  2. Rewrite `_merge_passes` so each secondary word is marked used and never assigned to two groups; remove row growth that re-uses already-consumed words.
  3. Re-measure on all fixtures at clean300/scan200/scan150_bad; record before/after; do not claim accuracy without measurement.
- **Dependencies:** T-ARCH-01 (language detection) for the model-selection part; T-QA-01 (OCR regression harness) to measure safely; T-BV-05 so scan corruption is actually reported.
- **Complexity:** L
- **Regression tests:**
  - No duplicated lines on French, bilingual, and Arabic fixtures.
  - Word recall/precision thresholds on all five mock fixtures at clean300/scan200/scan150_bad (no regression vs baseline).
  - No invented numbers (output numbers ⊆ source numbers ∪ OCR-read numbers).
  - Test reproducing the French case from BUG_VERIFICATION.md (4-line French scan).
- **Acceptance criteria:** recall/precision not worse than baseline on Arabic fixtures; French/bilingual recall and precision improve vs baseline; zero duplicated lines; zero numbers in output that are not in source or OCR transcript.

---

## P1 — Production requirements

Reliability, installation, packaging, document preservation, and deployment.

### T-BV-04 — Keep blank pages; fail only when the whole document is empty (BV-04)

- **Related bug IDs:** BV-04, BV-11 (shared OCR-failure handling)
- **Exact source files:** `docdesk/cli.py` compatible loop (lines ~303–330); `docdesk/layout.py` `build_layout` OCR-failure branch (lines ~566–582); `docdesk/ocr.py` `ocr_page` (line ~869)
- **Exact functions/modules:** `cmd_pdf2docx` compatible branch; `build_layout`; `ocr_page`
- **Current behavior:** fewer than 40 characters sends a page to OCR; no words raises `OcrFailure`; with no text layer it is re-raised. One blank page aborts the whole document (exit 6, no DOCX), in both modes. Blank page first/middle/last untested.
- **Required behavior:** a visually blank page is kept as a blank page in the DOCX; conversion continues; failure (exit 6, no DOCX) only when the entire document is empty/no usable content.
- **Implementation approach:** distinguish "blank page" (rendered page has no ink / OCR returns no words) from "OCR failed" (Tesseract error or timeout). In `ocr_page` and `build_layout`, if OCR yields no words but the page has a text layer, use the text layer; if neither, emit a blank page placeholder rather than raising; after the page loop, if zero pages produced content, raise exit 6.
- **Dependencies:** T-BV-11 (timeout must be `OcrFailure`, not `RuntimeError`, so blank detection is reliable).
- **Complexity:** M
- **Regression tests:**
  - Blank page first, middle, and last: exit 0, DOCX has all pages, blank page present.
  - Existing `test_blank_scan_fails_instead_of_writing_empty_docx` preserved (wholly blank document still exit 6, no file).
- **Acceptance criteria:** multi-page documents with blank pages convert fully; wholly blank document still fails exit 6 with no DOCX written.

### T-BV-06 — Keep stamps, signatures, and logos in layout mode (BV-06)

- **Related bug IDs:** BV-06
- **Exact source files:** `docdesk/layout.py` — `_draw_background` (lines ~240–261), the `if not drawings and not faint: return 0` guard at ~line 251
- **Exact functions/modules:** `_draw_background(doc, para, page, traces)`
- **Current behavior:** the page background image is only created when the page has vector drawings or faint text. A scanned stamp/logo with no vector art is lost (no media in the DOCX). Adding one thin line keeps the logo — proof it is a side effect, not design.
- **Required behavior:** raster images and the scan region are placed in the background even when there are no vector drawings; warn in the report when something cannot be kept; avoid printing scanned text twice under text boxes.
- **Implementation approach:** in `_draw_background`, if there are images or the page is image-only, render the page as the background regardless of `drawings`/`faint`. Keep the existing erase-opaque-text logic so editable boxes sit over the background without doubling text. Add `background_placed` / `background_reason` to the layout summary and report.
- **Dependencies:** none beyond existing render pipeline.
- **Complexity:** M
- **Regression tests:**
  - Pixel check: stamp and logo present in output media for `scan_stamp.pdf`, `logo_novector.pdf`, `logo_vector.pdf`.
  - No doubled scanned text under OCR text boxes (compare rendered output to source render).
- **Acceptance criteria:** scanned stamp and logo appear in the DOCX media; output does not duplicate scanned text; report records background placement.

### T-BV-12 — Make the Docker image buildable (BV-12)

- **Related bug IDs:** BV-12
- **Exact source files:** `tool/Dockerfile` (line 29 copies `README.md` which is missing)
- **Exact functions/modules:** N/A (Docker build)
- **Current behavior:** `COPY pdf2docx.sh docx2pdf.sh README.md ./` fails because `tool/README.md` was deleted in the latest commit. Docker image cannot be built or shipped.
- **Required behavior:** `docker build` succeeds from a clean checkout; image runs the CLI entrypoint.
- **Implementation approach:** restore `tool/README.md` (`git checkout HEAD~1 -- tool/README.md` or rewrite if content lost). Verify every `COPY` source exists under `tool/`. Build the image outside the source directory (copy `tool/` to a clean staging dir) to prove the Dockerfile is self-contained.
- **Dependencies:** none. Packaging fixes must be tested outside the source directory.
- **Complexity:** S
- **Regression tests:**
  - CI/docker job builds the image from a clean staging copy of `tool/`.
  - Container runs `docdesk --help` and converts a fixture PDF to DOCX.
- **Acceptance criteria:** `docker build` succeeds; `docdesk --help` runs inside the container; a fixture converts to a valid DOCX.

### T-BV-03 — Fix font discovery for Debian/Ubuntu (BV-03) — after BV-02

- **Related bug IDs:** BV-03 (depends on BV-02)
- **Exact source files:** `docdesk/docxbuild.py` — `_FONT_FILES` (lines ~28–31); `tool/Dockerfile` (fonts-noto install)
- **Exact functions/modules:** `embed_fonts` reads `_FONT_FILES`
- **Current behavior:** `_FONT_FILES` hardcodes `/usr/share/fonts/noto/NotoNaskhArabic-*.ttf` (Arch layout). On Ubuntu 24.04 fonts are at `/usr/share/fonts/truetype/noto/`; output has no font parts and no warning.
- **Required behavior:** fonts are discovered on Debian/Ubuntu (`/usr/share/fonts/truetype/noto/`), Arch (`/usr/share/fonts/noto/`), and via fontconfig fallback; embedding (when re-enabled) uses found fonts.
- **Implementation approach:** replace hardcoded paths with a discovery function: check known layouts in order, then `fc-list`/`fontconfig` query for `Noto Naskh Arabic`, then `TESSDATA_PREFIX`-adjacent font dirs. Return empty (no embedding) rather than silently omitting.
- **Dependencies:** T-BV-02 must be resolved first (otherwise correcting the path turns silent omission into unopenable files).
- **Complexity:** S
- **Regression tests:** font discovery returns a path on both layouts; combined with T-BV-02's validity test, output opens in LibreOffice.
- **Acceptance criteria:** on Ubuntu 24.04 with `fonts-noto-core`, fonts are found and embedded (once re-enabled) or omission is explicit, never silent.

### T-BV-07 — Serialise table rows in pdf2txt (BV-07)

- **Related bug IDs:** BV-07 (CLI only, text output)
- **Exact source files:** `docdesk/cli.py` — `cmd_pdf2txt` (line ~428: `e.text if hasattr(e, "text") else ""`)
- **Exact functions/modules:** `cmd_pdf2txt`
- **Current behavior:** table elements on OCR pages contribute `""`, so `Invoice`, `ALPHA 7350`, `BRAVO 9120` are absent from the text file. The DOCX from the same file has the table words.
- **Required behavior:** every cell value appears in the text output; table rows serialised as text.
- **Implementation approach:** when serialising elements, if an element is a `Table`, join its cells row by row (e.g. `" | ".join(cell)` per row, rows separated by newline) instead of `""`.
- **Dependencies:** none.
- **Complexity:** S
- **Regression tests:** `scan_table.pdf` via `pdf2txt` yields `Invoice`, `ALPHA 7350`, `BRAVO 9120` in the output text.
- **Acceptance criteria:** all cell values from OCR-page tables appear in the `.txt` output.

### T-BV-09 — Include frontend and web dependencies in the installed package (BV-09)

- **Related bug IDs:** BV-09
- **Exact source files:** `pyproject.toml` (`packages = ["docdesk"]`, no package data, web deps not declared); `docdesk/static/index.html`
- **Exact functions/modules:** packaging config; `web.index`
- **Current behavior:** `pip install .` into a new venv lacks `fastapi` (ModuleNotFoundError) unless `requirements.lock` is present, and `static/index.html` is not package data so `GET /` raises `FileNotFoundError`. Running from source works, which is why tests pass.
- **Required behavior:** installed wheel works outside the source tree: `import docdesk.web` succeeds, `GET /` serves the frontend.
- **Implementation approach:** add package data (`static/index.html`) to `[tool.setuptools]`; add a `web` extra with `fastapi`, `uvicorn`, `python-multipart`; keep core deps minimal. Test by installing the built wheel into a clean venv outside the source tree and requesting `/`.
- **Dependencies:** none. Packaging fixes tested outside the source directory.
- **Complexity:** S
- **Regression tests:** CI installs the built wheel outside the source tree and requests `/` (status 200, `dir="rtl"` present).
- **Acceptance criteria:** `pip install .` in a clean venv (no `requirements.lock`) yields a working web app; `GET /` returns the HTML page.

---

## P2 — Quality improvements

Accuracy, performance, compatibility, and user experience.

### T-BV-11 — Convert OCR timeout to a clean OcrFailure (BV-11)

- **Related bug IDs:** BV-11; needed by T-BV-04 (blank-page detection)
- **Exact source files:** `docdesk/ocr.py` — `_words` (lines ~145–182, catches only `pytesseract.TesseractError`); `ocr_page` per-cell `image_to_string` (line ~928, no handler)
- **Exact functions/modules:** `_words(image, lang, psm, timeout)`; `ocr_page` cell re-read
- **Current behavior:** `_words` catches only `TesseractError`; a timeout raises uncaught `RuntimeError: Tesseract process timeout` and crashes with a traceback. The per-cell `image_to_string` call has no handler at all.
- **Required behavior:** timeout (and any unexpected Tesseract failure) becomes `OcrFailure` → clean exit 6, no traceback, no partial silent output.
- **Implementation approach:** in `_words`, also catch `subprocess.TimeoutExpired` / `RuntimeError` and raise `OcrFailure`. Wrap the per-cell `image_to_string` in `ocr_page` with the same conversion so a bad cell cannot crash the whole page.
- **Dependencies:** none (but feeds T-BV-04).
- **Complexity:** S
- **Regression tests:** mocked 0.05 s timeout on `scan_table.pdf` → exit 6, no traceback (as in BUG_VERIFICATION.md reproduction).
- **Acceptance criteria:** forced OCR timeout returns exit 6 with a clean message; no uncaught traceback.

### T-QA-01 — OCR regression-testing strategy for BV-10 (and all scan quality)

- **Related bug IDs:** BV-10 (cannot be trusted without measured before/after); BV-05 (detection)
- **Exact source files:** `tests/make_degraded.py`, `tests/measure_scans.py`, `tests/benchmark_ocr.py`, `tests/baseline_scans.json`, `tests/after_scans.json` (exist); new `tests/qa_baseline.json`
- **Exact functions/modules:** scan-measurement harness
- **Current behavior:** scan accuracy is measured only on synthetic degraded renders of five mock fixtures; no real-scan ground truth; no WER/CER; the sworn-translator fixture (78% Latin) scores ~60% recall, confirming BV-10 is worst on bilingual/French scans.
- **Required behavior:** every OCR/layout change is measured before/after on the full degraded fixture set plus real scans with transcripts; WER/CER/number metrics recorded; no claim of accuracy without measurement.
- **Implementation approach:**
  1. Extend `measure_scans.py` to also emit WER and CER (not just word hit/miss).
  2. Commit a fresh baseline (`tests/qa_baseline.json`) before touching OCR code.
  3. Require real-scan ground truth (20–30 scanned PDFs + `.txt` transcripts) before any production accuracy claim; use `benchmark_ocr.py`.
  4. Gate: no OCR change merges unless pooled recall/precision and number accuracy do not regress vs baseline on the degraded set.
- **Dependencies:** T-BV-10 fix depends on this to validate; T-BV-05 depends on this to know scan corruption is reported.
- **Complexity:** M
- **Regression tests:** `measure_scans.py` runs in one command and produces a table; baseline committed; CI compares new runs to baseline.
- **Acceptance criteria:** before/after numbers recorded for every OCR task; no accuracy claim appears in README or docs without a corresponding measurement.

### T-ARCH-01 — Extract a language-detection module (supports BV-10)

- **Related bug IDs:** BV-10 (model selection), BV-07
- **Exact source files:** NEW `docdesk/lang.py`; callers `ocr.py` (`_has_lang`, `ocr_page`), `cli.py` (`needs_ocr` usage)
- **Exact functions/modules:** `lang.page_language(text) -> str`; `lang.line_language(words) -> str`; `lang.model_for(page) -> str`
- **Current behavior:** language decisions are scattered: `needs_ocr` in `pdftext.py`, `_has_lang` in `ocr.py`, hardcoded `--lang ara` primary in `_merge_passes`.
- **Required behavior:** one testable module that decides the page/line language (ara, fra, eng, mixed) and selects the Tesseract model; used by OCR merge as the primary-model selector.
- **Implementation approach:** extract Arabic-ratio and script detection from `pdftext.py` into `lang.py`; expose `page_language` and `line_language`; `ocr_page` uses it to pick the primary pass; keep `--lang`/`--force-ocr` overrides.
- **Dependencies:** none; enables T-BV-10's model selection.
- **Complexity:** M
- **Regression tests:** unit tests for `page_language` on Arabic-only, French-only, English-only, bilingual text; `line_language` on mixed lines.
- **Acceptance criteria:** language detection is a single importable module with unit tests; OCR merge uses it to choose the primary model.

### T-PERF-01 — Performance and memory at 100 pages / 300 dpi

- **Related bug IDs:** none (production requirement)
- **Exact source files:** `docdesk/ocr.py` (`render`, `_words`), `docdesk/layout.py` (`_render`, `_base_render`, `_erase_opaque_text`), `docdesk/cli.py`
- **Current behavior:** scans take ~15 s/page on one CPU core; 3× render + erase in layout mode is memory-heavy; no benchmarks in CI.
- **Required behavior:** measured seconds per page and peak memory at 100 pages / 300 dpi; no unbounded growth; web worker timeout (180 + 45×pages) still adequate.
- **Implementation approach:** instrument `measure_scans.py` to record `sec_per_page` and peak RSS; run on a 100-page synthetic document; set a performance regression threshold (e.g., no more than 20% slower than baseline).
- **Dependencies:** T-QA-01 (measurement harness).
- **Complexity:** M
- **Regression tests:** performance test in CI that fails if sec_per_page exceeds threshold.
- **Acceptance criteria:** baseline sec_per_page and RSS recorded; no regression beyond threshold after changes.

---

## P3 — Future enhancements

Optional improvements that do not prevent a controlled production release.

### T-BV-08 — Resolve PyMuPDF licence obligations (BV-08)

- **Related bug IDs:** BV-08 (legal question)
- **Exact source files:** `pyproject.toml` (dependency `pymupdf>=2.0`), `requirements.lock` (`pymupdf==2.2`), `Dockerfile`
- **Current behavior:** PyMuPDF is offered under AGPL or an Artifex commercial licence. Obligations for selling/hosting are undetermined.
- **Required behavior:** legal determination before any sale/hosting; licence noted in a third-party licence file; either comply with AGPL (source offer) or purchase a commercial licence / switch to a permissive PDF library.
- **Implementation approach:** ask a lawyer or Artifex; record the decision in `THIRD_PARTY_LICENCES.md`; add licence scanning to CI.
- **Dependencies:** none (legal, not code). Must be settled before commercial release; not a blocker for a controlled pilot.
- **Complexity:** S (legal effort, not engineering)
- **Regression tests:** none; CI licence list.
- **Acceptance criteria:** written licence determination exists before any paying customer or public hosting.

### T-FONT-02 — Re-add font embedding correctly via fontTable.xml (post-BV-02)

- **Related bug IDs:** BV-02, BV-03
- **Exact source files:** `docdesk/docxbuild.py` — `embed_fonts`
- **Current behavior:** embedding removed in T-BV-02; text may reflow or overlap on machines without Noto Naskh Arabic.
- **Required behavior:** fonts embedded per ECMA-376 (`word/fonts/`, `fontTable.xml`, correct relationships and content types, obfuscated per Microsoft spec), respecting font licences.
- **Implementation approach:** re-implement `embed_fonts` using discovered fonts (T-BV-03), writing `word/fontTable.xml` and relationships with unique non-colliding IDs; validate against schema and in LibreOffice/Word.
- **Dependencies:** T-BV-02, T-BV-03.
- **Complexity:** M
- **Regression tests:** output opens in LibreOffice and Word; font parts present; schema valid.
- **Acceptance criteria:** embedded fonts survive `harden_rtl` + `split_mixed_runs`; document renders identically with and without the font installed.

### T-WEB-01 — Web app hardening (auth, rate limiting, per-user isolation, TLS)

- **Related bug IDs:** none
- **Exact source files:** `docdesk/web.py`
- **Current behavior:** jobs in memory (restart loses them); one shared token; no users, quotas, or rate limits; open mode warning only; retention 6 hours; error messages may leak paths.
- **Required behavior:** before hosting for others: rate limiting, per-user job isolation, error messages that do not leak paths/content, HTTPS termination guidance, restart-safe job store (optional).
- **Implementation approach:** add rate-limit middleware, per-token job namespaces, sanitised error messages, documentation that the web app must run behind TLS in production.
- **Dependencies:** none.
- **Complexity:** M
- **Regression tests:** rate-limit and 401 behaviour; job isolation between tokens.
- **Acceptance criteria:** web app safe to expose on a network only with NAHW_TOKEN and TLS (documented).
