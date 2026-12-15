# Nahw — Target Architecture Recommendations

**Phase 3 — Production Remediation Planning.** This document is a plan only. No application source code is modified here.

**References:** `Downloads/BUG_VERIFICATION.md` (findings BV-01..BV-12, SEC-01) and `Downloads/Nahw architecture overview and audit checklist.md` (Phase 1 overview).

**Audience:** a developer or coding agent who will implement the remediation. Each section names exact files, functions, and modules so nothing is left to guesswork.

---

## 1. Current coupling problems

The existing architecture works for digital Arabic PDFs, but several responsibilities are crammed into too few modules, which is why the confirmed bugs cluster in the same places.

| Responsibility | Where it lives today | Problem |
|---|---|---|
| PDF extraction (text layer + structure) | `cli.py` + `pdftext.py` + `ocr.py` (`_span_rejoin_words`, `_page_tables`) | split across three modules; `cli.py` re-implements page classification |
| OCR | `ocr.py` (`ocr_page`, `_words`) | OK in isolation, but `ocr_page` also builds paragraphs/tables |
| Language detection | inline `needs_ocr` in `pdftext.py`, plus `_has_lang` in `ocr.py` | no single, testable language-detection component |
| Arabic text reconstruction | `pdftext.py` (`rejoin_fragmented_text`, `clean_text`) + `ocr.py` | fragmented-letter rejoining lives in pdftext; OCR-side cleanup is ad hoc |
| Reading-order reconstruction | `ocr._order_row` + `layout._logical_mixed` | two independent implementations that must stay in sync (audit checklist item: "Both mixed-script implementations give the same order") |
| Layout reconstruction | `ocr._cluster_lines` / `_paragraphs` AND `layout._text_spans` / `_ocr_lines` | duplicated clustering/paragraph logic in two writers |
| DOCX generation | `docxbuild.build` + `layout.build_layout` + `drawing.py` | `layout` reaches into `ocr` internals; `ocr` and `layout` import each other (broken only by a lazy import) |
| Quality validation | `coverage.py` + `cli._report_and_check` | coverage imports from `layout`; the gate is switched off wholesale by one flag in `cli.py` (BV-05) |
| Web job management | `web.py` | in-memory jobs, shared token, no rate limits; tightly coupled to CLI subprocess |

**Root cause of coupling:** `ocr.py` is "more than OCR: it is also the layout-reconstruction engine for compatible mode," and `ocr.py` and `layout.py` import each other. `cli.py` depends on every module below it and orchestrates the whole pipeline, so a defect in one layer (e.g. OCR merge) silently breaks quality gates downstream (BV-05 masks BV-01).

## 2. Target architecture (no rewrite)

Preserve every component that already works. Refactor only where coupling causes defects. The target splits the pipeline into eight clearly bounded layers:

```
PDF input
  │
  ▼
[1] PDF extraction                 pdftext.py (+ cli._open)
  │  - text layer, spans, chars, tables (PyMuPDF)
  │  - needs_ocr decision
  │  - faint-watermark detection
  │
  ▼
[2] Language detection              NEW module: lang.py
  │  - page/line language (ara, fra, eng, mixed)
  │  - model availability (_has_lang wrapper)
  │
  ▼
[3] OCR                             ocr.py (rendering + Tesseract only)
  │  - two-pass merge (BV-10 fix)
  │  - timeout handling (BV-11 fix)
  │  - per-word confidence
  │
  ▼
[4] Arabic text reconstruction      pdftext.py (rejoin, normalise, punctuation)
  │  - fragmented-letter rejoining
  │  - digit-script unification
  │
  ▼
[5] Reading-order reconstruction    ocr.py (_order_row) + layout._logical_mixed
  │  - single canonical implementation shared by both writers
  │
  ▼
[6] Layout reconstruction           layout.py + ocr._cluster_lines (shared)
  │  - positioned text boxes, tables, background image
  │
  ▼
[7] DOCX generation                 docxbuild.py + drawing.py + harden_rtl.py
  │  - paragraphs, tables, DrawingML boxes, font embedding (BV-02/03)
  │
  ▼
[8] Quality validation              coverage.py + NEW validation module
  │  - per-page checks (BV-05 fix)
  │  - WER/CER/numbers/reading-order/table/coverage/visual/DOCX-validity
  │
  ▼
[9] Web job management              web.py (jobs, auth, retention)
```

**Key principle:** each layer exposes a small, typed interface and does not reach into another layer's internals. The CLI (`cli.py`) remains the orchestrator but should not contain page-level business logic such as "should this page be checked."

## 3. Components by action

### Remain unchanged (working, do not touch unless a bug targets them)

| Component | Why it stays | Notes |
|---|---|---|
| `pdftext.py` | Text-layer cleanup, fragmentation rejoining, punctuation are already correct and well-tested | Only additive changes (normalise_token is already used) |
| `drawing.py` | DrawingML text boxes and pictures; schema-ordered, no VML | No bugs reported |
| `harden_rtl.py` | Standalone OOXML post-processor; idempotent; used as subprocess | Keep; make failures visible (P1 task) |
| `coverage.py` measurement core | `measure`, `compare_number_groups`, `source_words`, `docx_words` | Keep; stop importing `layout` internals (decouple) |
| `clean.py` | DOCX normalisation subprocess; works | Keep |
| `cli.py` `_open`, `cmd_clean`, `cmd_docx2pdf`, `cmd_batch`, exit codes | Input validation and batch behaviour are sound | Keep; edit `cmd_pdf2docx` and `cmd_pdf2txt` only |

### Require targeted modifications (bug fixes, no redesign)

| Component | Bug(s) | Exact location | Required change |
|---|---|---|---|
| `docdesk/cli.py` | BV-01, BV-04, BV-05, BV-07 | `cmd_pdf2docx` compatible loop (lines ~303-339); `cmd_pdf2txt` (line ~428); `_report_and_check` (lines ~162-179) | Remove the `continue` that skips `elements.extend`; distinguish blank page from OCR failure; run coverage/number checks page-by-page even when OCR pages exist; serialise table rows in `pdf2txt` |
| `docdesk/ocr.py` | BV-10, BV-11 | `_merge_passes` (lines ~238-301); `_words` (lines ~145-182); `ocr_page` cell OCR (line ~928) | Each secondary word used once; page/line language as primary-model selector; catch `TimeoutExpired`/`RuntimeError` and convert to `OcrFailure` in both call sites |
| `docdesk/docxbuild.py` | BV-02, BV-03 | `embed_fonts` (lines ~175-305); `_FONT_FILES` (lines ~28-31) | Remove broken embedding for now (or re-implement per ECMA-376 `fontTable.xml`); discover fonts by layout (Debian/Ubuntu `/usr/share/fonts/truetype/noto/`) with fontconfig fallback |
| `docdesk/layout.py` | BV-04, BV-06 | `build_layout` OCR-failure branch (lines ~566-582); `_draw_background` (lines ~240-261) | Keep blank pages instead of aborting; place raster images/scan region in background even without vector drawings |

### Require refactoring (coupling removal)

| Component | What changes | Why |
|---|---|---|
| `docdesk/ocr.py` | Split OCR (rendering + Tesseract + merge) from layout reconstruction (`_cluster_lines`, `_paragraphs`, `_order_row` usage) | `ocr` and `layout` currently import each other; `_merge_passes` feeds both writers |
| `docdesk/layout.py` | Stop calling private `ocr` functions directly; use a shared public OCR-result type | Breaks the `layout` -> `ocr` import direction |
| `docdesk/cli.py` | Extract page classification ("needs OCR?", "blank page?") out of `cmd_pdf2docx` into thin functions | `cli.py` holds too much page-level logic; makes BV-04/BV-05 fixes testable in isolation |
| `docdesk/coverage.py` | Remove import of `layout` internals (`FAINT_OPACITY`, `_trace_opacity`, `_traces`) | One-way dependency: validation should not depend on the layout writer |
| `docdesk/web.py` | No structural refactor required for P0/P1; harden auth/retention later (P2/P3) | Works for local use; security gaps are deployment-level, not architectural |

### Missing infrastructure (to add)

| Missing piece | Where | Why |
|---|---|---|
| Language-detection module | NEW `docdesk/lang.py` | Single place for page/line language; feeds BV-10 model selection |
| Validation module | NEW `docdesk/validate.py` | WER/CER/number/reading-order/table/visual/DOCX-validity metrics; keeps `coverage.py` scoped to editable coverage |
| OCR regression harness | `tests/make_degraded.py`, `tests/measure_scans.py` (exist) + real-scan benchmark (`tests/benchmark_ocr.py` exists as harness) | BV-10 cannot be trusted without measured before/after on real scans |
| Font discovery | in `docxbuild.py` or `docdesk/lang.py`-adjacent utility | BV-03: find Noto fonts on Debian/Ubuntu/Arch |
| Packaging data | `pyproject.toml` `[tool.setuptools]` package-data + `web` extra | BV-09: `static/index_html` and FastAPI deps missing from wheel |
| Dockerfile source fix | `tool/Dockerfile` line 29 | BV-12: `README.md` copy target missing |

## 4. Are responsibilities too tightly coupled?

Yes, in three places that directly cause confirmed defects:

1. **OCR + layout reconstruction are fused in `ocr.py`.** `_merge_passes` (BV-10) is called by both `ocr_page` and `layout._ocr_lines`, so a corruption in the merge corrupts both output modes and there is no single place to add a per-page language guard. **Refactor:** make OCR return raw word records; let a separate layout layer cluster them.

2. **The quality gate is coupled to a single document-level flag.** `cli._report_and_check` switches off coverage and number checks for *every* page when *any* page is OCR (BV-05). This masks BV-01 (the dropped fallback page scores nothing because checks are off). **Refactor:** per-page checks; report which pages were checked.

3. **`cli.py` is the orchestrator and contains page-level business logic.** Blank-page vs OCR-failure distinction (BV-04), fallback-append (BV-01), and table serialisation (BV-07) are all buried in `cmd_pdf2docx`. **Refactor:** thin CLI; page-level decisions in small, unit-testable functions.

Nothing here requires a rewrite. The eight-layer split above can be reached by moving functions between existing files and adding two small modules (`lang.py`, `validate.py`).
