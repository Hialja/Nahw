# Nahw — Arabic PDF → editable Word conversion service

Nahw converts Arabic PDFs that break every off-the-shelf converter — legal
memoranda, court submissions, university theses, and translation-agency
deliverables — into editable `.docx` files. Arabic PDFs store each glyph
separately, so normal extraction returns `الف صل` instead of `الفصل`,
drops table cells, and reorders sentences. Nahw reads the page (text layer or
OCR) and rebuilds it as editable Word content.

## Current phase

The converter core (`docdesk`) lives under `tool/`. Around it we are adding
the service layers:

| Part | What it is | Where |
|------|-----------|-------|
| Converter core | `docdesk` CLI: PDF → editable DOCX, two modes, coverage gate | `tool/docdesk/` |
| Web front-end | Upload a PDF, get an editable DOCX + review report (FastAPI) | `tool/docdesk/web.py`, `tool/docdesk/static/` |
| Shell wrappers | `pdf2docx.sh` / `docx2pdf.sh` for one-off CLI conversions | project root |
| Customers & outreach | Translation offices, sworn translators, notaries; WhatsApp scripts | `customers.csv`, `whatsapp-scripts.md` |
| RTL hardener | Fixes RTL rendering in Word / Google Docs / LibreOffice | `tool/docdesk/harden_rtl.py` |
| Scan/degradation tests | Fixtures and scripts for scanned/degraded pages | `tool/tests/degraded/`, `tool/tests/make_degraded.py` |

## What it does

`docdesk` converts Arabic PDFs into editable `.docx` files.

Two independent output modes:

| Mode | What it produces |
|------|------------------|
| `layout` (default) | Every line at its original coordinates as an editable DrawingML text box; rules, frames and colours redrawn as a background image. Original design kept, images preserved, bold/italic kept. |
| `compatible` (`--mode text`) | Clean flowing RTL paragraphs and real Word tables using ordinary styles. No floating boxes. Use when the client wants to reflow into their own template. |

Shared by both modes: the same text extraction/OCR, the same coverage gate, and
the same `report.json` review output.

### Text-layer problems handled

- **Fragmented Arabic text layers** (each glyph stored separately, e.g. `ف ص ل`)
  are rejoined into whole words (`فصل`) instead of being sent to OCR.
- **Broken font encodings** (wrong/missing ToUnicode CMap, garbled code points)
  are detected and the page is OCR'd from its visual rendering instead.
- Bold/italic are preserved from font names (`Bd`, `Bold`, `italic`, …), and
  inline images are kept in the page background.

## Commands

### Shell wrappers (run from the project root)

```
./pdf2docx.sh FILE.pdf [OUT.docx]    # Step 1: PDF -> editable DOCX + report.json
./docx2pdf.sh FILE.docx [OUT.pdf]    # Step 2: edited DOCX -> PDF round-trip
```

These delegate to `tool/pdf2docx.sh` and `tool/docx2pdf.sh`.

### Web app (run from `tool/`)

```
python -m docdesk.web                      # http://127.0.0.1:8000
NAHW_TOKEN=some-code python -m docdesk.web --host 0.0.0.0 --port 8000
```

Upload a PDF, pick `layout` or `compatible`, download the editable DOCX and the
review report. Jobs are deleted after `NAHW_KEEP_HOURS` (default 6).

### Direct CLI (run from `tool/`)

```
docdesk info file.pdf          # which pages need OCR
docdesk pdf2docx file.pdf      # editable RTL DOCX, original design kept (layout)
docdesk pdf2docx file.pdf --mode compatible   # flowing paragraphs + real tables
docdesk pdf2txt file.pdf       # clean UTF-8 text (for translation / CAT tools)
docdesk clean file.docx        # RTL, complex-script font, punctuation, table direction fix
docdesk docx2pdf file.docx     # rendered PDF round-trip (ONLYOFFICE)
docdesk batch ./incoming       # one JSON line per file
```

Every conversion writes a `report.json` with editable-word coverage, flagged
low-confidence OCR words, and every number in the document. The default gate is
**98%** — below it the command exits non-zero.

## Install

Requires Python 3.12+, Tesseract 5 with the Arabic model, and ONLYOFFICE
Desktop Editors for DOCX → PDF.

```bash
cd tool
python3 -m venv .venv
.venv/bin/pip install -r requirements.lock
./download-tessdata.sh   # fetches ara + eng models into tool/tessdata/
```

Web app needs FastAPI + uvicorn (in `requirements.lock`).

Or use Docker, which pins Python, Tesseract and the Noto Arabic font:

```bash
docker build -t nahw-docdesk tool
docker run --rm -v "$PWD:/work" -w /work nahw-docdesk pdf2docx file.pdf
```

## Validation metrics

All numbers below were measured against the current tree and the test suite was
re-run from scratch.

### Test suite

| Metric | Result |
|--------|--------|
| Total tests | 60 |
| Passed | 60 |
| Failed | 0 |
| Skipped | 0 |
| Test runner | `python -m unittest discover -s tests -v` |
| Python versions CI | 3.12, 3.13, 3.14 |
| Tesseract | 5.5.5 |
| Bundled OCR models | `ara`, `eng` (in `tool/tessdata/`) |

### Editable-word coverage gate (default 98%)

All five Arabic fixtures pass at **100.0%** in both modes:

| Fixture | `layout` | `compatible` |
|---------|----------|--------------|
| mock_arabic_court_judgment.pdf | 100.0% | 100.0% |
| mock_arabic_legal_case_report.pdf | 100.0% | 100.0% |
| mock_arabic_legal_contract.pdf | 100.0% | 100.0% |
| mock_arabic_legal_notice.pdf | 100.0% | 100.0% |
| mock_sworn_translator_file.pdf | 100.0% | 100.0% |

Coverage measures editability (are the source words present as editable Word
tokens), not visual similarity. Number groups are compared as whole units, so a
reversed `18642/2026` fails the runtime number check even if unordered word
coverage is 100%.

### Markup & schema

| Check | Result |
|-------|--------|
| Layout output: DrawingML anchors present | yes |
| Layout output: VML (`w:pict`/`v:shape`) | none |
| Layout output: DrawingML `wsp` shapes | present |
| Compatible output: drawings / VML / floating boxes | none |
| Compatible output: ordinary `w:p` paragraphs | present |
| ECMA-376 WML schema validation (vendored XSD) | passes |
| Arabic runs declare `w:cs` complex-script font | yes |
| No Arabic presentation forms (`U+FB50–FEFF`) in output | yes |

### Bad-input handling (all exit non-zero with a clean message)

| Input | Result |
|-------|--------|
| Truncated PDF | rejected (exit 2) |
| Encrypted PDF without password | rejected (exit 3) |
| Damaged / repaired PDF | rejected unless `--allow-repaired` |
| 0-page PDF | rejected |
| Oversized PDF (>200 MB or >500 pages by default) | rejected |
| Scan page with no OCR words | rejected instead of empty DOCX (exit 6) |

### OCR / scanned path

| Check | Result |
|-------|--------|
| Two-pass merge (`ara` + `ara+eng`) | active |
| Arabic digits unified to Western script | yes |
| Low-confidence words (<30%) highlighted yellow in DOCX | yes |
| Every digit token listed in `report.json` | yes |
| Review required flag on OCR pages | yes |
| Scanned pages report `coverage: not_applicable` | yes |

### Round-trip

| Check | Result |
|-------|--------|
| ONLYOFFICE `x2t` discovery (env + standard paths) | yes |
| DOCX → PDF round-trip produces valid PDF | yes |
| Arabic renders in round-trip PDF | yes |

## Customers & outreach

`customers.csv` holds translation offices, sworn translators and notaries
(Sousse region, Tunisia) with phone/WhatsApp and channel fields. `whatsapp-scripts.md`
has the outreach scripts — Arabic first, French immediately after, under four
lines on WhatsApp, always paired with a before/after example, never the pilot PDF
alone.

## Contributing

The converter is the stable part (`tool/`). The web front-end, customer list and
outreach scripts are the active service layers. Run `python -m unittest discover -s
tests -v` from `tool/` before pushing; all 60 tests must pass.
