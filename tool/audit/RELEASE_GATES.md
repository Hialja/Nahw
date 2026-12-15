# Nahw — Production Release Gates

**Phase 3 — Production Remediation Planning.** This document is a plan only. No application source code is modified here.

**References:** `Downloads/BUG_VERIFICATION.md`, `tool/audit/FIX_ROADMAP.md`, `tool/audit/QUALITY_ASSURANCE_STRATEGY.md`, `tool/audit/ARCHITECTURE_RECOMMENDATIONS.md`.

**Core rule:** a release must never silently deliver an incomplete or corrupted document. If any gate fails, the release is blocked and the failure is recorded in `report.json` and reflected in a non-zero exit code.

---

## 1. Release tiers

| Tier | Audience | Purpose | Prerequisite |
|---|---|---|---|
| Controlled pilot | Limited, known customers under NDA; scanned output delivered as reviewed drafts only | Validate real-world accuracy, support load, and the review workflow | P0 + P1 tasks complete; pilot gates below |
| Wider commercial release | General paying customers; all document types including scans | Full commercial availability | Pilot gates + commercial gates below; BV-08 licence settled |

A controlled pilot is not a licence to skip silent-loss prevention: every P0 task must pass before the pilot.

---

## 2. Mandatory passing tests (all tiers)

The full test suite must pass with zero skipped non-environmental tests, run from a clean checkout outside the source tree:

1. `tests/test_production.py` — all tests (exit 0). The ONLYOFFICE round-trip and Noto-font tests may be skipped only if x2t/Noto are absent from the CI machine; that absence must be recorded, not silent.
2. `tests/test_webapp.py` — all web tests pass (exit 0).
3. `tests/measure_scans.py` — runs in one command and produces a before/after table; pooled word recall/precision and number accuracy must not regress vs the committed baseline (`tests/baseline_scans.json` / `tests/qa_baseline.json`).
4. Packaging test: build the wheel, install into a clean virtualenv outside the source tree, `import docdesk.web`, `GET /` returns 200 (T-BV-09).
5. Docker test: `docker build` succeeds from a clean staging copy of `tool/`; container converts a fixture to a valid DOCX (T-BV-12).
6. Font validity: with Noto fonts installed, every output opens in LibreOffice headless with exit 0 and non-zero page count (T-BV-02).
7. Schema validation: `word/document.xml` validates against the vendored `wml.xsd` (wps extension stripped) for layout and compatible outputs.

Any failure blocks the release. Exit codes are respected: 4 (coverage), 5 (numbers), 6 (OCR), 7 (post-processing) are release-blocking failures when they occur on release-candidate documents.

---

## 3. Minimum quality thresholds

Thresholds below are **release targets to be validated against the representative corpus** (`tool/audit/QUALITY_ASSURANCE_STRATEGY.md` section 4) before the pilot. They are not claims until measured.

### Digital documents (text layer present)

| Metric | Arabic-only | French-only | English-only | Arabic/French bilingual |
|---|---|---|---|---|
| Editable coverage | ≥ 98% | ≥ 98% | ≥ 98% | ≥ 95% |
| Number/date accuracy | 100% | 100% | 100% | 100% |
| WER | ≤ 2% | ≤ 2% | ≤ 2% | ≤ 5% |
| CER | ≤ 1% | ≤ 1% | ≤ 1% | ≤ 2% |
| Table structure | 100% cell match | 100% cell match | 100% cell match | 100% cell match |
| DOCX structural validity | valid, opens | valid, opens | valid, opens | valid, opens |

### Scanned documents (all tiers)

- All scanned output has `review_required = true`.
- Scanned output is never auto-delivered to a customer without human sign-off on numbers, tables, and stamps/signatures.
- WER on clean 300 dpi scans and number accuracy must be measured and recorded; no accuracy claim is made until the real-scan corpus (20–30 documents with transcripts) has been scored with `tests/benchmark_ocr.py`.
- WER/CER/number accuracy must not regress vs the committed degraded-scan baseline.

### Mixed documents (digital + scanned)

- Digital pages: ≥ 98% editable coverage, 100% number accuracy.
- OCR pages: reported individually as `not_applicable` for coverage/numbers (BV-05 fix); `review_required = true`.
- No page silently dropped (BV-01 fix); blank pages kept (BV-04 fix).

---

## 4. Security requirements (all tiers)

- Repository is private (SEC-01).
- No credentials, tokens, or client data in git history (`tool/sys`, `nahw.zip` inspected; secrets rotated).
- CI secret-scan blocks commits containing secrets.
- Web app: `NAHW_TOKEN` required when listening on any interface other than `127.0.0.1`; error messages do not leak paths or content; upload size/page limits enforced before spooling.
- Third-party licences recorded; PyMuPDF licence obligation resolved (BV-08) before commercial release.
- Output files do not embed user content in metadata that leaks paths.

---

## 5. Failure behavior

- **No silent success:** if coverage, number, post-processing, or OCR checks fail, the CLI exits non-zero (4/5/7/6) and writes `report.json`.
- **No partial-looking output:** when a conversion fails, no DOCX that appears finished is left on disk (blank-page rule: a wholly empty document fails exit 6 with no file).
- **Per-page reporting:** the report states which pages were checked, which were OCR (`not_applicable`), and which fell back to text layer.
- **Review required:** `review_required = true` whenever any page is OCR, any number is flagged, or any low-confidence word exists.
- **Post-processing:** a failed `harden_rtl` or `split_mixed_runs` exits 7 unless `--allow-postprocess-failure` is explicitly passed; the failure is always in `report.json`.

---

## 6. Human review requirements

Mandatory human sign-off before any customer delivery (pilot or commercial):

- Every scanned page: numbers, tables, and stamps/signatures/logos reviewed.
- Every bilingual/French scan: reviewed for duplicated or invented text (BV-10 risk).
- Every document with `review_required = true`: reviewer acknowledges the report.
- A sample (at least 10 documents or 10% of the batch, whichever is larger) opened in Word desktop/mobile and ONLYOFFICE to confirm rendering.

Human review is not optional for scanned content. Automatic metrics screen; humans approve.

---

## 7. Backup and retention requirements

- Every converted document and its `report.json` are stored with the job and retained per the configured retention (default 6 hours in the web app; configurable via `NAHW_KEEP_HOURS`).
- Deleted jobs remove both the DOCX and the report (web `DELETE` job already removes the folder).
- Orphaned job folders from crashed runs are cleaned by the web cleaner thread (every 10 minutes) using the same cutoff.
- For the pilot: keep a copy of every customer input, output, and report for at least 30 days for dispute investigation.
- No client document is used as a test fixture.

---

## 8. Deployment requirements

- Package installs cleanly via `pip install .` into a clean virtualenv (no `requirements.lock` required for core; `web` extra for the app).
- Docker image builds from a clean staging copy of `tool/` and runs `docdesk --help`.
- CLI entrypoint `docdesk` works; `python -m docdesk.cli` works from source.
- Web app runs behind TLS in production; `NAHW_TOKEN` set; not exposed open on a network.
- `TESSDATA_PREFIX` points to a folder containing `ara.traineddata` (and `eng` for bilingual); models are versioned/checksummed, not downloaded from `main` at runtime with no integrity check.
- Fonts (Noto Naskh Arabic) available or embedding explicitly off; no silent font omission.

---

## 9. Pilot vs commercial release criteria

| Gate | Controlled pilot | Wider commercial |
|---|---|---|
| P0 tasks complete | Yes | Yes |
| P1 tasks complete | Yes | Yes |
| Full test suite passes | Yes | Yes |
| Packaging + Docker tests pass | Yes | Yes |
| Font-validity test passes | Yes | Yes |
| Quality thresholds measured on corpus | Baseline recorded | Thresholds met and recorded |
| Real-scan corpus scored (20–30 docs) | Recommended | Required |
| BV-08 licence determination | Recommended | Required |
| Human review of all scanned output | Yes | Yes |
| 30-day input/output/report retention | Yes | Yes |

A release is authorised only when every applicable gate is checked off and recorded in a release note.
