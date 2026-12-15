# Nahw — Implementation Order

**Phase 3 — Production Remediation Planning.** This document is a plan only. No application source code is modified here.

**References:** `Downloads/BUG_VERIFICATION.md`, `tool/audit/FIX_ROADMAP.md` (task definitions T-*), `tool/audit/ARCHITECTURE_RECOMMENDATIONS.md`.

**The order below is mandatory.** It respects the documented dependencies:

- BV-03 must not be fixed before BV-02 is resolved (correcting the font path alone turns silent font omission into unopenable files).
- BV-05 affects the detection of other conversion failures (it switches off checks for the whole document when any page is OCR), so it must be in place before BV-01's loss can be verified.
- BV-10 requires a proper OCR regression-testing strategy before its fix is validated.
- Packaging fixes (BV-09, BV-12) must be tested outside the source directory.
- T-SEC-01 first, today, before any code work.

---

## Summary of the order

```
Phase A (security, today, no code):        T-SEC-01
Phase B (P0 blockers, in order):           T-BV-02 → T-BV-05 → T-BV-01 → T-BV-10
                                           (T-BV-10 validated with T-QA-01/T-ARCH-01)
Phase C (P1 production, with deps):        T-BV-04 → T-BV-06 → T-BV-12 → T-BV-09
                                           → T-BV-03 (after BV-02) → T-BV-07 → T-BV-11
Phase D (P2 quality):                      T-QA-01 → T-ARCH-01 → T-PERF-01
Phase E (P3 future / legal):               T-BV-08 → T-FONT-02 → T-WEB-01
```

---

## Phase A — Security (do today)

**T-SEC-01 — Make the repository private and rotate exposed secrets (SEC-01).**
- No dependency. Must complete before any code work.

## Phase B — P0 immediate blockers

**T-BV-02 — Remove broken font embedding (BV-02).**
- Dependency: none.
- Why first among code fixes: unopenable output is a blocker; BV-03 depends on this.

**T-BV-05 — Run quality checks page by page (BV-05).**
- Dependency: T-BV-01 is related but T-BV-05 should be implemented/verified alongside T-BV-01 so the fallback page's presence is actually checked.
- Why: BV-05 hides BV-01 and BV-10; without it, later fixes are unverifiable.

**T-BV-01 — Stop dropping the OCR-fallback page (BV-01).**
- Dependency: T-BV-05 (verification).
- Why: silent page loss is a blocker; now detectable because T-BV-05 keeps checks on.

**T-BV-10 — Stop duplicating/corrupting Latin text on scans (BV-10).**
- Dependencies: T-ARCH-01 (language detection for model selection) and T-QA-01 (regression harness to measure before/after). T-BV-05 so scan corruption is reported.
- Complexity L: do after the simpler P0 fixes are in place, but still P0 because it causes invented numbers.

**Also start (can run in parallel with Phase B):** T-QA-01 (commit the OCR regression baseline before touching OCR code) and T-ARCH-01 (language detection module needed by T-BV-10).

## Phase C — P1 production requirements

Order within Phase C respects dependencies and risk:

**T-BV-04 — Keep blank pages; fail only when the whole document is empty (BV-04).**
- Dependency: T-BV-11 (timeout must be `OcrFailure` so blank detection is reliable). Implement T-BV-11's `_words` change first, then T-BV-04's blank-page logic.
- Why: scanned files with blank pages cannot convert at all.

**T-BV-06 — Keep stamps/signatures/logos in layout mode (BV-06).**
- Dependency: none beyond existing render pipeline.
- Why: court/contract copies lose stamps with no warning.

**T-BV-12 — Make the Docker image buildable (BV-12).**
- Dependency: none. Test the build outside the source directory (clean staging copy of `tool/`).

**T-BV-09 — Include frontend and web deps in the installed package (BV-09).**
- Dependency: none. Test the wheel outside the source tree (clean venv).

**T-BV-03 — Fix font discovery for Debian/Ubuntu (BV-03).**
- Dependency: T-BV-02 must be resolved first (otherwise correcting the path turns silent omission into unopenable files).

**T-BV-07 — Serialise table rows in pdf2txt (BV-07).**
- Dependency: none.
- Why: amounts missing from text sent to translation/search.

**T-BV-11 — Convert OCR timeout to clean OcrFailure (BV-11).**
- Dependency: none (but feeds T-BV-04). Implement the `_words` + per-cell handler change early in Phase C.

## Phase D — P2 quality improvements

**T-QA-01 — OCR regression-testing strategy (BV-10 validation).**
- Should have its baseline committed before any OCR code change (start of Phase B); continue through Phase D as the measurement gate for every OCR/layout change.

**T-ARCH-01 — Extract language-detection module.**
- Feeds T-BV-10 model selection.

**T-PERF-01 — Performance/memory at 100 pages / 300 dpi.**
- Depends on T-QA-01 measurement harness.

## Phase E — P3 future enhancements / legal gate

**T-BV-08 — Resolve PyMuPDF licence obligations.**
- Legal determination before any sale/hosting. Not an engineering blocker for a controlled pilot, but required for commercial release.

**T-FONT-02 — Re-add font embedding correctly via fontTable.xml.**
- Depends on T-BV-02 and T-BV-03.

**T-WEB-01 — Web app hardening (rate limiting, per-user isolation, sanitised errors, TLS docs).**
- Required before exposing the web app on a network.

---

## The first five tasks to implement

These are the highest-leverage starting point. Dependencies and acceptance criteria for each:

### 1. T-SEC-01 — Repository private + secrets rotated (SEC-01)
- **Dependencies:** none. Do today, before any code.
- **Acceptance criteria:** repository is private; `tool/sys` and `nahw.zip` inspected for secrets; exposed secrets rotated; CI secret-scan added.
- **Expected result:** no public exposure of client data or credentials; safe to continue engineering work.

### 2. T-QA-01 — Commit the OCR regression baseline (supports BV-10)
- **Dependencies:** none (measurement harness already exists: `make_degraded.py`, `measure_scans.py`).
- **Acceptance criteria:** `tests/measure_scans.py` runs in one command and produces a pooled table; baseline committed as `tests/qa_baseline.json`; CI compares future runs to baseline.
- **Expected result:** a repeatable before/after measurement so no OCR change is made blind.

### 3. T-BV-02 — Remove broken font embedding (BV-02)
- **Dependencies:** none.
- **Acceptance criteria:** with Noto fonts installed, every compatible and layout output opens in LibreOffice (exit 0, non-zero page count); no `w:fontEmbed` in `settings.xml` unless `fontTable.xml` and correct relationships exist; regression test added.
- **Expected result:** outputs are no longer unopenable on affected machines; unblocks T-BV-03.

### 4. T-BV-05 — Run quality checks page by page (BV-05)
- **Dependencies:** T-BV-01 related but implement/verify together.
- **Acceptance criteria:** a mixed document (digital + OCR pages) with a deliberately removed digital word fails exit 4; digital pages still checked; OCR pages marked `not_applicable` individually; `review_required` true when any page is OCR.
- **Expected result:** silent loss (BV-01) and scan corruption (BV-10) can no longer be hidden by a blanket `not_applicable`.

### 5. T-BV-01 — Stop dropping the OCR-fallback page (BV-01)
- **Dependencies:** T-BV-05 (verification).
- **Acceptance criteria:** both modes keep the fallback page's words; fallback-only document yields a non-empty DOCX; fallback pages recorded in `report.json`; exit 0 only when all pages represented.
- **Expected result:** no silent page loss; the most damaging content-loss bug is closed.

---

## Expected result after the first five tasks

After completing T-SEC-01, T-QA-01, T-BV-02, T-BV-05, and T-BV-01:

- The repository is private and free of exposed secrets.
- Every OCR/layout change has a measured before/after (no blind tuning).
- Outputs open in office suites (font embedding no longer corrupts the package).
- Quality checks run per page and can no longer be switched off wholesale.
- No page is silently dropped in either conversion mode.
- The full existing test suite passes with no regressions.

At that point the codebase is safe to continue with the remaining P0 blocker (T-BV-10) and the P1 production tasks, in the order defined above.
