# Nahw — T-BV-10 Implementation Plan: OCR Merge Duplication & Corruption

**Phase 3 — Production Remediation Planning.** This document is a plan only. No application source code or existing tests are modified here.

**References:** `Downloads/BUG_VERIFICATION.md` (BV-10), `tool/audit/FIX_ROADMAP.md` (T-BV-10), `tool/audit/ARCHITECTURE_RECOMMENDATIONS.md`, `tool/audit/QUALITY_ASSURANCE_STRATEGY.md`, `tool/tests/baseline_scans.json` (committed baseline `baseline-tq01`).

**Status:** Awaiting review. Do not begin implementation until this plan is reviewed and approved.

---

## 1. Root cause analysis

### Symptom (BV-10, confirmed)
On mostly-Latin scans (French, sworn-translator files), OCR output duplicates whole lines and invents numbers not in the source:
- French: 30 source words → 43 output words; `Le`, `de`, `la` disappear; numbers `18`, `171871` invented.
- Sworn-translator file (78% Latin): word recall ~60%, precision ~60%; 46 wrong numbers on clean300, most invented.

### Location
`tool/docdesk/ocr.py`:
- `_words(image, lang, psm, timeout)` (lines ~145–182): single Tesseract pass.
- `ocr_page` (lines ~854–963): runs `ara`, then `_merge_passes(words, _words(image, "ara+eng", ...))`.
- `layout._ocr_lines` (lines ~462–521): calls the same `_merge_passes`.
- `_merge_passes(primary, secondary)` (lines ~238–301): the defect.

### Root causes

**R1 — Secondary words assigned to multiple groups (duplication).**
Each secondary word is initially assigned to the *nearest* primary word by center distance. But the row-extension loop then re-scans *all* secondary words and pulls any nearby "credible Latin" word into the current group (`if s in ws: continue` only checks membership in the *current* group, not whether `s` was already assigned to a *different* group). A secondary word claimed by group A can be re-claimed by group B's row extension → emitted in both groups' replaced text → duplicated lines.

**R2 — Over-greedy row extension (duplication + misalignment).**
`while grown` extends `lo, hi` along the row with `gap <= h * 1.5`, pulling secondary words far beyond the original group, including words belonging to an adjacent line/column. This merges separate logical runs and repeats words.

**R3 — Deliberate drop of secondary-only words (disappearance).**
The docstring states tokens only `secondary` saw are "deliberately dropped" because `ara+eng` invents short Latin words on Arabic text. This also drops legitimate Latin/French words that `ara` never saw, and drops French stopwords (`le`, `de`, `la`) via `_credible_latin` (rejects `<2` letters, stopwords, `<3` letters without digit/uppercase). Symptom: `Le`, `de`, `la` disappear.

**R4 — Primary-word suppression (misalignment + corruption).**
If the primary (ara) token has `>1` Arabic letter, the whole group is skipped — even correct Latin tokens `secondary` recovered near it are dropped. If primary is a pure number, it only yields when secondary found a "real word" ≥3 alpha; otherwise the (possibly corrupt) ara number reading survives.

**R5 — Fragile nearest-center alignment (misalignment).**
Assignment by `abs(px - sx) + abs(py - sy)` ignores line membership and reading direction. A Latin word between two Arabic words can latch to the wrong Arabic token; the ara model's blob (parentheses/digits as one token) shifts centers.

**R6 — Invented/corrupted numbers.**
- `_credible_latin` returns `True` if any digit or uppercase is present, so a hallucinated numeric-looking secondary token can displace a primary number.
- `ara` hallucinates Latin/digits; `ara+eng` mangles Arabic; the merge picks the wrong source per token with no cross-check. Result: `101٠` mixed-script tokens, `171871`, `2027311`-style invented numbers.

### Is language detection alone sufficient?
**No.** Choosing `ara` vs `fra+eng` primary per page/line (T-ARCH-01) prevents `ara` from dominating French pages, but it does *not* fix R1/R2 (duplication), R3 (drops), R4 (suppression), or R5 (misalignment), which operate on single-language pages too. Language detection is *necessary but not sufficient*; the merge algorithm itself must assign each secondary word at most once and stop over-extending.

### What must be preserved
The merge helps Arabic pages (baseline shows recall/precision ~86–96% on court judgment/case report/contract/notice). Any fix must not regress Arabic-only fixtures; the fix is most critical for French/bilingual pages where `ara` primary is wrong.

---

## 2. Proposed architecture

Introduce per-page/line language awareness (T-ARCH-01, prerequisite) and rewrite `_merge_passes` so every secondary word is consumed **at most once**.

### Language selection (feeds the merge)
- Tesseract primary model chosen by page/line language: `ara` for Arabic-dominant, `ara+fra`/`fra+eng` for Latin-dominant, `ara+eng` only when English present and Arabic present.
- Per-line classification via existing `_rtl()`-style script ratio, extended to distinguish Arabic vs Latin dominance per line.

### Merge rewrite — `_merge_passes_v2(primary, secondary, lang_hint)`
1. **Consume-once:** maintain a global `used: set[int]` of secondary word indices. Once a secondary word is placed, it cannot be claimed by another group or by row extension.
2. **One group per secondary word:** assign each secondary word to the nearest *compatible* primary word (same line band, script-compatible), respecting `used`.
3. **No over-extension:** remove the `while grown` re-scan of all secondary words; a group only keeps the secondary words assigned to it in step 2.
4. **Primary suppression relaxed:** an Arabic primary token does not blanket-reject nearby credible Latin secondary words; instead each secondary word is evaluated on its own credibility and placed in its own run if no compatible primary exists.
5. **Number handling:** a primary numeric token yields to a secondary numeric token only when the secondary read is credible (digits only, plausible length); never to a hallucinated alphabetic token.
6. **Fallback placement:** credible secondary-only words that fall in inter-line gaps may be emitted as their own tokens (positioned), so legitimate Latin/French words `ara` missed are not silently dropped — but only when not duplicating an already-placed word.

### Where it lives
`tool/docdesk/ocr.py`: `_merge_passes` replaced (or a new `_merge_passes_v2` with the old kept for a transition flag). Callers `ocr_page` and `layout._ocr_lines` pass the resolved language hint.

### Dependencies
- T-ARCH-01 (language-detection module `tool/docdesk/lang.py`, or at least a `page_language`/`line_language` helper) must exist before the merge uses language hints. The merge can initially default to the current `ara`-primary behavior when language is unknown (safe fallback, no regression risk).
- T-QA-01 baseline (`baseline_scans.json`, committed) is the before/after reference.

---

## 3. Exact files and functions affected

| File | Function/lines | Change |
|---|---|---|
| `tool/docdesk/ocr.py` | `_merge_passes` (~238–301) | Rewrite to consume-once, no over-extension, credible-number handling, per-language primary. |
| `tool/docdesk/ocr.py` | `ocr_page` (~854–963) | Pass resolved language hint into merge; keep dual-pass structure. |
| `tool/docdesk/layout.py` | `_ocr_lines` (~462–521) | Pass resolved language hint into merge. |
| `tool/docdesk/ocr.py` | `_words` (~145–182) | No change (single pass stays). |
| `tool/docdesk/lang.py` (NEW) | `page_language`, `line_language`, `script_ratio` | Language detection for T-ARCH-01; used by merge to pick primary model. |

No changes to `cli.py`, `coverage.py`, `docxbuild.py`, or existing tests.

---

## 4. Regression tests (to be added, not yet written)

All in `tool/tests/test_production.py`, following existing conventions:

1. **`test_merge_consumes_secondary_once`**: construct synthetic `primary`/`secondary` word dicts where one secondary word is near two primary words; assert the merged output contains that secondary text exactly once (covers R1).
2. **`test_merge_no_row_over_extension`**: secondary words beyond a logical gap must not be pulled into a neighboring group (covers R2).
3. **`test_merge_keeps_secondary_only_latin_words`**: a French line where `ara` returns junk and `ara+eng` returns real words — those words must appear in output (covers R3).
4. **`test_merge_french_stopwords_not_dropped_when_latin_primary`**: with Latin-dominant language hint, `le`/`de`/`la` are kept (covers R3 `_credible_latin` over-rejection).
5. **`test_merge_number_not_displaced_by_alphabetic`**: primary number token not replaced by a secondary alphabetic hallucination (covers R6).
6. **`test_ocr_page_french_scan_no_duplication`**: end-to-end on a rendered French scan; assert no line appears more than once and no invented numbers (covers BV-10 symptom).
7. **Baseline regression**: `tests/measure_scans.py` run on all 5 fixtures × 3 levels; assert Arabic fixtures' recall/precision/number accuracy do not regress vs `baseline_scans.json`; assert sworn-translator recall/precision improve and wrong/invented numbers decrease.

---

## 5. Before/after metrics (from committed baseline `baseline-tq01`)

**Pooled baseline (layout mode):**

| Level | Recall | Precision | Numbers correct/total | Wrong (flagged) | Low-conf |
|---|---|---|---|---|---|
| clean300 | 82.2% | 77.2% | 71/94 | 56 (56) | 71 |
| scan200 | 77.7% | 73.5% | 70/94 | 63 (63) | 100 |
| scan150_bad | 72.9% | 72.2% | 62/94 | 47 (47) | 94 |

**Per-fixture baseline (sworn-translator file — the BV-10 worst case):**
- clean300: recall 121/202 (60%), wrong 46 (46 flagged), 3 mixed-digit
- scan200: recall 117/202 (58%), wrong 44
- scan150_bad: recall 81/202 (40%), wrong 36

**Acceptance metrics (after fix):**
- Sworn-translator file: word recall/precision strictly improve vs baseline; wrong/invented numbers strictly decrease; mixed-digit tokens remain 0.
- Arabic-only fixtures (court judgment, case report, contract, notice): recall/precision/number accuracy must not regress vs baseline (the merge currently helps these).
- All fixtures: zero lines duplicated; zero output numbers absent from source and OCR transcript.

No accuracy claim is made until measured against the baseline; the plan explicitly forbids tuning against a single file (per roadmap rule).

---

## 6. Performance considerations

- `_merge_passes` currently runs a second Tesseract pass (`ara+eng`) plus an O(P×S) nearest-neighbor loop. The consume-once rewrite adds a `used` set and removes the `while grown` re-scan — expected to be *faster*, not slower, because row extension no longer rescans all secondary words repeatedly.
- Language detection (script ratios) is O(text length), negligible vs Tesseract.
- No change to render DPI (300), timeout (180s), or per-cell OCR. Benchmark via `measure_scans.py` `sec_per_page` must not regress >10%.

---

## 7. Risks and fallback behavior

| Risk | Mitigation |
|---|---|
| French/Latin regression on Arabic pages | Language-default: when page/line language is unknown or Arabic-dominant, keep existing `ara`-primary behavior; only switch primary when Latin/French dominance is detected. |
| Legitimate secondary-only words dropped | Fallback placement of credible unassigned secondary words in inter-line gaps; measured against baseline to confirm net gain. |
| Invented numbers persist | Credible-number rule: numeric secondary displaces numeric primary only; alphabetic secondary never displaces numeric primary. Numbers flagged for review regardless (`numbers_ocr`). |
| `ara+eng` model missing | `_has_lang("eng")` guard already present; merge degrades to `ara`-only (current behavior) — no crash. |
| Tests pass but real scans still bad | Baseline is synthetic damage; real-scan benchmark (`tests/benchmark_ocr.py` + 20–30 real scans with transcripts, T-ARCH-01/P2) required before any production accuracy claim. |

**Fallback if merge rewrite underperforms:** revert to the existing `_merge_passes` guarded by language (use `ara` primary for Arabic pages, `ara+eng`/`fra+eng` primary for Latin pages, no cross-pass merging on Latin-dominant pages), which eliminates R1/R2 duplication at the cost of some secondary-only recovery. Ship that and measure; do not ship a regression.

---

## 8. Acceptance criteria (gate for T-BV-10)

- All 66 existing tests pass (no regression).
- New merge unit tests pass.
- `tests/measure_scans.py` on all 5 fixtures × 3 levels: Arabic fixtures' recall/precision/number accuracy ≥ baseline; sworn-translator wrong/invented numbers < baseline; zero duplicated lines on French/bilingual/Arabic fixtures.
- No new dependency introduced beyond optional `langdetect` (if used); script-ratio detection is zero-dependency.
- `sec_per_page` within 10% of baseline.

---

## 9. Suggested implementation order (within T-BV-10)

1. Add `tool/docdesk/lang.py` with `page_language`/`line_language`/`script_ratio` (T-ARCH-01 core). Unit-test it.
2. Rewrite `_merge_passes` to consume-once + credible-number handling, parameterized by language hint.
3. Wire language hint from `ocr_page` and `layout._ocr_lines`.
4. Add regression unit tests (items 1–5 above).
5. Run `tests/measure_scans.py` before/after; compare to `baseline_scans.json`.
6. Add end-to-end French-scan duplication test (item 6).
7. Swear-translator-focused before/after report; decide whether to ship full rewrite or the language-guarded fallback.
