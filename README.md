# Nahw

Business workspace for **Nahw** — Arabic PDF→Word conversion and Word cleanup
for translation offices, sworn translators, law offices, and academic-service
companies.

Kept separate from the Tashkeel client app so the client repo stays clean.

## Test it in two commands

```bash
cd ~/Projects/Nahw/tool
./pdf2docx.sh ../Nahw-Office-Pilot.pdf
# open ../Nahw-Office-Pilot-nahw.docx, make your corrections, save
./docx2pdf.sh ../Nahw-Office-Pilot-nahw.docx
```

The first command analyses the PDF, converts it **keeping the original design**,
prints the text that came out, and renders a visual-check PDF so you can compare
it with the original side by side. The second converts the edited DOCX back to
PDF.

Quick checks:

```bash
./pdf2docx.sh /home/hialja/Downloads/mock_arabic_legal_contract.pdf
./pdf2docx.sh /tmp/opencode/fixtures/test_ar.pdf
```

A good result: the same page count, headings in the same place and colour, the
rules/box/signature lines still there, and full editable Arabic text. Expect a
hand-corrected word here and there (`أما`, `مبدأ`) — that is why the service
sells a reviewed draft. For clean flowing paragraphs instead of the design, add
`--mode compatible` to the `docdesk pdf2docx` command (`--mode text` remains as
an alias). The two writers are independent: `layout` uses modern DrawingML
text boxes, `compatible` uses ordinary Word paragraphs and tables.

## Files

| File | What it is |
|---|---|
| `01-offer.md` | Positioning, offers, pricing, 30-day targets |
| `02-client-message.md` | Message to the friend for testimonial, sample files, and an intro |
| `03-pilot-one-pager.md` | Copy source for the office one-pager |
| `pilot.html` | Print-ready A4 one-pager (open in browser → Print → Save as PDF) |
| `04-landing-page.md` | Arabic + English copy for `nahw.studio` |
| `sample-before-after.html` | Print-ready before/after proof — page 2 of the pilot PDF |
| `invoice.html` | Print-ready invoice template |
| `06-tracker.csv` | Live outreach tracker — the one you fill in daily |
| `07-outreach-list.csv` | 42 pre-researched targets with contacts (start here) |
| `08-outreach-scripts.md` | First messages, follow-ups, objection handling, daily routine |
| `tool/` | **`docdesk`** — the converter itself. See `tool/README.md` |
| `tool/pdf2docx.sh` | Step 1: PDF -> DOCX, with text preview and visual check |
| `tool/docx2pdf.sh` | Step 2: edited DOCX -> PDF |
| `tool/Dockerfile` | Pinned environment: Python, Tesseract, Noto Arabic font (PDF → DOCX) |
| `tool/tests/` | Regression tests for coverage, bad input, both render modes and schema validity |
| `.github/workflows/ci.yml` | Tests on Python 3.12–3.14 plus a Docker build |
| `Nahw-Office-Pilot.pdf` | **Ready to send** — 2 pages: the offer + the before/after proof. Regenerate with `tool/.venv/bin/python make-pilot.py`. |
| `make-pilot.py` | Rebuilds the pilot PDF from the two HTML pages; fails if a page overflows A4. |

## The tool

`tool/` contains `docdesk`, the Arabic-first converter that the service sells:

```bash
cd tool
.venv/bin/docdesk info client.pdf
.venv/bin/docdesk pdf2docx client.pdf -o client.docx
.venv/bin/docdesk clean client.docx -o client-final.docx
```

Every conversion writes a `report.json` with editable-word coverage, flagged
numbers and low-confidence OCR words. The default gate is 98%: below that the
command exits non-zero. All five Arabic fixtures pass in both `layout` and
`compatible` mode at 100% editable coverage, including the court judgment and
the case report that used to fail the gate. That measures editability, not OCR
accuracy; there is no validated real-scan accuracy figure yet. Full details,
install steps, and limits in `tool/README.md`.

## What changed in the research

Two findings reshaped the business:

1. **Tunisian "thesis correction offices" don't advertise online.** They work by
   word of mouth, so there is no list to scrape. Sworn translation offices *are*
   findable, answer WhatsApp, and sit in walkable clusters in Tunis. The list
   pivoted to them.
2. **Arabic PDFs cannot be converted by text extraction.** They store glyphs
   individually, so `pdf2docx` and the online converters return `الف صل`, drop
   tables, and reorder sentences. OCR at 300 dpi with the Arabic model fixes
   this. That is what the tool does, and it is the whole sales argument.

The earlier tashkeel (diacritization) positioning is retired: a sworn translator
does not buy diacritics, they buy a file they can work in.

## Next

1. ~~Regenerate the PDF~~ — done. `Nahw-Office-Pilot.pdf` is the current 2-page
   offer for translation offices. The old tashkeel PDF is gone; do not reuse any
   saved copy of it.
2. **Walk into three translation offices in Tunis** with the printed before/after.
   Highest conversion of anything in the plan.
3. Send the friend message (`02-client-message.md`) to **Nasar** — ask for two
   sample PDFs and an intro.
4. Register `nahw.studio` (optional; WhatsApp is enough to start).
5. Start the daily routine in `08-outreach-scripts.md` section I: 8 messages/day,
   A-priority first.
6. After the first 10 replies, rewrite the first message around whatever
   objection comes up most.

## Still blank (only you can fill these)

| Where | What |
|---|---|
| `invoice.html` | Your address, bank name + RIB, USDT (TRC20) wallet, Binance Pay ID, D17 number |
| `06-tracker.csv` | Nasar's office name (row 3) |

## Rules that don't change

- No ghostwriting, no plagiarism rewriting, no certified translation.
- Output is a reviewed draft, never a 100%-accuracy claim on names, numbers, or
  citations.
- Never quote a per-hour rate. Quote the file, then the retainer.
