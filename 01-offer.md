# Nahw — Offer (B2B first)

## Positioning

**Arabic:** نحو — تحويل ملفات PDF العربية إلى Word قابل للتعديل **بنفس تصميم
الملف الأصلي**: العناوين وألوانها، الخطوط الفاصلة، الإطار، توقيعات الأطراف،
واتجاه النص من اليمين إلى اليسار. وتنظيف ملفات Word التي يرسلها العملاء.

**English:** Nahw — Arabic PDF to editable Word **with the original design kept**:
headings, colours, rules, boxes, signature lines, right-to-left text. Plus cleanup
of the Word files clients send you.

Not a translation service and not a diacritization tool. It is the step before
both: getting the client's document into a file you can actually work in.

## The problem they already have

Every translator and legal office knows this: the client sends a PDF, and the
PDF refuses to become Word.

- Adobe and the free online converters return `الف صل` instead of `الفصل`, cut
  words in half, and lose the table.
- The converters that do read Arabic correctly still destroy the design: the
  coloured section headings, the frame around the title, the rules between
  clauses and the two signature blocks all become one flat wall of text.
- Copy-paste from the PDF gives a sentence in the wrong order, because the file
  stores each glyph separately.
- The result is retyping and reformatting. A 20-page contract becomes 3–4 hours
  of work the office cannot bill for.

Every conversion is checked for editable-word coverage and writes a
`report.json`; the default gate is 98%. All five Arabic fixtures keep
**100%** of source words editable in both modes. That measures
editability, not OCR accuracy, and all names, dates and amounts are reviewed by
a person before delivery. On a two-page legal contract, Nahw also keeps the
boxed title, the navy headings, all 17 rules and the signature lines — the
rendered Word file has the same page count, with the artwork kept as a background
image behind the editable text. On a court judgment, faint diagonal watermarks
stay faint in the background and Arabic lines with dates and amounts like
`(1000)` keep every character in its original place. A four-page case report
keeps its navy cover, red/green status pills, gold header bar and shaded rows.

## Who buys

**Primary (outbound):**
- Sworn translation offices (مكاتب الترجمة المحلّفة) — Arabic↔French/English
  legal and academic documents, every day
- Freelance sworn translators with a steady flow of court and civil-status files
- Small law offices and notaries
- Academic-service companies that already sell `تنسيق الرسائل` and
  `التدقيق اللغوي`

**Secondary (inbound only):**
- Researchers and authors who find us through referrals

**Not for:** students shopping for free tools, ghostwriting, plagiarism
rewriting, certified translation, or legal advice.

## Why they pay

- Retyping costs 3–4 hours per 20-page file. At their own billing rate that is
  the price of the job. Nahw turns it into 20 minutes of review.
- The output is a normal `.docx` they can edit in Word. Every heading and line of
  text is an editable box at its original position; the colour and the rules are
  still there. No new software to learn. `--mode compatible` is available when
  they want clean flowing paragraphs instead of the design.
- Files are processed on the office machine. Nothing is uploaded to a cloud
  service, which matters for court documents and personal data.
- Arabic punctuation and direction are fixed automatically — the small errors
  that make a delivered file look amateur.

## Offer A — Paid pilot (one-time)

- **10 pages free** as a sample, delivered as a DOCX they can open and judge.
- Up to 100 pages: **100 TND** (Tunisia) / **$99** (Gulf) / **$40** (Syria).
- 48h turnaround, one revision included.
- One page per file or one file per page — same price, no setup fee.

## Offer B — Monthly retainer (the one to aim for)

- **300 pages/month**, priority 24h, one revision per file.
- **250 TND** (Tunisia) / **$250** (Gulf) / **$120** (Syria).
- Unused pages do not roll over; extra pages at the per-page rate.
- Cancel anytime, no lock-in.

## Offer C — Per page, overflow

- **1.5 TND/page** (Tunisia) / **$1.50/page** (Gulf) / **$0.75/page** (Syria).
- 24–48h. For offices that want to test before committing.

## Offer D — Desk setup (only if they ask)

Some offices want to run it themselves. Then:

- Install on the office PC, batch folder, their Word template, one training
  session for one staff member.
- **$300–500** (Gulf) / **500–800 TND** (Tunisia) / **$200–300** (Syria).
- Optional support: $40/month (Gulf) / 50 TND (Tunisia).
- Do not lead with this. It is a bigger decision and it delays the first payment.

## Pricing logic

- Price the **file**, not the hour. A sworn translator bills per document; a
  per-page price maps onto how they already think.
- Tunisia at 1 TND/page is a deliberate floor: it is cheap enough to say yes on
  WhatsApp without a meeting, and the retainer is where the money is.
- Gulf at $1/page is still far below what an hour of a translator's time costs.
- Never discount the retainer to win a pilot. Give a free sample instead.

## Risk reversal

- Free 10-page sample before any payment.
- One revision included in every job.
- Refund if not delivered on time.
- No lock-in on the monthly plan.
- If the document is a scan we cannot read, say so before taking the job.

## Exclusions (say this upfront)

- No ghostwriting, no plagiarism rewriting, no legal advice.
- No certified or sworn translation. We produce the Word file; they translate.
- No handwritten documents.
- Embedded raster stamps/logos and handwritten scans are not reproduced. Vector
  seals, signature curves and rules are kept in the page background image; the
  text stays editable.
- Output is a **reviewed draft**. We fix the machine's mistakes before delivery,
  but we do not claim 100% accuracy on names, numbers, or case citations — the
  office checks those, as it would with any junior's work.

## Proof to send with the first message

One file: **`Nahw-Office-Pilot.pdf`** (already generated, 2 pages).

1. Page 1: what the service is, the price, the WhatsApp number.
2. Page 2: the same page as a broken conversion and as a Nahw conversion. This
   is the whole sales argument.

Regenerate it from `pilot.html` and `sample-before-after.html` after changing
any copy. WeasyPrint is installed in `tool/.venv`.

## 30-day targets

Base case (realistic):

- 3 paid pilots × 100 TND = 300 TND
- 1 retainer × 250 TND = 250 TND
- 1 Gulf pilot × $99 = ~300 TND
- **≈ 850 TND / $270**

Stretch:

- One Gulf retainer ($250/month) or one desk setup ($400)
- **≈ $700**

The pilot is not the business. The retainer is.

## Channels, in order

1. **Walk-in, Tunis.** Sworn translation offices are clustered around Avenue de
   la Liberté and rue d'Alger. Take the printed sample, ask for the owner, leave
   the one-pager. Highest conversion of anything on this list.
2. **WhatsApp**, using the numbers in `07-outreach-list.csv`. Send the sample
   PDF first, then one sentence.
3. **LinkedIn + Google Maps**: translation bureaus and academic-service
   companies in Dubai, Riyadh, Doha, Kuwait City.
4. **Facebook groups for translators** (not student groups). Answer conversion
   questions; do not pitch.
5. **Upwork/Fiverr** as a fallback: "Arabic PDF to Word", "Arabic document
   formatting". Slow to start, but it produces the first reviews.

## What changed from the earlier plan

The tashkeel (diacritization) offer is retired. A sworn translator does not buy
diacritics; they buy a file they can work in. The tool, the sample, and the
price now all point at conversion and cleanup.
