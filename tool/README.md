# docdesk

Arabic-first PDF → Word conversion and Word cleanup.

Built for the documents that break every off-the-shelf converter: Arabic legal
memoranda, court submissions, university theses, and translation agency
deliverables. Those PDFs store each glyph separately, so normal extraction
returns `الف صل` instead of `الفصل`, drops table cells, and reorders sentences.

`docdesk` has two independent output modes. **`layout`** (the default) puts
every line back at its original coordinates as an editable DrawingML text box
and redraws the PDF's rules, frames and colours, so the Word file keeps the
design of the original. **`compatible`** rebuilds clean flowing RTL paragraphs
and tables with ordinary Word styles, no floating boxes and no absolute
positioning, useful when the client wants to reformat the document in their own
template. `--mode text` is kept as an alias for `compatible`.

Both modes share the same text extraction/OCR and the same coverage gate, but
they do not share a renderer: changing one cannot silently alter the other. For
pages with a broken text layer, both read the page visually with OCR.

## What it does

| Command | Job |
|---|---|
| `docdesk info file.pdf` | Reports which pages have a broken text layer and need OCR |
| `docdesk pdf2docx file.pdf` | Editable RTL DOCX, original design kept (default `layout`) |
| `docdesk pdf2docx file.pdf --mode compatible` | Clean flowing paragraphs and real tables instead (`--mode text` also works) |
| `docdesk pdf2txt file.pdf` | Clean UTF-8 text (for translation, search, or a CAT tool) |
| `docdesk clean file.docx` | Fixes an existing Word file: RTL, complex-script font, punctuation, table direction |
| `docdesk docx2pdf file.docx` | Renders a Word file to PDF (round-trip and preview checks) |

## Accuracy and review

Every conversion now writes a `report.json` next to the DOCX. It contains the
editable-word coverage measured against the PDF text layer, every low-confidence
OCR word, and every number in the document. The default gate is **98%**: below
that the command exits non-zero. Use `--min-coverage 0` to disable the gate or
`--allow-low-coverage` to turn it into a warning. Scanned pages have no source
text layer, so their coverage is reported as `not_applicable` and the OCR words
are highlighted in yellow instead.

On all five Arabic fixtures (court judgment, case report, contract, notice,
sworn translator file), the gate now scores **100%** in both `layout` and
`compatible` mode. The regression suite converts all five in both modes and
fails if any drops below 98%. That measures editability, not visual similarity;
a rendered PDF can look perfect while its words are baked into a background
image.
Comparison splits Arabic/Latin/digit runs before scoring, so a PDF word like
`نوفمبر24` or `salahالحريف` is correctly matched against separate editable
boxes. Watermark marks are read in reversed visual order too, so a faint
`نموذج تجريبي` stored backwards is not counted as lost text.

There is **no validated real-scan accuracy figure yet**. A single-page mock
benchmark was previously quoted here and has been removed. Before making an
accuracy claim, build 20–30 real scans with ground truth and measure recall,
precision and number accuracy on that set. Until then every delivery is a
reviewed draft, and names, dates and amounts must be checked by a person.

The harness is ready; only the corpus is missing. Put each scanned PDF next to a
same-stem UTF-8 `.txt` transcript (or in a separate `--truth` folder) and run:

```bash
python tests/benchmark_ocr.py --scans ./real-scans --truth ./real-scans/truth \
    --out ocr-benchmark.json
```

It prints and saves per-file word recall/precision, number accuracy, and missing
numbers, and warns until at least 20 real files have been scored. OCR failures
are scored as zero, counts are pooled before percentages are computed, and files
with no numbers are excluded from number accuracy. Do not tune preprocessing or
the second OCR pass until that report exists.

## Install

Requires Python 3.12+, Tesseract 5 with the Arabic model, and ONLYOFFICE Desktop
Editors for DOCX → PDF.

```bash
cd tool
python3 -m venv .venv
.venv/bin/pip install -r requirements.lock
./download-tessdata.sh        # fetches ara + eng models; not committed to git
```

Or use Docker, which pins the whole environment including the Arabic font:

```bash
docker build -t nahw-docdesk tool
docker run --rm -v "$PWD:/work" -w /work nahw-docdesk pdf2docx file.pdf
```

From the workspace root, `tool/.venv/bin/python make-pilot.py` rebuilds
`Nahw-Office-Pilot.pdf` from the two HTML pages.

## Use

Two separate commands, so you can edit the Word file between them:

```bash
./pdf2docx.sh client.pdf       # -> client-nahw.docx + client-nahw-check.pdf
# open client-nahw.docx, make your corrections, save
./docx2pdf.sh client-nahw.docx # -> client-nahw.pdf
```

The first script analyses the PDF, converts it, prints the extracted text and
renders a visual-check PDF. It also writes `client-nahw.report.json`; read that
before delivery. The second converts the DOCX you edited back to PDF.

Both commands fail loudly on a truncated, encrypted, empty or oversized PDF.
`--password`, `--max-pages`, `--max-mb`, `--timeout` and `--allow-repaired`
control those limits. Tesseract and ONLYOFFICE calls have a hard timeout, and
a scanned page with no OCR words is rejected instead of yielding an empty DOCX.
Non-Docker installs look for `ara.traineddata` in `TESSDATA_PREFIX`, the usual
system folders and the project folder; if it is missing, the command stops with
one clean error before touching Tesseract.

The raw CLI commands are available too:

```bash
.venv/bin/docdesk info client.pdf
.venv/bin/docdesk pdf2docx client.pdf -o client.docx                    # keeps the design
.venv/bin/docdesk pdf2docx client.pdf --mode compatible -o flowing.docx # clean paragraphs
.venv/bin/docdesk pdf2docx client.pdf --force-ocr -o scan.docx    # scanned PDF
.venv/bin/docdesk clean client-draft.docx -o client-final.docx
.venv/bin/docdesk docx2pdf client.docx -o client.pdf              # DOCX -> PDF
.venv/bin/docdesk batch ./incoming --out-dir ./out               # one line per file
```

`docx2pdf` uses ONLYOFFICE's headless `x2t` converter. It is found at the usual
Desktop Editors / Document Server paths, on `PATH`, or at `X2T_BIN`. The tool
makes a private copy with an absolute-path config, so it works while the editor
is open and never touches system files. Open a document once in ONLYOFFICE if
`AllFonts.js` is missing; that file is the font catalogue x2t needs for Arabic.
The container image only performs PDF → DOCX; DOCX → PDF is a host-side
ONLYOFFICE step.

Every command prints a JSON summary (page count, OCR pages, text-box/shape or
paragraph/table counts) so batches can be logged. `batch` prints one JSON line
per file, continues after a failure, and exits non-zero if any file failed.

## How it works

### Layout mode (default)

1. **Read the geometry.** PyMuPDF gives every span its box, font size, weight and
   colour; every vector line and rectangle gives its coordinates and stroke.
2. **Bake the artwork once.** All fills, rules, coloured banners, shaded rows,
   seals and signature curves are redrawn into one page image, keeping each
   shape's own fill/stroke opacity. Word cannot reliably layer many small shapes
   and PNGs without one painting white over another, so a single background
   keeps every colour and layer intact. Faint diagonal watermarks
   (`نموذج تجريبي`, `COPIE`) are composited into that same background instead
   of becoming solid text, and opaque body text is erased from the artwork
   before it is embedded.
3. **Write editable text above it.** Each text span becomes an editable
   modern-DrawingML text box (`w:drawing` / `wp:anchor`) at that exact page
   point, right-to-left for Arabic and left-to-right for Latin. White text on a
   dark header stays readable. Standalone Latin lines keep their own box at the
   PDF's exact position, so `(1000)` stays together and in place. Visual PDF
   order is converted back to logical RTL order before writing: sentence-final
   periods move to the end, and a mixed Arabic/Latin span stays in one box so
   `2026/ق/0457` and `24/11/2026` keep their punctuation on the right run.
   Mostly-Latin spans keep their visual order, so accented words such as
   `étranger` are not reversed, and bidi-neutral marks do not glue two Arabic
   tokens together. Digit runs joined only by `/ . - : , %` are merged into one
   run before ordering, so `18642/2026`, `48,500.000` and `14/03/1991` keep their
   original order; Latin words joined by spaces/hyphens also stay one LTR run,
   so `MOCK DOCUMENT - FOR TESTING ONLY` is not reversed. The coverage gate
   checks whole number groups at runtime and in the fixture tests.
   Run fonts keep `w:cs` because Word reads it for Arabic. Removing it only
   cleaned up a third-party renderer's PDF text layer while making Arabic fall
   back to Arial/DejaVu and changing line wrapping; the DOCX is the deliverable,
   so that tradeoff is not worth making. The page size, margins and page count
   are kept. The old VML (`w:pict` / `v:shape`) markup is gone: Word Online and
   mobile Word do not render it reliably. ONLYOFFICE round-trips are automated
   where `x2t` is installed; Word Desktop, Online and mobile still need the
   manual check below.
4. **Scans go through OCR first.** When the text layer is broken, Tesseract words
   are clustered into lines and each line becomes one positioned text box.

Measured on a two-page Arabic legal contract: the DOCX renders back to 2 pages
with all 17 rules/frames at the original coordinates, in the original navy, with
the boxed title and both signature lines intact. A four-page sworn translator
dossier renders back to 4 pages with its dark header, pale shaded rows, blue
round seal and both signature curves. A four-page case report keeps its navy
cover, red/green status pills, gold header bar and shaded status rows. Fonts are
substituted (typically Noto Naskh Arabic for FreeSerif), so glyph shapes differ
slightly.

### Compatible mode (`--mode compatible`, alias `--mode text`)

1. **Detect.** `pdftext.needs_ocr` scores the text layer: a high share of
   single-letter tokens, missing spaces, or almost no text means the layer is
   unreliable and the page must be read visually.
2. **Render + OCR.** The page is rendered at 300 dpi and read with Tesseract
   using `ara` only. The Arabic model invents Latin words, so a second
   `ara+eng` pass supplies only the Latin tokens it recognised confidently;
   Arabic always comes from the first pass.
3. **Reconstruct.** Words are clustered into lines by vertical centre, ordered
   right-to-left with embedded Latin runs kept left-to-right, then grouped into
   paragraphs by line gap and font size. Sentence-final punctuation ends a
   block; `،` and `؛` do not, because Arabic uses them at line ends. Mixed
   Arabic/Latin words such as `صفحةMOCK` are split using character boxes so the
   Latin part keeps its real position. Arabic presentation forms
   (`U+FB50–FDFF`, `U+FE70–FEFF`) are expanded to normal letters, and Latin
   punctuation in French sentences is left alone. Numbers next to Arabic stay
   with the RTL label (`صفحة 1 من 4`), while curved stamp letters are gathered
   into their own ordered lines instead of being scattered across the page.
4. **Tables.** The vector grid is used when the PDF has one. For scans, ruled
   tables are rebuilt from long dark runs in the rendered image, so the cells
   still survive. OCR words are assigned to cells by geometry; empty or
   Latin-dropped cells are re-read from a tight crop. Cell rows use the same
   RTL/LTR ordering as body lines, so `Dossier n°` does not become `n° Dossier`.
5. **Write.** A DOCX with `w:bidi`, `w:rtl`, `w:szCs`, and `w:bidiVisual` so
   Word, ONLYOFFICE, and Word Online all open it right-to-left.

Scanned PDFs are detected automatically (`no text layer`) and go straight to
OCR. `--force-ocr` forces that path even when a text layer exists.

### Rendering check before delivery

Automated checks cover editable-word coverage, whole number-group order at
runtime and in fixtures (a reversed `18642/2026` still scores 100% as unordered
words), Latin phrase order, absence of Arabic presentation forms, schema-valid
WordprocessingML (the ECMA-376 schemas are vendored in `tests/schemas`, so the
test runs by default), no VML in either mode, an ONLYOFFICE round-trip when
`x2t` is installed, and `w:cs` on Arabic runs. They cannot open Word Online or
Word Mobile from here. Before calling either file ready, open **both** DOCX
outputs in:

1. ONLYOFFICE Desktop Editors — layout should be near-identical to the PDF;
   compatible should reflow cleanly in RTL.
2. Word Desktop — same expectation; this is the client's actual target.
3. Word Online — layout must open and show the text; small spacing differences
   are expected. Compatible should open with normal paragraphs/tables.
4. Word Mobile — same expectation; flag any file that fails to open.

## Limits (tell the client these)

- **Scanned handwriting** is out of scope. Printed text only.
- **Ruled tables** survive in both vector and scanned PDFs. Borderless tables
  are returned as text, not as a table.
- **Layout mode** keeps text in editable DrawingML boxes rather than flowing
  paragraphs. Use `--mode compatible` if the client needs to reflow it in their
  own template; that writer uses only standard paragraphs, tables and styles.
- There is deliberately no `mc:AlternateContent` VML fallback: it would put
  back the exact legacy markup that Word Online and mobile Word fail to render.
  Very old Word builds that cannot handle modern DrawingML should receive the
  compatible file instead.
- **Text fainter than 50% opacity** (watermarks, ghost stamps) is baked into the
  background image so it keeps its real lightness; it is not editable text.
  Word has no text-opacity setting, and a solid box over it made marks darker
  than the original.
- **Embedded raster images** (scanned-in logos, photos, raster stamps) are not
  reproduced. Vector seals, signature curves and rules are kept in the page
  background image; the text above them stays editable.
- **Borderless tables** stay as positioned text in layout mode;
  `--mode compatible` rebuilds ruled tables as real Word tables.
- Arabic-Indic digits (`٠١٢`) come back as Western digits.
- A low-resolution scan (200 dpi or less) loses short words and fine numbers;
  scan at 300 dpi when you can.
- The DOCX names **Noto Naskh Arabic** but does not embed it. Without that font
  the client machine substitutes another one and lines may wrap or overlap.
  The Docker image installs it; desktop clients must install it too.
  ONLYOFFICE ignores `~/.fonts` — install Noto Naskh Arabic into the system
  font folder (e.g. `/usr/share/fonts/truetype/noto` on Linux) so Arabic
  renders instead of falling back to Liberation Sans or a bitmap font.
- OCR words below 30% Tesseract confidence stay in the document but are
  highlighted yellow and listed in `report.json`. Review them, especially
  digits, before delivery.

## Production status

Done:

- Watermark matching now uses trace size instead of largest overlap, so body
  text is no longer baked into the background.
- Every digital conversion is checked for editable coverage and fails below
  98%; bad input (truncated, encrypted, 0-page, oversized) exits non-zero with
  one clean error line.
- Low-confidence OCR words are kept, highlighted yellow, and listed in
  `report.json` with all numeric tokens.
- Compatible mode rebuilds paragraphs and ruled tables from the PDF's own words
  instead of collapsing each page into one paragraph.
- A fixture test converts all five Arabic PDFs in both modes, asserts the 98%
  gate passes, and compares whole number groups with their internal order intact
  so reversed dates/case numbers cannot hide behind a 100% unordered-word score.
  It also checks the bilingual footer phrase and rejects Arabic presentation
  forms. Runtime conversion performs the same number-group check on digital
  pages and exits non-zero on a mismatch. Tokenization splits
  Arabic/Latin/digit runs, and faint-word removal requires position plus a
  whole-word match.
- Layout output is asserted to contain DrawingML anchors and no VML anywhere;
  compatible output is asserted to contain no drawings, no VML and no floating
  boxes. Both outputs are checked against the vendored ECMA-376
  WordprocessingML schema (the Microsoft `wps` extension is stripped for that
  strict check).
- Sentence-final punctuation and mixed Arabic/Latin runs are restored to
  logical order; number groups joined by separators stay intact, and Latin
  phrases inside Arabic spans keep their word order. Compatible mode expands
  Arabic presentation forms, preserves Latin punctuation in French text, and
  orders table-cell words with the same RTL/LTR logic as body lines. Arabic runs
  keep `w:cs` so Word uses Noto Naskh Arabic.
- `tests/`, CI across Python 3.12–3.14, a Docker job that converts both modes,
  pinned `requirements.lock`, `.gitignore`, and a tessdata download script that
  fetches the accurate `tessdata_best` models. ONLYOFFICE round-trips are a
  host-side check because the container image does not ship the editor.
  CI uses that script instead of the smaller apt language packs.
- A page where OCR yields no words now fails loudly instead of producing an
  empty DOCX.

Still required before an accuracy claim or unattended production use:

- 20–30 real scans with ground truth; measure OCR word recall/precision and
  number accuracy, then tune preprocessing and the two-pass merge against that
  set. The current OCR smoke test only proves the path runs.
- A repeatable CI job that installs ONLYOFFICE Desktop Editors so the
  round-trip check runs on every push, not only on a machine with the editor.
- Embed or pin a known client-side Arabic font and measure text-box width with
  the font metrics; the current fixed slack assumes Noto Naskh Arabic.
- Diagnose the remaining RTL punctuation placement and overlapping date boxes.
- Benchmark alternative OCR engines and the Latin-only second pass on the same
  ground-truth set.

## Files

| File | Purpose |
|---|---|
| `docdesk/pdftext.py` | Text-layer scoring, punctuation normalisation, spacing |
| `docdesk/ocr.py` | Rendering, two-pass OCR, line/paragraph/table reconstruction |
| `docdesk/docxbuild.py` | RTL DOCX writer for `--mode compatible` |
| `docdesk/layout.py` | Design-preserving writer (default) |
| `docdesk/drawing.py` | Modern DrawingML text boxes/background image used by `layout` |
| `docdesk/clean.py` | Existing-DOCX normaliser |
| `docdesk/cli.py` | Command line interface, input validation, coverage gate, batch |
| `docdesk/coverage.py` | Editable-word measurement and `report.json` |
| `pdf2docx.sh` | Step 1: PDF -> editable DOCX, text preview and visual-check PDF |
| `docx2pdf.sh` | Step 2: edited DOCX -> PDF |
| `tests/` | Regression tests (`python -m unittest discover -s tests -v`) |
| `tests/schemas/` | Vendored ECMA-376 schemas for the default strict WML validation |
| `Dockerfile` | Pinned Python + Tesseract + Noto Arabic font for PDF → DOCX |
| `requirements.lock` | Exact dependency versions |
| `download-tessdata.sh` | Fetches `ara` and `eng` Tesseract models (not committed) |
