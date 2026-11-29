#!/usr/bin/env bash
# Step 1: PDF -> editable DOCX. Edit the DOCX, then run docx2pdf.sh.
set -euo pipefail

HERE="$(cd "$(dirname "$0")" && pwd)"
BIN="$HERE/.venv/bin/docdesk"
PY="$HERE/.venv/bin/python"

if [ "$#" -lt 1 ] || [ "$#" -gt 2 ]; then
  echo "Usage: $0 FILE.pdf [OUT.docx]" >&2
  exit 1
fi

FILE="$1"
if [ ! -f "$FILE" ]; then
  echo "File not found: $FILE" >&2
  exit 1
fi

DIR="$(cd "$(dirname "$FILE")" && pwd)"
NAME="$(basename "$FILE")"
EXT="${NAME##*.}"
if [ "${EXT,,}" != "pdf" ]; then
  echo "Expected a .pdf file (got .$EXT)" >&2
  exit 1
fi
STEM="${NAME%.*}"
OUT="${2:-$DIR/${STEM}-nahw.docx}"

echo "=== 1. Analyse the PDF ==="
"$BIN" info "$FILE"

echo
echo "=== 2. PDF -> DOCX ==="
"$BIN" pdf2docx "$FILE" -o "$OUT"

echo
echo "=== 3. Text inside the DOCX ==="
"$PY" - "$OUT" <<'PYCODE'
import sys
from docx import Document
from docx.oxml.ns import qn

d = Document(sys.argv[1])
lines = []
for p in d.paragraphs:
    if p.text.strip():
        lines.append(p.text)
for tc in d.element.body.iter(qn("w:txbxContent")):
    text = "".join(t.text or "" for t in tc.iter(qn("w:t"))).strip()
    if text:
        lines.append(text)
for i, line in enumerate(lines):
    print("|", line)
    if i == 11 and len(lines) > 12:
        print("... (truncated)")
        break
if not lines:
    print("(no text found - check the visual PDF)")
for t in d.tables:
    print("TABLE:")
    for r in t.rows[:6]:
        print("  ", [c.text for c in r.cells])
PYCODE

echo
echo "=== 4. Visual check PDF ==="
OUT_DIR="$(cd "$(dirname "$OUT")" && pwd)"
OUT_NAME="$(basename "$OUT")"
OUT_STEM="${OUT_NAME%.*}"
CHECK="$OUT_DIR/${OUT_STEM}-check.pdf"
GENERATED="$OUT_DIR/${OUT_STEM}.pdf"
if command -v soffice >/dev/null 2>&1; then
  PROFILE="$(mktemp -d)"
  trap 'rm -rf "$PROFILE"' EXIT
  rm -f "$GENERATED"
  (cd "$OUT_DIR" && timeout 120 soffice \
    -env:UserInstallation=file://"$PROFILE" \
    --headless --convert-to pdf --outdir "$OUT_DIR" "$OUT" >/dev/null 2>&1) || true
  if [ -f "$GENERATED" ]; then
    mv -f "$GENERATED" "$CHECK"
    echo "Visual check PDF: $CHECK"
    echo "Open the original PDF and this one side by side."
  else
    echo "Could not render the check PDF (LibreOffice issue)."
  fi
else
  echo "LibreOffice not found - skipping the visual check."
fi

echo
echo "Edit the DOCX, then run:"
echo "  $HERE/docx2pdf.sh \"$OUT\""
echo
echo "DOCX: $OUT"
