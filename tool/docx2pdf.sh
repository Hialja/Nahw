#!/usr/bin/env bash
# Step 2: DOCX (after your edits) -> PDF.
set -euo pipefail

HERE="$(cd "$(dirname "$0")" && pwd)"
BIN="$HERE/.venv/bin/docdesk"

if [ "$#" -lt 1 ] || [ "$#" -gt 2 ]; then
  echo "Usage: $0 FILE.docx [OUT.pdf]" >&2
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
if [ "${EXT,,}" != "docx" ]; then
  echo "Expected a .docx file (got .$EXT)" >&2
  exit 1
fi
STEM="${NAME%.*}"
OUT="${2:-$DIR/${STEM}.pdf}"

echo "=== DOCX -> PDF ==="
"$BIN" docx2pdf "$FILE" -o "$OUT"

echo
echo "PDF: $OUT"
