#!/usr/bin/env bash
# Step 1: PDF -> editable DOCX. Edit the DOCX, then run docx2pdf.sh.
# Wrapper: delegates to tool/pdf2docx.sh
set -euo pipefail

HERE="$(cd "$(dirname "$0")" && pwd)"
TOOL="$HERE/tool/pdf2docx.sh"

exec "$TOOL" "$@"
