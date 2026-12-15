#!/usr/bin/env bash
# Step 2: DOCX (after your edits) -> PDF.
# Wrapper: delegates to tool/docx2pdf.sh
set -euo pipefail

HERE="$(cd "$(dirname "$0")" && pwd)"
TOOL="$HERE/tool/docx2pdf.sh"

exec "$TOOL" "$@"
