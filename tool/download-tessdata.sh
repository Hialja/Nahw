#!/usr/bin/env bash
# Fetch only the language data we actually use instead of shipping 28 MB in
# the repository. Run once after cloning; CLI auto-detects this folder.
set -euo pipefail

here="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
dest="$here/tessdata"
mkdir -p "$dest"

for lang in ara eng; do
    file="$dest/$lang.traineddata"
    if [[ -s "$file" ]]; then
        echo "already present: $file"
        continue
    fi
    # tessdata_best is slower but materially more accurate on Arabic scans;
    # the bundled models in the validated environment are from this set.
    url="https://github.com/tesseract-ocr/tessdata_best/raw/main/$lang.traineddata"
    echo "downloading $lang -> $file"
    curl -fL --retry 3 -o "$file" "$url"
done

echo "tessdata ready in $dest"
