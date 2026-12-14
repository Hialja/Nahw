"""Create image-only (scanned-looking) PDFs from the mock fixtures.

Levels:
  clean300     300 dpi grayscale PNG
  scan200      200 dpi grayscale, JPEG q75
  scan150_bad  150 dpi grayscale, 1.2 degree skew, gaussian noise sigma 18,
               blur radius 0.7, JPEG q55

make_levels() writes only the files it returns (no temp files left behind).
"""
from __future__ import annotations

import io
from pathlib import Path

import numpy as np
import pymupdf
from PIL import Image, ImageFilter

LEVELS = ("clean300", "scan200", "scan150_bad")


def _render(page: pymupdf.Page, dpi: int) -> Image.Image:
    pix = page.get_pixmap(dpi=dpi, colorspace=pymupdf.csGRAY, alpha=False)
    return Image.open(io.BytesIO(pix.tobytes("png"))).convert("L")


def _degrade(img: Image.Image, seed: int) -> Image.Image:
    rng = np.random.default_rng(seed)
    img = img.rotate(1.2, fillcolor=255, resample=Image.BICUBIC)
    arr = np.asarray(img, dtype=np.float32)
    arr = arr + rng.normal(0, 18, arr.shape)
    img = Image.fromarray(np.clip(arr, 0, 255).astype("uint8"))
    return img.filter(ImageFilter.GaussianBlur(0.7))


def _encode(img: Image.Image, level: str) -> tuple[bytes, str]:
    buf = io.BytesIO()
    if level == "clean300":
        img.save(buf, "PNG")
    elif level == "scan200":
        img.save(buf, "JPEG", quality=75)
    else:
        img.save(buf, "JPEG", quality=55)
    return buf.getvalue(), level


def make_levels(pdf_path: str | Path, out_dir: str | Path, pages: int | None = None,
                levels=LEVELS) -> dict[str, Path]:
    """Write one image-only PDF per level; returns {level: path}."""
    pdf_path, out_dir = Path(pdf_path), Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    src = pymupdf.open(str(pdf_path))
    count = src.page_count if pages is None else min(pages, src.page_count)
    result: dict[str, Path] = {}
    for level in levels:
        dpi = {"clean300": 300, "scan200": 200, "scan150_bad": 150}[level]
        out = pymupdf.open()
        for i in range(count):
            page = src[i]
            img = _render(page, dpi)
            if level == "scan150_bad":
                img = _degrade(img, seed=1000 + i)
            data, _ = _encode(img, level)
            new = out.new_page(width=page.rect.width, height=page.rect.height)
            new.insert_image(new.rect, stream=data)
        path = out_dir / f"{level}_{pdf_path.stem}.pdf"
        out.save(str(path))
        out.close()
        result[level] = path
    src.close()
    return result


if __name__ == "__main__":
    import sys
    here = Path(__file__).resolve().parent
    n = int(sys.argv[1]) if len(sys.argv) > 1 else None
    for f in sorted((here.parent / "test-files").glob("mock_*.pdf")):
        if f.stem.endswith("-nahw-check"):
            continue
        for level, p in make_levels(f, here / "degraded", n).items():
            print(level, p.name)
