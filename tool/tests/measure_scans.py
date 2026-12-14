"""Measure OCR quality on degraded scans of the mock fixtures.

    python tests/measure_scans.py [--pages 1] [--levels clean300,scan150_bad]
                                  [--mode layout] [--out results.json] [--tag before]

Ground truth is the fixture's own text layer (watermarks excluded). Reported per
file and pooled, per level:
  word recall / precision   (tokens without a word character are ignored)
  numbers                   correct / total, lost (in source, missing from
                            output), wrong (in output, not in source)
  wrong_flagged             wrong numbers that report["numbers_ocr"] lists
  low_conf / numbers_ocr    how many items the report asks the reviewer to check
  sec_per_page
"""
from __future__ import annotations

import argparse
import collections
import json
import re
import subprocess
import sys
import tempfile
import time
from pathlib import Path

import pymupdf

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(HERE))

from docdesk.coverage import docx_words, source_words  # noqa: E402
from make_degraded import LEVELS, make_levels  # noqa: E402

NUM = re.compile(r"\d[\d/.,]*")
_DIGITS = str.maketrans("٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹", "01234567890123456789")
_ARABIC_INDIC = re.compile("[٠-٩۰-۹]")
_WESTERN = re.compile("[0-9]")


def norm_digits(text: str) -> str:
    return text.translate(_DIGITS)
WORD = re.compile(r"\w")


def _multiset_hits(a: collections.Counter, b: collections.Counter) -> int:
    return sum(min(a[k], b[k]) for k in a)


def measure_one(original: Path, degraded: Path, pages: int, mode: str, workdir: Path):
    truth_doc = pymupdf.open(str(original))
    truth_doc.select(list(range(min(pages, truth_doc.page_count))))
    truth = [w for w in source_words(truth_doc) if WORD.search(w)]
    truth_doc.close()

    out = workdir / (degraded.stem + ".docx")
    start = time.time()
    proc = subprocess.run(
        [sys.executable, "-m", "docdesk.cli", "pdf2docx", str(degraded),
         "-o", str(out), "--mode", mode, "--allow-low-coverage"],
        capture_output=True, text=True, cwd=str(ROOT),
    )
    seconds = time.time() - start
    if not out.exists():
        return {"error": (proc.stderr or proc.stdout)[-300:], "exit": proc.returncode}

    got = [w for w in docx_words(out) if WORD.search(w)]
    report = json.loads((workdir / (degraded.stem + ".report.json")).read_text("utf-8"))

    ct, cg = collections.Counter(truth), collections.Counter(got)
    hit = _multiset_hits(ct, cg)
    nt = collections.Counter(n for w in truth for n in NUM.findall(norm_digits(w)))
    ng = collections.Counter(n for w in got for n in NUM.findall(norm_digits(w)))
    mixed = sum(1 for w in got if _ARABIC_INDIC.search(w) and _WESTERN.search(w))
    correct = _multiset_hits(nt, ng)
    wrong = ng - nt
    lost = nt - ng
    flagged = []
    for item in report.get("numbers_ocr") or []:
        w = item.get("word") if isinstance(item, dict) else None
        if w:
            flagged.extend(NUM.findall(norm_digits(w)))
    # A wrong number counts as flagged when some flagged token contains it
    # (the DOCX tokenizer can split e.g. "101٠" that the report keeps whole).
    wrong_flagged = sum(
        c for k, c in wrong.items() if any(k in f for f in flagged)
    )
    lowc = report.get("low_confidence") or []
    return {
        "exit": proc.returncode,
        "words_truth": sum(ct.values()), "words_out": sum(cg.values()), "words_hit": hit,
        "nums_truth": sum(nt.values()), "nums_correct": correct,
        "nums_lost": sum(lost.values()), "nums_wrong": sum(wrong.values()),
        "wrong_flagged": wrong_flagged,
        "mixed_digit_tokens": mixed,
        "wrong_list": sorted(wrong.elements())[:25],
        "lost_list": sorted(lost.elements())[:25],
        "low_conf": len(lowc),
        "low_conf_all_dicts": all(isinstance(x, dict) for x in lowc),
        "numbers_ocr": len(report.get("numbers_ocr") or []),
        "review_required": report.get("review_required"),
        "pages": pages, "seconds": round(seconds, 1),
    }


def pool(rows):
    keys = ["words_truth", "words_out", "words_hit", "nums_truth", "nums_correct",
            "nums_lost", "nums_wrong", "wrong_flagged", "mixed_digit_tokens", "low_conf", "numbers_ocr", "pages"]
    tot = {k: sum(r.get(k, 0) for r in rows if "error" not in r) for k in keys}
    secs = sum(r.get("seconds", 0) for r in rows if "error" not in r)
    tot["recall_pct"] = round(100 * tot["words_hit"] / max(1, tot["words_truth"]), 1)
    tot["precision_pct"] = round(100 * tot["words_hit"] / max(1, tot["words_out"]), 1)
    tot["sec_per_page"] = round(secs / max(1, tot["pages"]), 1)
    tot["errors"] = sum(1 for r in rows if "error" in r)
    return tot


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--pages", type=int, default=1)
    ap.add_argument("--levels", default=",".join(LEVELS))
    ap.add_argument("--mode", default="layout")
    ap.add_argument("--fixtures", default="")
    ap.add_argument("--out", default=None)
    ap.add_argument("--tag", default="run")
    a = ap.parse_args()
    levels = [x for x in a.levels.split(",") if x]
    names = [x for x in a.fixtures.split(",") if x]
    fixtures = [p for p in sorted((ROOT / "test-files").glob("mock_*.pdf"))
                if not p.stem.endswith("-nahw-check") and (not names or p.name in names)]
    results = {"tag": a.tag, "mode": a.mode, "pages": a.pages, "files": {}}
    with tempfile.TemporaryDirectory() as td:
        td = Path(td)
        for f in fixtures:
            made = make_levels(f, td / "pdf", a.pages, levels=levels)
            results["files"][f.name] = {}
            for level, path in made.items():
                work = td / "out" / level
                work.mkdir(parents=True, exist_ok=True)
                r = measure_one(f, path, a.pages, a.mode, work)
                results["files"][f.name][level] = r
                print(f"{f.name:38s} {level:12s}", {k: r.get(k) for k in
                      ("words_hit", "words_truth", "nums_correct", "nums_truth",
                       "nums_wrong", "wrong_flagged", "low_conf", "numbers_ocr", "seconds")} if "error" not in r else r["error"], flush=True)
    results["pooled"] = {lv: pool([results["files"][f][lv] for f in results["files"]
                                    if lv in results["files"][f]]) for lv in levels}
    print("\nPOOLED", a.mode, "pages/file =", a.pages)
    for lv, p in results["pooled"].items():
        print(f"  {lv:12s} recall {p['recall_pct']}%  precision {p['precision_pct']}%  "
              f"numbers {p['nums_correct']}/{p['nums_truth']}  lost {p['nums_lost']}  "
              f"wrong {p['nums_wrong']} (flagged {p['wrong_flagged']})  "
              f"mixed-digit {p['mixed_digit_tokens']}  low_conf {p['low_conf']}  numbers_ocr {p['numbers_ocr']}  "
              f"{p['sec_per_page']}s/page  errors {p['errors']}")
    if a.out:
        Path(a.out).write_text(json.dumps(results, ensure_ascii=False, indent=2), "utf-8")


if __name__ == "__main__":
    main()
