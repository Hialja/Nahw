"""Web front-end for docdesk: upload a PDF, get an editable DOCX and a review list.

Run locally (private, nothing leaves the machine):

    python -m docdesk.web                      # http://127.0.0.1:8000

Run for other people on the network / a server:

    NAHW_TOKEN=some-access-code python -m docdesk.web --host 0.0.0.0 --port 8000

Settings (environment variables): NAHW_TOKEN (access code, empty = open),
NAHW_MAX_MB (50), NAHW_MAX_PAGES (100), NAHW_WORKERS (1 = one conversion at a
time), NAHW_KEEP_HOURS (6, uploads and results are deleted after this),
NAHW_JOBS_DIR.

Every conversion runs the same CLI the tests cover, in its own process, so a
crash or a timeout on one file cannot take the server down.
"""

from __future__ import annotations

import hmac
import json
import os
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import uuid
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

import pymupdf
from fastapi import Depends, FastAPI, File, Form, Header, HTTPException, Query, UploadFile
from fastapi.responses import FileResponse, HTMLResponse

HERE = Path(__file__).resolve().parent
MODES = {"layout", "compatible"}
# CLI exit code -> stable key the page translates.
ERROR_KEYS = {2: "unreadable", 3: "encrypted", 4: "coverage", 5: "numbers", 6: "ocr", 7: "postprocess"}


def _env_float(name: str, default: float) -> float:
    try:
        return float(os.environ.get(name, default))
    except ValueError:
        return default


def create_app(
    jobs_dir: str | Path | None = None,
    max_mb: float | None = None,
    max_pages: int | None = None,
    token: str | None = None,
    workers: int | None = None,
    keep_hours: float | None = None,
) -> FastAPI:
    jobs_root = Path(jobs_dir or os.environ.get("NAHW_JOBS_DIR") or Path(tempfile.gettempdir()) / "nahw-jobs")
    jobs_root.mkdir(parents=True, exist_ok=True)
    max_mb = max_mb if max_mb is not None else _env_float("NAHW_MAX_MB", 50)
    max_pages = max_pages if max_pages is not None else int(_env_float("NAHW_MAX_PAGES", 100))
    token = token if token is not None else os.environ.get("NAHW_TOKEN", "")
    keep_s = (keep_hours if keep_hours is not None else _env_float("NAHW_KEEP_HOURS", 6)) * 3600
    pool = ThreadPoolExecutor(max_workers=workers or int(_env_float("NAHW_WORKERS", 1)))

    jobs: dict[str, dict] = {}
    lock = threading.Lock()
    app = FastAPI(title="nahw", docs_url=None, redoc_url=None, openapi_url=None)

    def auth(x_token: str | None = Header(None), token_q: str | None = Query(None, alias="token")):
        if token and not hmac.compare_digest(x_token or token_q or "", token):
            raise HTTPException(401, "access code required")

    def job_dir(job_id: str) -> Path:
        # job ids are uuid4 hex; refuse anything else so a path can never escape.
        if len(job_id) != 32 or any(c not in "0123456789abcdef" for c in job_id):
            raise HTTPException(404, "unknown job")
        return jobs_root / job_id

    def get_job(job_id: str) -> dict:
        job_dir(job_id)
        with lock:
            job = jobs.get(job_id)
        if not job:
            raise HTTPException(404, "unknown or expired job")
        return job

    def run_job(job_id: str) -> None:
        job = jobs[job_id]
        folder = jobs_root / job_id
        out = folder / "result.docx"
        with lock:
            job.update(status="running", started=time.time())
        # Generous ceiling: scans take ~15 s per page on one CPU core.
        limit = 180 + 45 * job["pages"]
        env = {**os.environ, "PYTHONPATH": str(HERE.parent) + os.pathsep + os.environ.get("PYTHONPATH", "")}
        try:
            proc = subprocess.run(
                [sys.executable, "-m", "docdesk.cli", "pdf2docx", str(folder / "input.pdf"),
                 "-o", str(out), "--mode", job["mode"], "--max-pages", str(max_pages)],
                capture_output=True, text=True, timeout=limit, cwd=str(HERE.parent), env=env,
            )
        except subprocess.TimeoutExpired:
            with lock:
                job.update(status="failed", error_key="timeout", error_detail="", finished=time.time())
            return
        except Exception as exc:  # the worker must never die silently
            with lock:
                job.update(status="failed", error_key="failed", error_detail=str(exc)[:200], finished=time.time())
            return
        report_path = folder / "result.report.json"
        if proc.returncode == 0 and out.exists():
            report = json.loads(report_path.read_text("utf-8")) if report_path.exists() else {}
            with lock:
                job.update(status="done", finished=time.time(), result=_summarise(report))
        else:
            detail = (proc.stderr.strip().splitlines() or [""])[-1][:300]
            with lock:
                job.update(status="failed", error_key=ERROR_KEYS.get(proc.returncode, "failed"),
                           error_detail=detail, finished=time.time())

    def cleaner() -> None:
        while True:
            time.sleep(600)
            cutoff = time.time() - keep_s
            with lock:
                old = [j for j, v in jobs.items() if v["created"] < cutoff and v["status"] in ("done", "failed")]
                for j in old:
                    jobs.pop(j, None)
            for j in old:
                shutil.rmtree(jobs_root / j, ignore_errors=True)
            for p in jobs_root.iterdir():  # leftovers from a previous run
                if p.is_dir() and p.stat().st_mtime < cutoff and p.name not in jobs:
                    shutil.rmtree(p, ignore_errors=True)

    threading.Thread(target=cleaner, daemon=True).start()

    @app.get("/", response_class=HTMLResponse)
    def index():
        return (HERE / "static" / "index.html").read_text("utf-8")

    @app.get("/api/config")
    def config():
        return {"max_mb": max_mb, "max_pages": max_pages, "keep_hours": keep_s / 3600,
                "needs_token": bool(token)}

    @app.post("/api/jobs", dependencies=[Depends(auth)])
    async def create_job(file: UploadFile = File(...), mode: str = Form("layout")):
        if mode not in MODES:
            raise HTTPException(400, "bad mode")
        job_id = uuid.uuid4().hex
        folder = jobs_root / job_id
        folder.mkdir(parents=True)
        dest = folder / "input.pdf"
        size = 0
        try:
            with dest.open("wb") as fh:
                while chunk := await file.read(1024 * 1024):
                    size += len(chunk)
                    if size > max_mb * 1024 * 1024:
                        raise HTTPException(413, {"key": "too_big", "max_mb": max_mb})
                    fh.write(chunk)
            with dest.open("rb") as fh:
                if fh.read(5) != b"%PDF-":
                    raise HTTPException(400, {"key": "not_pdf"})
            try:
                doc = pymupdf.open(str(dest))
            except Exception:
                raise HTTPException(400, {"key": "unreadable"})
            try:
                if doc.needs_pass:
                    raise HTTPException(400, {"key": "encrypted"})
                pages = doc.page_count
                if pages == 0:
                    raise HTTPException(400, {"key": "unreadable"})
                if pages > max_pages:
                    raise HTTPException(400, {"key": "too_many_pages", "max_pages": max_pages})
                sample = [doc[i].get_text("text").strip() for i in range(min(3, pages))]
                scanned = not any(len(s) > 20 for s in sample)
            finally:
                doc.close()
        except HTTPException:
            shutil.rmtree(folder, ignore_errors=True)
            raise
        name = Path(file.filename or "document.pdf").stem[:80] or "document"
        with lock:
            jobs[job_id] = {"id": job_id, "status": "queued", "created": time.time(), "name": name,
                            "pages": pages, "scanned": scanned, "mode": mode}
        pool.submit(run_job, job_id)
        return {"id": job_id}

    @app.get("/api/jobs/{job_id}", dependencies=[Depends(auth)])
    def job_status(job_id: str):
        job = get_job(job_id)
        with lock:
            view = {k: v for k, v in job.items() if k != "result" or job["status"] == "done"}
            if job["status"] == "queued":
                ahead = sum(1 for j in jobs.values() if j["status"] == "queued" and j["created"] < job["created"])
                running = sum(1 for j in jobs.values() if j["status"] == "running")
                view["queue_position"] = ahead + running
            view["elapsed"] = round((job.get("finished") or time.time()) - job["created"], 1)
        return view

    @app.get("/api/jobs/{job_id}/docx", dependencies=[Depends(auth)])
    def download(job_id: str):
        job = get_job(job_id)
        path = job_dir(job_id) / "result.docx"
        if job["status"] != "done" or not path.exists():
            raise HTTPException(409, "not ready")
        return FileResponse(path, filename=f"{job['name']}.docx",
                            media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document")

    @app.get("/api/jobs/{job_id}/report", dependencies=[Depends(auth)])
    def download_report(job_id: str):
        job = get_job(job_id)
        path = job_dir(job_id) / "result.report.json"
        if job["status"] != "done" or not path.exists():
            raise HTTPException(409, "not ready")
        return FileResponse(path, filename=f"{job['name']}.report.json", media_type="application/json")

    @app.delete("/api/jobs/{job_id}", dependencies=[Depends(auth)])
    def delete_job(job_id: str):
        job = get_job(job_id)
        if job["status"] in ("queued", "running"):
            raise HTTPException(409, "still working")
        with lock:
            jobs.pop(job_id, None)
        shutil.rmtree(job_dir(job_id), ignore_errors=True)
        return {"deleted": True}

    app.state.jobs = jobs
    app.state.pool = pool
    return app


def _summarise(report: dict) -> dict:
    """What the page shows: the review list, not the whole report."""
    numbers = [
        {"word": n.get("word"), "page": n.get("page"), "confidence": n.get("confidence")}
        for n in (report.get("numbers_ocr") or [])
    ]
    return {
        "review_required": bool(report.get("review_required")),
        "numbers": numbers[:300],
        "numbers_count": len(numbers),
        "low_confidence_count": len(report.get("low_confidence") or []),
        "ocr_pages": (report.get("coverage") or {}).get("status") == "not_applicable",
        "postprocess_ok": all(s.get("result") != "failed" for s in report.get("postprocess") or []),
    }


app = create_app()


def main() -> None:
    import argparse

    import uvicorn

    ap = argparse.ArgumentParser(description="docdesk web app")
    ap.add_argument("--host", default="127.0.0.1")
    ap.add_argument("--port", type=int, default=8000)
    args = ap.parse_args()
    if args.host not in ("127.0.0.1", "localhost") and not os.environ.get("NAHW_TOKEN"):
        print("warning: listening on the network without NAHW_TOKEN; anyone who can reach "
              "this address can upload files", file=sys.stderr)
    uvicorn.run(app, host=args.host, port=args.port)


if __name__ == "__main__":
    main()
