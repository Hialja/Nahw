"""Web app: upload -> job -> editable DOCX, and the ways an upload can be refused."""

from __future__ import annotations

import io
import sys
import shutil
import tempfile
import time
import unittest
from pathlib import Path

import pymupdf
from docx import Document
from fastapi.testclient import TestClient

from docdesk.web import create_app

sys.path.insert(0, str(Path(__file__).resolve().parent))

FIXTURE_DIR = Path(__file__).resolve().parents[1] / "test-files"
CONTRACT = FIXTURE_DIR / "mock_arabic_legal_contract.pdf"


def wait_done(client: TestClient, job_id: str, headers=None, timeout: float = 150.0) -> dict:
    deadline = time.time() + timeout
    while time.time() < deadline:
        job = client.get(f"/api/jobs/{job_id}", headers=headers or {}).json()
        if job["status"] in ("done", "failed"):
            return job
        time.sleep(0.5)
    raise AssertionError("conversion did not finish in time")


class WebAppTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp()
        self.addCleanup(shutil.rmtree, self.tmp, True)

    def client(self, **kw) -> TestClient:
        return TestClient(create_app(jobs_dir=self.tmp, **kw))

    def upload(self, client, data: bytes, name="doc.pdf", mode="layout", headers=None):
        return client.post("/api/jobs", files={"file": (name, data, "application/pdf")},
                           data={"mode": mode}, headers=headers or {})

    def test_page_is_served_in_rtl_with_limits(self):
        c = self.client(max_mb=12, max_pages=7)
        page = c.get("/")
        self.assertEqual(page.status_code, 200)
        self.assertIn('dir="rtl"', page.text)
        cfg = c.get("/api/config").json()
        self.assertEqual((cfg["max_mb"], cfg["max_pages"], cfg["needs_token"]), (12, 7, False))

    def test_digital_pdf_round_trip_and_delete(self):
        c = self.client()
        r = self.upload(c, CONTRACT.read_bytes(), name="عقد.pdf")
        self.assertEqual(r.status_code, 200, r.text)
        job_id = r.json()["id"]
        job = wait_done(c, job_id)
        self.assertEqual(job["status"], "done", job)
        self.assertFalse(job["scanned"])
        self.assertFalse(job["result"]["review_required"])
        self.assertEqual(job["result"]["numbers_count"], 0)
        self.assertTrue(job["result"]["postprocess_ok"])
        docx = c.get(f"/api/jobs/{job_id}/docx")
        self.assertEqual(docx.status_code, 200)
        self.assertIn("wordprocessingml", docx.headers["content-type"])
        text = " ".join(p.text for p in Document(io.BytesIO(docx.content)).paragraphs)
        text += " ".join(
            t.text or "" for t in Document(io.BytesIO(docx.content)).element.body.iter(
                "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}t")
        )
        self.assertTrue(text.strip(), "converted DOCX has no text")
        self.assertEqual(c.get(f"/api/jobs/{job_id}/report").json()["review_required"], False)
        self.assertEqual(c.delete(f"/api/jobs/{job_id}").status_code, 200)
        self.assertEqual(c.get(f"/api/jobs/{job_id}").status_code, 404)
        self.assertFalse((Path(self.tmp) / job_id).exists())

    def test_compatible_mode_is_accepted_and_unknown_mode_is_not(self):
        c = self.client()
        self.assertEqual(self.upload(c, CONTRACT.read_bytes(), mode="nonsense").status_code, 400)
        r = self.upload(c, CONTRACT.read_bytes(), mode="compatible")
        self.assertEqual(r.status_code, 200)
        self.assertEqual(wait_done(c, r.json()["id"])["status"], "done")

    def test_refusals_have_a_stable_key_and_leave_nothing_behind(self):
        enc = io.BytesIO()
        doc = pymupdf.open()
        doc.new_page().insert_text((50, 50), "secret")
        doc.save(enc, encryption=pymupdf.PDF_ENCRYPT_AES_256, user_pw="x", owner_pw="y")
        cases = [
            ("not a pdf", b"hello world", {}, 400, "not_pdf"),
            ("corrupt", b"%PDF-1.4\nnot really a pdf", {}, 400, "unreadable"),
            ("encrypted", enc.getvalue(), {}, 400, "encrypted"),
            ("too big", CONTRACT.read_bytes(), {"max_mb": 0.001}, 413, "too_big"),
            ("too many pages", CONTRACT.read_bytes(), {"max_pages": 1}, 400, "too_many_pages"),
        ]
        for label, data, opts, status, key in cases:
            with self.subTest(label):
                c = self.client(**opts)
                r = self.upload(c, data)
                self.assertEqual(r.status_code, status, r.text)
                self.assertEqual(r.json()["detail"]["key"], key)
        self.assertEqual([p.name for p in Path(self.tmp).iterdir()], [], "refused uploads must be removed")

    def test_job_ids_cannot_escape_the_jobs_folder(self):
        c = self.client()
        for bad in ("..", "../etc", "%2e%2e%2fetc", "g" * 32, "a" * 31):
            self.assertEqual(c.get(f"/api/jobs/{bad}").status_code, 404, bad)

    def test_access_code_is_enforced_when_set(self):
        c = self.client(token="s3cret")
        self.assertTrue(c.get("/api/config").json()["needs_token"])
        self.assertEqual(self.upload(c, CONTRACT.read_bytes()).status_code, 401)
        self.assertEqual(self.upload(c, CONTRACT.read_bytes(), headers={"X-Token": "wrong"}).status_code, 401)
        ok = self.upload(c, CONTRACT.read_bytes(), headers={"X-Token": "s3cret"})
        self.assertEqual(ok.status_code, 200)
        job_id = ok.json()["id"]
        self.assertEqual(c.get(f"/api/jobs/{job_id}").status_code, 401)
        self.assertEqual(wait_done(c, job_id, headers={"X-Token": "s3cret"})["status"], "done")
        self.assertEqual(c.get(f"/api/jobs/{job_id}/docx?token=s3cret").status_code, 200)

    def test_scanned_pdf_reports_numbers_for_review(self):
        import shutil as sh
        if not sh.which("tesseract"):
            self.skipTest("tesseract not installed")
        from make_degraded import make_levels

        scan = make_levels(CONTRACT, Path(self.tmp) / "scan", pages=1, levels=["clean300"])["clean300"]
        c = self.client()
        r = self.upload(c, scan.read_bytes(), name="scan.pdf")
        self.assertEqual(r.status_code, 200, r.text)
        job = wait_done(c, r.json()["id"], timeout=200)
        self.assertEqual(job["status"], "done", job)
        self.assertTrue(job["scanned"])
        res = job["result"]
        self.assertTrue(res["review_required"])
        self.assertGreater(res["numbers_count"], 0)
        self.assertTrue({"word", "page", "confidence"} <= set(res["numbers"][0]))


if __name__ == "__main__":
    unittest.main()
