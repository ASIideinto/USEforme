"""Route-level regression tests for the FastAPI app.

These use ``fastapi.testclient.TestClient`` and synthetic fixtures written into a
temporary directory (``SAMPLES_DIR`` / ``UPLOADS_DIR`` / ``OUTPUT_DIR`` are patched),
so they do not depend on the gitignored confidential samples.
"""
from __future__ import annotations

import io
import unittest
from unittest.mock import patch

from fastapi.testclient import TestClient

import app as app_module
from _fixtures import TempDirCase, make_docx, make_docx_revisions, make_eddx, make_pdf

ALL_NAMES = ["a.docx", "b.docx", "c.eddx", "d.pdf"]


class ApiTestCase(TempDirCase):
    def setUp(self):
        super().setUp()
        # build synthetic inputs inside the temp dir
        self.samples = self.tmp / "samples"
        self.uploads = self.tmp / "uploads"
        self.out = self.tmp / "output"
        for d in (self.samples, self.uploads, self.out):
            d.mkdir(parents=True, exist_ok=True)
        make_docx(self.samples / "a.docx")
        make_docx_revisions(self.samples / "b.docx")
        make_eddx(self.samples / "c.eddx")
        make_pdf(self.samples / "d.pdf")

        self._patches = [
            patch.object(app_module, "SAMPLES_DIR", self.samples),
            patch.object(app_module, "UPLOADS_DIR", self.uploads),
            patch.object(app_module, "OUTPUT_DIR", self.out),
            patch.object(app_module, "CLASSIFICATIONS_FILE", self.tmp / "classifications.json"),
        ]
        for p in self._patches:
            p.start()
        app_module._cache.clear()

        self.client = TestClient(app_module.app)

    def tearDown(self):
        app_module._cache.clear()
        for p in self._patches:
            p.stop()
        super().tearDown()

    def _qs(self, names):
        return "&".join(f"files={name}" for name in names)


class HealthAndFilesCase(ApiTestCase):
    def test_health(self):
        r = self.client.get("/api/health")
        self.assertEqual(r.status_code, 200)
        self.assertEqual(r.json(), {"ok": True})

    def test_files_lists_all(self):
        r = self.client.get("/api/files")
        self.assertEqual(r.status_code, 200)
        names = {f["name"] for f in r.json()["files"]}
        self.assertEqual(names, set(ALL_NAMES))

    def test_index_and_view_serve_html(self):
        for path in ("/", "/view"):
            r = self.client.get(path)
            self.assertEqual(r.status_code, 200)
            self.assertIn("text/html", r.headers["content-type"])


class ExtractAndPreviewCase(ApiTestCase):
    def test_extract_returns_records(self):
        r = self.client.get("/api/extract?" + self._qs(["a.docx", "b.docx"]))
        self.assertEqual(r.status_code, 200)
        body = r.json()
        self.assertEqual({f["name"] for f in body["files"]}, {"a.docx", "b.docx"})
        # a.docx has 1 comment + red runs; b.docx has tracked revisions
        self.assertGreater(len(body["records"]), 0)
        locator_types = {rec["locatorType"] for rec in body["records"]}
        self.assertIn("comment", locator_types)
        self.assertIn("revision", locator_types)

    def test_extract_no_files_uses_all(self):
        r = self.client.get("/api/extract")
        self.assertEqual(r.status_code, 200)
        self.assertEqual(len(r.json()["files"]), 4)

    def test_extract_unknown_file_is_ignored(self):
        r = self.client.get("/api/extract?files=不存在.docx")
        self.assertEqual(r.status_code, 200)
        self.assertEqual(r.json()["files"], [])
        self.assertEqual(r.json()["records"], [])

    def test_extract_accepts_similar_level(self):
        r = self.client.get("/api/extract?" + self._qs(["a.docx", "b.docx"]) + "&similar=loose")
        self.assertEqual(r.status_code, 200)
        self.assertGreater(len(r.json()["records"]), 0)

    def test_invalid_similar_level_400(self):
        r = self.client.get("/api/extract?files=a.docx&similar=bogus")
        self.assertEqual(r.status_code, 400)
        self.assertIn("similar", r.json()["detail"])

    def test_preview_docx(self):
        r = self.client.get("/api/preview", params={"file": "a.docx"})
        self.assertEqual(r.status_code, 200)
        body = r.json()
        self.assertEqual(body["type"], "docx")
        self.assertTrue(body["supported"])
        self.assertGreater(len(body["blocks"]), 0)

    def test_preview_unknown_file_404(self):
        r = self.client.get("/api/preview", params={"file": "missing.docx"})
        self.assertEqual(r.status_code, 404)


class CompareCase(ApiTestCase):
    def test_compare_requires_two_docx(self):
        r = self.client.get("/api/compare", params=[("files", "c.eddx"), ("files", "d.pdf")])
        self.assertEqual(r.status_code, 400)
        self.assertIn("Word", r.json()["detail"])

    def test_compare_two_docx(self):
        r = self.client.get("/api/compare?" + self._qs(["a.docx", "b.docx"]))
        self.assertEqual(r.status_code, 200)
        body = r.json()
        self.assertIn("rows", body)
        self.assertIn("stats", body)
        self.assertEqual(len(body["files"]), 2)


class DiffCase(ApiTestCase):
    def test_diff_requires_two_docx(self):
        r = self.client.get("/api/diff", params=[("files", "c.eddx"), ("files", "d.pdf")])
        self.assertEqual(r.status_code, 400)
        self.assertIn("Word", r.json()["detail"])

    def test_diff_two_docx(self):
        r = self.client.get("/api/diff?" + self._qs(["a.docx", "b.docx"]))
        self.assertEqual(r.status_code, 200)
        body = r.json()
        self.assertIn("rows", body)
        self.assertIn("stats", body)
        self.assertEqual(body["original"], "a.docx")
        self.assertEqual(body["revision"], "b.docx")


class ExportCase(ApiTestCase):
    def test_export_excel(self):
        r = self.client.get("/api/export?" + self._qs(["a.docx", "b.docx"]))
        self.assertEqual(r.status_code, 200)
        self.assertIn("spreadsheetml", r.headers["content-type"])
        self.assertGreater(len(r.content), 0)
        from openpyxl import load_workbook
        wb = load_workbook(io.BytesIO(r.content))
        self.assertIn("明细", wb.sheetnames)
        self.assertIn("统计", wb.sheetnames)

    def test_export_empty_400(self):
        r = self.client.get("/api/export?files=不存在.docx")
        self.assertEqual(r.status_code, 400)

    def test_export_redact(self):
        r = self.client.get("/api/export?" + self._qs(["a.docx"]) + "&redact=1")
        self.assertEqual(r.status_code, 200)
        from openpyxl import load_workbook
        wb = load_workbook(io.BytesIO(r.content))
        ws = wb["明细"]
        # 本地文件路径 列 (V) 留空且无超链接
        for row in range(2, ws.max_row + 1):
            self.assertIn(ws[f"V{row}"].value, (None, ""))
            self.assertIsNone(ws[f"V{row}"].hyperlink)


class ExportHtmlCase(ApiTestCase):
    def test_export_html(self):
        r = self.client.get("/api/export_html?" + self._qs(ALL_NAMES))
        self.assertEqual(r.status_code, 200)
        self.assertIn("text/html", r.headers["content-type"])
        html = r.content.decode("utf-8")
        self.assertIn("window.__INLINE__", html)
        self.assertIn("__INLINE__", html)

    def test_export_html_empty_400(self):
        r = self.client.get("/api/export_html?files=不存在.docx")
        self.assertEqual(r.status_code, 400)


class BriefCase(ApiTestCase):
    def test_brief_json(self):
        r = self.client.get("/api/brief?" + self._qs(ALL_NAMES))
        self.assertEqual(r.status_code, 200)
        body = r.json()
        self.assertIn("totals", body)
        self.assertIn("fileRows", body)
        self.assertIn("sharedRows", body)
        self.assertGreater(body["totals"]["records"], 0)

    def test_brief_html(self):
        r = self.client.get("/api/brief_html?" + self._qs(ALL_NAMES))
        self.assertEqual(r.status_code, 200)
        self.assertIn("text/html", r.headers["content-type"])
        self.assertIn("attachment", r.headers.get("content-disposition", ""))
        html = r.content.decode("utf-8")
        self.assertIn("审阅简报", html)

    def test_brief_empty_400(self):
        r = self.client.get("/api/brief?files=不存在.docx")
        self.assertEqual(r.status_code, 400)


class UploadCase(ApiTestCase):
    def test_upload_valid_and_invalid(self):
        # reuse an existing docx fixture as upload payload
        with open(self.samples / "a.docx", "rb") as fh:
            content = fh.read()
        r = self.client.post(
            "/api/upload",
            files=[("files", ("new.docx", content, "application/vnd.openxmlformats-officedocument.wordprocessingml.document"))],
        )
        self.assertEqual(r.status_code, 200)
        self.assertIn("new.docx", r.json()["saved"])

        # disallowed extension is skipped
        r2 = self.client.post(
            "/api/upload",
            files=[("files", ("evil.exe", b"x", "application/octet-stream"))],
        )
        self.assertEqual(r2.status_code, 200)
        self.assertIn("evil.exe", r2.json()["skipped"])


class DeleteCase(ApiTestCase):
    def test_delete_uploaded_file(self):
        # upload a file first, then delete it
        with open(self.samples / "a.docx", "rb") as fh:
            content = fh.read()
        self.client.post(
            "/api/upload",
            files=[("files", ("delme.docx", content, "application/octet-stream"))],
        )
        self.assertTrue((self.uploads / "delme.docx").is_file())

        r = self.client.delete("/api/delete?file=delme.docx")
        self.assertEqual(r.status_code, 200)
        self.assertEqual(r.json()["deleted"], "delme.docx")
        self.assertFalse((self.uploads / "delme.docx").exists())

    def test_delete_sample_returns_400(self):
        # bundled samples are read-only: deleting one must be rejected
        r = self.client.delete("/api/delete?file=a.docx")
        self.assertEqual(r.status_code, 404)
        self.assertTrue((self.samples / "a.docx").is_file())

    def test_delete_missing_returns_404(self):
        r = self.client.delete("/api/delete?file=nope.docx")
        self.assertEqual(r.status_code, 404)

    def test_delete_clears_cache(self):
        # extracting first populates the cache; deletion should drop the entry
        with open(self.samples / "a.docx", "rb") as fh:
            content = fh.read()
        self.client.post(
            "/api/upload",
            files=[("files", ("cached.docx", content, "application/octet-stream"))],
        )
        self.client.get("/api/extract?files=cached.docx")
        self.assertTrue(any(str(self.uploads / "cached.docx") == k[0] for k in app_module._cache))
        self.client.delete("/api/delete?file=cached.docx")
        self.assertFalse(any(str(self.uploads / "cached.docx") == k[0] for k in app_module._cache))


class ClassifyCase(ApiTestCase):
    def test_classify_set_and_get(self):
        # assign a manual category to a shape in the sample eddx
        r = self.client.post(
            "/api/classify",
            json={"file": "c.eddx", "shape": "10", "category": "自定义分类"},
        )
        self.assertEqual(r.status_code, 200)
        self.assertEqual(r.json()["category"], "自定义分类")

        g = self.client.get("/api/classifications?file=c.eddx")
        self.assertEqual(g.status_code, 200)
        self.assertEqual(g.json()["classifications"].get("10"), "自定义分类")

    def test_classify_reflected_in_extract(self):
        # auto category for shape 10 is "手动操作"; override should change it
        self.client.post(
            "/api/classify",
            json={"file": "c.eddx", "shape": "10", "category": "手工核对"},
        )
        r = self.client.get("/api/extract?files=c.eddx")
        rec = next(x for x in r.json()["records"] if x["locator"] == "10" and x["locatorType"] == "shape")
        self.assertEqual(rec["category"], "手工核对")

    def test_classify_clear_reverts(self):
        self.client.post(
            "/api/classify",
            json={"file": "c.eddx", "shape": "10", "category": "手工核对"},
        )
        # clear via empty category
        r = self.client.post(
            "/api/classify",
            json={"file": "c.eddx", "shape": "10", "category": ""},
        )
        self.assertEqual(r.status_code, 200)
        self.assertIsNone(r.json()["category"])
        g = self.client.get("/api/classifications?file=c.eddx")
        self.assertNotIn("10", g.json()["classifications"])

    def test_classify_missing_file_returns_404(self):
        r = self.client.post(
            "/api/classify",
            json={"file": "ghost.eddx", "shape": "1", "category": "x"},
        )
        self.assertEqual(r.status_code, 404)

    def test_classify_missing_shape_field_returns_400(self):
        r = self.client.post("/api/classify", json={"file": "c.eddx", "category": "x"})
        self.assertEqual(r.status_code, 400)


if __name__ == "__main__":
    unittest.main()
