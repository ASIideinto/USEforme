"""Tests for comment resolution audit (suggested status + evidence)."""
from __future__ import annotations

import unittest
from unittest.mock import patch

from fastapi.testclient import TestClient

import app as app_module
from _fixtures import TempDirCase, make_docx, make_docx_revisions, make_eddx, make_pdf, make_record
from reviewhub.audit import audit_comments


class AuditUnitCase(unittest.TestCase):
    def _rec(self, key, file="a.docx", locator_type="comment", **kw):
        return make_record(key=key, file=file, locatorType=locator_type, locator="comment-0", **kw)

    def test_no_revision(self):
        recs = [self._rec("a.docx::1:comment-0")]
        audit = audit_comments(recs)
        self.assertEqual(audit["a.docx::1:comment-0"]["evidence"], "no-revision")
        self.assertEqual(audit["a.docx::1:comment-0"]["suggestedStatus"], "待处理")

    def test_document_revision_elsewhere(self):
        recs = [
            self._rec("a.docx::1:comment-0", file="a.docx"),
            make_record(key="a.docx::1:rev-1", file="a.docx", locatorType="revision",
                        locator="rev-1", revisionType="insert"),
        ]
        audit = audit_comments(recs)
        self.assertEqual(audit["a.docx::1:comment-0"]["evidence"], "document-revision")
        self.assertEqual(audit["a.docx::1:comment-0"]["suggestedStatus"], "待处理")

    def test_anchor_revision(self):
        recs = [
            self._rec("a.docx::1:comment-0", file="a.docx", anchorRevTypes=["insert"]),
            make_record(key="a.docx::1:rev-1", file="a.docx", locatorType="revision",
                        locator="rev-1", revisionType="insert"),
        ]
        audit = audit_comments(recs)
        self.assertEqual(audit["a.docx::1:comment-0"]["evidence"], "anchor-revision")
        self.assertEqual(audit["a.docx::1:comment-0"]["suggestedStatus"], "需复核")

    def test_non_comment_records_ignored(self):
        recs = [
            self._rec("a.docx::1:red-0", locator_type="red"),
            make_record(key="a.docx::1:rev-1", file="a.docx", locatorType="revision",
                        locator="rev-1", revisionType="insert"),
        ]
        audit = audit_comments(recs)
        self.assertEqual(audit, {})


class AuditApiCase(TempDirCase):
    def setUp(self):
        super().setUp()
        self.samples = self.tmp / "samples"
        self.uploads = self.tmp / "uploads"
        self.out = self.tmp / "output"
        for d in (self.samples, self.uploads, self.out):
            d.mkdir(parents=True, exist_ok=True)
        make_docx(self.samples / "a.docx")          # comment, no revision
        make_docx_revisions(self.samples / "b.docx")  # revisions, no comment
        make_eddx(self.samples / "c.eddx")
        make_pdf(self.samples / "d.pdf")

        self._patches = [
            patch.object(app_module, "SAMPLES_DIR", self.samples),
            patch.object(app_module, "UPLOADS_DIR", self.uploads),
            patch.object(app_module, "OUTPUT_DIR", self.out),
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

    def test_response_injects_audit(self):
        r = self.client.post("/api/response", json={"files": ["a.docx"]})
        self.assertEqual(r.status_code, 200)
        rows = r.json()["rows"]
        self.assertTrue(rows)
        row = rows[0]
        self.assertIn("suggestedStatus", row)
        self.assertIn("auditEvidence", row)
        # a.docx has no revisions at all -> no-revision suggestion
        self.assertEqual(row["auditEvidence"], "no-revision")

    def test_extract_injects_audit(self):
        r = self.client.get("/api/extract?files=a.docx")
        self.assertEqual(r.status_code, 200)
        body = r.json()
        self.assertIn("audit", body)
        # the comment in a.docx has a no-revision suggestion
        self.assertTrue(any(v["evidence"] == "no-revision" for v in body["audit"].values()))


if __name__ == "__main__":
    unittest.main()
