"""Regression tests for the response-to-reviewers table (reviewhub.response)."""
from __future__ import annotations

import unittest
from unittest.mock import patch

from fastapi.testclient import TestClient

import app as app_module
from _fixtures import TempDirCase, make_docx, make_docx_revisions, make_eddx, make_pdf, make_record
from reviewhub.response import (
    STATUS_DEFAULT,
    STATUSES,
    build_response,
    render_response_html,
)


class BuildResponseCase(unittest.TestCase):
    def _rec(self, **kw):
        base = make_record(key="a.docx::1:comment-0", locator="comment-0", note="请补充", author="张三")
        base.update(kw)
        return base

    def test_filters_only_comments(self):
        records = [
            self._rec(),
            make_record(key="a.docx::1:red-0", locator="red-0", locatorType="red", note=""),
            make_record(key="a.docx::1:rev-0", locator="rev-0", locatorType="revision", note=""),
        ]
        resp = build_response(records)
        self.assertEqual(resp["total"], 1)
        self.assertEqual(resp["rows"][0]["locator"], "comment-0")

    def test_default_status_and_disposition(self):
        records = [self._rec()]
        resp = build_response(records)
        row = resp["rows"][0]
        self.assertEqual(row["status"], STATUS_DEFAULT)
        self.assertEqual(row["disposition"], "")

    def test_dispositions_applied(self):
        records = [self._rec(key="a.docx::1:comment-0")]
        resp = build_response(records, {"a.docx::1:comment-0": {"status": "已处理", "disposition": "已补全"}})
        row = resp["rows"][0]
        self.assertEqual(row["status"], "已处理")
        self.assertEqual(row["disposition"], "已补全")

    def test_invalid_status_falls_back(self):
        records = [self._rec()]
        resp = build_response(records, {"a.docx::1:comment-0": {"status": "bogus", "disposition": "x"}})
        self.assertEqual(resp["rows"][0]["status"], STATUS_DEFAULT)

    def test_by_status_tally(self):
        records = [
            self._rec(key="a.docx::1:c0", locator="c0"),
            self._rec(key="a.docx::1:c1", locator="c1"),
            self._rec(key="a.docx::1:c2", locator="c2"),
        ]
        disp = {
            "a.docx::1:c0": {"status": "已处理"},
            "a.docx::1:c1": {"status": "需复核"},
        }
        resp = build_response(records, disp)
        self.assertEqual(resp["byStatus"]["待处理"], 1)
        self.assertEqual(resp["byStatus"]["已处理"], 1)
        self.assertEqual(resp["byStatus"]["需复核"], 1)

    def test_rows_sorted_by_file_page_locator(self):
        records = [
            self._rec(key="b.docx::2:z", file="b.docx", page=2, locator="z"),
            self._rec(key="a.docx::1:b", file="a.docx", page=1, locator="b"),
            self._rec(key="a.docx::1:a", file="a.docx", page=1, locator="a"),
        ]
        resp = build_response(records)
        locs = [(r["file"], r["page"], r["locator"]) for r in resp["rows"]]
        self.assertEqual(locs, [("a.docx", 1, "a"), ("a.docx", 1, "b"), ("b.docx", 2, "z")])


class RenderResponseHtmlCase(unittest.TestCase):
    def test_html_contains_rows_and_escapes(self):
        records = [make_record(key="k", note="<script>alert(1)</script>", author="张三")]
        resp = build_response(records, {"k": {"status": "已处理", "disposition": "a & b <c>"}})
        html = render_response_html(resp)
        self.assertIn("审阅答复表", html)
        self.assertIn("&lt;script&gt;", html)
        self.assertNotIn("<script>alert", html)
        self.assertIn("a &amp; b &lt;c&gt;", html)
        self.assertIn("已处理", html)

    def test_status_badge_class(self):
        records = [make_record(key="k")]
        resp = build_response(records, {"k": {"status": "需复核"}})
        html = render_response_html(resp)
        self.assertIn("status review", html)

    def test_empty_rows(self):
        resp = build_response([])
        html = render_response_html(resp)
        self.assertIn("共 0 条批注", html)
        for s in STATUSES:
            self.assertIn(s, html)


class ResponseApiCase(TempDirCase):
    def setUp(self):
        super().setUp()
        self.samples = self.tmp / "samples"
        self.uploads = self.tmp / "uploads"
        self.out = self.tmp / "output"
        for d in (self.samples, self.uploads, self.out):
            d.mkdir(parents=True, exist_ok=True)
        make_docx(self.samples / "a.docx")          # 1 comment
        make_docx_revisions(self.samples / "b.docx")  # revisions only, no comment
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

    def test_response_json(self):
        r = self.client.post("/api/response", json={"files": ["a.docx"]})
        self.assertEqual(r.status_code, 200)
        body = r.json()
        self.assertGreaterEqual(body["total"], 1)
        self.assertEqual(body["rows"][0]["locatorType"] if "locatorType" in body["rows"][0] else "comment", "comment")
        self.assertIn("status", body["rows"][0])
        self.assertIn("disposition", body["rows"][0])

    def test_response_html(self):
        r = self.client.post("/api/response_html", json={"files": ["a.docx"], "dispositions": {}})
        self.assertEqual(r.status_code, 200)
        self.assertIn("text/html", r.headers["content-type"])
        self.assertIn("attachment", r.headers.get("content-disposition", ""))
        self.assertIn("审阅答复表", r.content.decode("utf-8"))

    def test_response_html_accepts_dispositions(self):
        # get a comment key first
        r0 = self.client.post("/api/response", json={"files": ["a.docx"]})
        key = r0.json()["rows"][0]["key"]
        r = self.client.post(
            "/api/response_html",
            json={"files": ["a.docx"], "dispositions": {key: {"status": "已处理", "disposition": "已修改"}}},
        )
        self.assertEqual(r.status_code, 200)
        self.assertIn("已处理", r.content.decode("utf-8"))
        self.assertIn("已修改", r.content.decode("utf-8"))

    def test_response_no_comments_400(self):
        # b.docx has revisions but no comments; c.eddx/d.pdf have no comment either
        r = self.client.post("/api/response_html", json={"files": ["b.docx"]})
        self.assertEqual(r.status_code, 400)
        self.assertIn("批注", r.json()["detail"])


if __name__ == "__main__":
    unittest.main()
