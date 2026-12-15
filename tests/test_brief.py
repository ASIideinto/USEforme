"""Tests for the review brief (executive summary of extracted review records)."""
from __future__ import annotations

import json
import unittest

from _fixtures import TempDirCase, make_docx, make_docx_revisions, make_record
from reviewhub.brief import build_brief, render_brief_html
from reviewhub.extractors import cluster_similar_comments, extract_file, group_duplicate_comments


def _result(file: str, type_: str = "docx", blocks: list | None = None) -> dict:
    return {
        "file": file,
        "type": type_,
        "unsupported": False,
        "pageCount": 1,
        "records": [],
        "blocks": blocks or [],
        "comments": {},
        "pages": [],
        "pdfPages": [],
    }


def _collect(records):
    group_duplicate_comments(records)
    cluster_similar_comments(records)
    return records


class BuildBriefCase(TempDirCase):
    def _records(self):
        records = [
            make_record(file="a.docx", locator="comment-0", locatorType="comment",
                        category="批注", note="运行太差", author="张三", anchorText="组装小车"),
            make_record(file="b.docx", locator="comment-0", locatorType="comment",
                        category="批注", note="运行不好", author="李四", anchorText="组装小车"),
            make_record(file="a.docx", locator="red-0", locatorType="red", category="标红",
                        markedText="注意", markedColors=["FF0000"], marked=["注意"]),
            make_record(file="b.docx", locator="rev-0", locatorType="revision",
                        category="修订-插入", revisionType="insert", revisionText="（新增）", author="王五"),
        ]
        return _collect(records)

    def test_totals(self):
        records = self._records()
        brief = build_brief([_result("a.docx"), _result("b.docx")], records)
        t = brief["totals"]
        self.assertEqual(t["files"], 2)
        self.assertEqual(t["records"], 4)
        self.assertEqual(t["comments"], 2)
        self.assertEqual(t["reds"], 1)
        self.assertEqual(t["revisions"], 1)
        self.assertEqual(t["marked"], 1)
        self.assertEqual(t["authors"], 3)  # 张三、李四、王五

    def test_file_rows(self):
        records = self._records()
        brief = build_brief([_result("a.docx"), _result("b.docx")], records)
        by_name = {f["name"]: f for f in brief["fileRows"]}
        self.assertEqual(by_name["a.docx"]["commentCount"], 1)
        self.assertEqual(by_name["a.docx"]["markedCount"], 1)
        self.assertEqual(by_name["b.docx"]["revisionCount"], 1)

    def test_reviewer_rows(self):
        records = self._records()
        brief = build_brief([_result("a.docx"), _result("b.docx")], records)
        by_author = {r["author"]: r for r in brief["reviewerRows"]}
        self.assertEqual(by_author["张三"]["commentCount"], 1)
        self.assertEqual(by_author["王五"]["revisionInsert"], 1)
        self.assertEqual(by_author["王五"]["revisionDelete"], 0)

    def test_similar_rows(self):
        # 运行太差 / 运行不好 share context "组装小车" -> cluster S1
        records = self._records()
        brief = build_brief([_result("a.docx"), _result("b.docx")], records)
        self.assertEqual(len(brief["similarRows"]), 1)
        s = brief["similarRows"][0]
        self.assertEqual(s["group"], 1)
        self.assertEqual(s["count"], 2)
        self.assertIn("运行太差", s["variants"])
        self.assertIn("运行不好", s["variants"])

    def test_shared_rows_from_compare(self):
        # two identical docx files each carrying a comment on the same paragraph
        # -> the shared paragraph appears as a multi-reviewer hotspot
        a = make_docx(self.tmp / "a.docx")
        b = make_docx(self.tmp / "b.docx")
        ra, rb = extract_file(a), extract_file(b)
        results = [ra, rb]
        records = []
        for res in results:
            records.extend(res.get("records", []))
        records = _collect(records)
        brief = build_brief(results, records)
        self.assertGreaterEqual(len(brief["sharedRows"]), 1)
        self.assertTrue(any("功能演示" in s["text"] for s in brief["sharedRows"]))

    def test_no_docx_shared_is_empty(self):
        # non-docx results -> shared view is skipped without error
        records = [
            make_record(file="a.pdf", locator="red-0", locatorType="red", category="标红",
                        markedText="注意", marked=["注意"]),
        ]
        brief = build_brief([_result("a.pdf", type_="pdf")], _collect(records))
        self.assertEqual(brief["sharedRows"], [])
        self.assertEqual(brief["totals"]["records"], 1)

    def test_html_renders_sections(self):
        records = self._records()
        brief = build_brief([_result("a.docx"), _result("b.docx")], records)
        html = render_brief_html(brief, title="审阅简报")
        for token in ["审阅简报", "文件概览", "分类分布", "按审阅人汇总",
                      "高频相似批注", "重复批注", "Word 修订汇总", "多人共同关注段落"]:
            self.assertIn(token, html)
        self.assertIn("运行太差", html)
        # escaping: a duplicate comment carrying HTML metacharacters must be escaped
        records = [
            make_record(file="a.docx", locator="comment-0", locatorType="comment",
                        category="批注", note="<script>alert(1)</script>", author="张三"),
            make_record(file="b.docx", locator="comment-0", locatorType="comment",
                        category="批注", note="<script>alert(1)</script>", author="李四"),
        ]
        brief2 = build_brief([_result("a.docx"), _result("b.docx")], _collect(records))
        html2 = render_brief_html(brief2)
        self.assertNotIn("<script>alert(1)</script>", html2)
        self.assertIn("&lt;script&gt;alert(1)&lt;/script&gt;", html2)


class BriefRealSamplesCase(TempDirCase):
    def test_build_brief_on_synthetic_docx(self):
        a = make_docx(self.tmp / "a.docx")
        b = make_docx_revisions(self.tmp / "b.docx")
        results = [extract_file(a), extract_file(b)]
        records = []
        for res in results:
            records.extend(res.get("records", []))
        records = _collect(records)
        brief = build_brief(results, records)
        self.assertGreaterEqual(brief["totals"]["records"], 1)
        # revision rows should exist because b.docx has tracked changes
        self.assertTrue(brief["revisionRows"])
        html = render_brief_html(brief)
        self.assertIn("<html", html)
        # brief is JSON-serialisable
        json.dumps(brief, ensure_ascii=False)


if __name__ == "__main__":
    unittest.main()
