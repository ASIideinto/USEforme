"""Tests for Word comment reply threads (commentsExtended.xml) across extraction,
merging and the response-to-reviewers letter.
"""
from __future__ import annotations

import unittest
import xml.etree.ElementTree as ET
import zipfile

from _fixtures import TempDirCase, make_record
from reviewhub.docx_extract import load_docx
from reviewhub.docx_merge import merge_docx_comments, summarize_merge
from reviewhub.response import build_response, render_response_html
from test_docx_merge import W15_NS, build_docx

PARAS = ["第一段内容。", "第二段需要核对。"]
THREAD_ANN = [
    {
        "id": 0, "para": 0, "start": 0, "end": 5, "author": "甲",
        "note": "请补充说明", "date": "2026-12-16T09:00:00Z", "paraId": "11111111",
    },
    {
        "id": 1, "para": 0, "start": 0, "end": 5, "author": "乙",
        "note": "同意，建议加个例子", "date": "2026-12-16T09:10:00Z",
        "paraId": "22222222", "parentParaId": "11111111",
    },
    {
        "id": 2, "para": 1, "start": 0, "end": 3, "author": "丙",
        "note": "已改好", "date": "2026-12-16T10:00:00Z",
        "paraId": "33333333", "done": True,
    },
]


def _by_note(records: list[dict]) -> dict[str, dict]:
    return {r["note"]: r for r in records if r.get("locatorType") == "comment"}


class ThreadExtractCase(TempDirCase):
    def test_records_carry_thread_metadata(self):
        path = build_docx(self.tmp / "thread.docx", PARAS, THREAD_ANN, with_extended=True)
        res = load_docx(path)
        recs = _by_note(res["records"])

        root = recs["请补充说明"]
        self.assertEqual(root["threadRoot"], "comment-0")
        self.assertIsNone(root["threadParent"])
        self.assertEqual(root["threadDepth"], 0)
        self.assertEqual(root["threadReplies"], 1)
        self.assertFalse(root["threadDone"])

        reply = recs["同意，建议加个例子"]
        self.assertEqual(reply["threadRoot"], "comment-0")
        self.assertEqual(reply["threadParent"], "comment-0")
        self.assertEqual(reply["threadDepth"], 1)
        self.assertEqual(reply["threadReplies"], 0)

        # standalone comment marked done in Word: no thread, but resolved flag kept
        solo = recs["已改好"]
        self.assertIsNone(solo["threadRoot"])
        self.assertEqual(solo["threadDepth"], 0)
        self.assertEqual(solo["threadReplies"], 0)
        self.assertTrue(solo["threadDone"])

    def test_preview_comments_include_thread_info(self):
        path = build_docx(self.tmp / "thread.docx", PARAS, THREAD_ANN, with_extended=True)
        res = load_docx(path)
        pv = res["comments"]
        self.assertEqual(pv["0"]["replies"], 1)
        self.assertEqual(pv["0"]["root"], "comment-0")
        self.assertEqual(pv["1"]["parent"], "comment-0")
        self.assertEqual(pv["1"]["depth"], 1)
        self.assertEqual(pv["1"]["root"], "comment-0")
        self.assertTrue(pv["2"]["done"])

    def test_without_comments_extended_defaults(self):
        ann = [{"id": 0, "para": 0, "start": 0, "end": 2, "author": "甲", "note": "普通批注"}]
        path = build_docx(self.tmp / "plain.docx", PARAS, ann)
        rec = _by_note(load_docx(path)["records"])["普通批注"]
        self.assertIsNone(rec["threadRoot"])
        self.assertIsNone(rec["threadParent"])
        self.assertEqual(rec["threadDepth"], 0)
        self.assertEqual(rec["threadReplies"], 0)
        self.assertFalse(rec["threadDone"])

    def test_done_propagates_from_root_to_replies(self):
        ann = [
            {"id": 0, "para": 0, "start": 0, "end": 2, "author": "甲", "note": "主批注",
             "paraId": "AAAA1111", "done": True},
            {"id": 1, "para": 0, "start": 0, "end": 2, "author": "乙", "note": "回复",
             "paraId": "BBBB2222", "parentParaId": "AAAA1111"},
        ]
        path = build_docx(self.tmp / "done.docx", PARAS, ann, with_extended=True)
        recs = _by_note(load_docx(path)["records"])
        self.assertTrue(recs["主批注"]["threadDone"])
        self.assertTrue(recs["回复"]["threadDone"])


    def test_done_on_reply_marks_whole_thread_resolved(self):
        ann = [
            {"id": 0, "para": 0, "start": 0, "end": 2, "author": "甲", "note": "主批注二",
             "paraId": "AAAA3333"},
            {"id": 1, "para": 0, "start": 0, "end": 2, "author": "乙", "note": "回复二",
             "paraId": "BBBB4444", "parentParaId": "AAAA3333", "done": True},
        ]
        path = build_docx(self.tmp / "done2.docx", PARAS, ann, with_extended=True)
        recs = _by_note(load_docx(path)["records"])
        self.assertTrue(recs["主批注二"]["threadDone"])
        self.assertTrue(recs["回复二"]["threadDone"])


class ThreadMergeCase(TempDirCase):
    def test_merge_into_base_without_extended_creates_thread_part(self):
        base = build_docx(self.tmp / "base.docx", PARAS, [], with_comments=False)
        src = build_docx(self.tmp / "src.docx", PARAS, THREAD_ANN, with_extended=True)
        out = self.tmp / "out.docx"
        stats = merge_docx_comments(base, [src], out)

        self.assertEqual(stats["merged"], 3)
        self.assertEqual(stats["threadLinked"], 1)
        self.assertEqual(summarize_merge(stats)["threadLinked"], 1)

        with zipfile.ZipFile(out) as z:
            names = set(z.namelist())
            self.assertIn("word/commentsExtended.xml", names)
            rels = z.read("word/_rels/document.xml.rels").decode("utf-8")
            ct = z.read("[Content_Types].xml").decode("utf-8")
            ex_root = ET.fromstring(z.read("word/commentsExtended.xml"))
        self.assertIn('Target="commentsExtended.xml"', rels)
        self.assertIn('PartName="/word/commentsExtended.xml"', ct)
        entries = ex_root.findall(f"{{{W15_NS}}}commentEx")
        self.assertEqual(len(entries), 3)
        parents = [e for e in entries if e.get(f"{{{W15_NS}}}paraIdParent")]
        self.assertEqual(len(parents), 1)
        done_vals = {e.get(f"{{{W15_NS}}}paraId"): e.get(f"{{{W15_NS}}}done") for e in entries}
        self.assertEqual(sorted(done_vals.values()), ["0", "0", "1"])

        # Re-read the merged file: the reply now points at the merged root comment.
        recs = _by_note(load_docx(out)["records"])
        root = recs["请补充说明"]
        reply = recs["同意，建议加个例子"]
        self.assertEqual(root["threadReplies"], 1)
        self.assertEqual(reply["threadParent"], root["locator"])
        self.assertEqual(reply["threadRoot"], root["locator"])
        self.assertEqual(reply["threadDepth"], 1)
        self.assertTrue(recs["已改好"]["threadDone"])

    def test_merge_into_base_with_existing_extended_keeps_base_entries(self):
        base_ann = [{
            "id": 0, "para": 0, "start": 0, "end": 2, "author": "底稿人",
            "note": "底稿批注", "paraId": "AAAAAAAA",
        }]
        base = build_docx(self.tmp / "base.docx", PARAS, base_ann, with_extended=True)
        src = build_docx(self.tmp / "src.docx", PARAS, THREAD_ANN, with_extended=True)
        out = self.tmp / "out.docx"
        stats = merge_docx_comments(base, [src], out)
        self.assertEqual(stats["threadLinked"], 1)

        with zipfile.ZipFile(out) as z:
            ex_root = ET.fromstring(z.read("word/commentsExtended.xml"))
        entries = ex_root.findall(f"{{{W15_NS}}}commentEx")
        self.assertEqual(len(entries), 4)
        self.assertIn("AAAAAAAA", {e.get(f"{{{W15_NS}}}paraId") for e in entries})
        recs = _by_note(load_docx(out)["records"])
        self.assertEqual(recs["底稿批注"]["threadDepth"], 0)
        self.assertEqual(recs["同意，建议加个例子"]["threadParent"], recs["请补充说明"]["locator"])

    def test_reply_with_skipped_parent_degrades_to_root(self):
        # Source reply points at a parent that cannot be anchored on the base
        # (its paragraph is missing) -> the reply is still merged as a root.
        src_ann = [
            {"id": 0, "para": 9, "start": 0, "end": 2, "author": "甲", "note": "孤儿主批注",
             "paraId": "CCCC1111"},
            {"id": 1, "para": 0, "start": 0, "end": 2, "author": "乙", "note": "回复孤儿",
             "paraId": "DDDD2222", "parentParaId": "CCCC1111"},
        ]
        # Build source body manually: comment 0 anchored in an extra paragraph not in base.
        body = (
            '<w:p><w:commentRangeStart w:id="1"/><w:r><w:t>第一段内容。</w:t></w:r>'
            '<w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r></w:p>'
            '<w:p><w:commentRangeStart w:id="0"/><w:r><w:t>底稿中不存在的段落</w:t></w:r>'
            '<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r></w:p>'
            '<w:p><w:r><w:t>第二段需要核对。</w:t></w:r></w:p>'
        )
        base = build_docx(self.tmp / "base.docx", PARAS, [], with_comments=False)
        src = build_docx(
            self.tmp / "src.docx", PARAS, src_ann, with_extended=True, body_inner=body,
        )
        out = self.tmp / "out.docx"
        stats = merge_docx_comments(base, [src], out)
        self.assertEqual(stats["merged"], 1)
        self.assertEqual(stats["threadLinked"], 0)
        recs = _by_note(load_docx(out)["records"])
        self.assertIn("回复孤儿", recs)
        self.assertIsNone(recs["回复孤儿"]["threadParent"])
        self.assertEqual(recs["回复孤儿"]["threadDepth"], 0)


class ThreadResponseCase(unittest.TestCase):
    def test_response_rows_and_html_include_thread_info(self):
        root = make_record(
            key="a.docx::1:comment-0", locator="comment-0", note="主批注",
            threadRoot="comment-0", threadReplies=1, threadDepth=0,
        )
        reply = make_record(
            key="a.docx::1:comment-1", locator="comment-1", note="回复内容",
            threadRoot="comment-0", threadParent="comment-0", threadDepth=1,
        )
        resp = build_response([root, reply])
        by_loc = {r["locator"]: r for r in resp["rows"]}
        self.assertEqual(by_loc["comment-0"]["threadReplies"], 1)
        self.assertEqual(by_loc["comment-1"]["threadParent"], "comment-0")
        self.assertEqual(by_loc["comment-1"]["threadDepth"], 1)

        html = render_response_html(resp)
        self.assertIn("↳ 回复", html)
        self.assertIn("线程：共 1 条回复", html)


if __name__ == "__main__":
    unittest.main()
