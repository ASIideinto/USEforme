"""Regression tests for duplicate-comment consolidation (comments only)."""
from __future__ import annotations

import unittest

from _fixtures import make_record
from reviewhub.extractors import group_duplicate_comments


class DuplicateCommentsTest(unittest.TestCase):
    def test_groups_identical_comment_bodies_only(self):
        r1 = make_record(file="a.docx", locator="comment-0", note="完成 太少", author="张三")
        r2 = make_record(file="b.docx", locator="comment-1", note="完成太少", author="李四")
        r3 = make_record(file="a.docx", locator="comment-2", note="独有批注", author="张三")
        r4 = make_record(
            file="a.eddx", locator="126", locatorType="shape", shapeType="Shape",
            category="手动操作", note="完成太少", text="完成太少",
        )
        r5 = make_record(file="a.docx", locator="comment-3", note="   ", author="张三")
        r6 = make_record(file="c.pdf", locator="annot-9", note="Fix  ME", author="王五")
        r7 = make_record(file="d.pdf", locator="annot-10", note="fix me", author="王五")
        records = [r1, r2, r3, r4, r5, r6, r7]

        group_duplicate_comments(records)

        # "完成 太少" and "完成太少" are the same comment after whitespace removal
        self.assertEqual(r1["commentGroup"], 1)
        self.assertEqual(r1["commentCount"], 2)
        self.assertEqual(r1["commentFiles"], ["a.docx", "b.docx"])
        self.assertEqual(r2["commentGroup"], 1)
        self.assertEqual(r2["commentCount"], 2)
        self.assertEqual(r2["commentFiles"], ["a.docx", "b.docx"])

        # case-insensitive matching for Latin text
        self.assertEqual(r6["commentGroup"], 2)
        self.assertEqual(r6["commentCount"], 2)
        self.assertEqual(r6["commentFiles"], ["c.pdf", "d.pdf"])
        self.assertEqual(r7["commentGroup"], 2)
        self.assertEqual(r7["commentCount"], 2)

        # unique / blank comments stay ungrouped
        self.assertIsNone(r3["commentGroup"])
        self.assertEqual(r3["commentCount"], 1)
        self.assertNotIn("commentFiles", r3)
        self.assertIsNone(r5["commentGroup"])
        self.assertEqual(r5["commentCount"], 1)

        # shape records never take part in comment grouping, even with identical text
        self.assertIsNone(r4["commentGroup"])
        self.assertEqual(r4["commentCount"], 1)
        self.assertNotIn("commentFiles", r4)
        self.assertEqual(r4["note"], "完成太少")

    def test_resets_stale_group_fields_on_every_record(self):
        stale_comment = make_record(
            file="a.docx", locator="comment-0", note="已存在的批注",
            commentGroup=99, commentCount=5, commentFiles=["old.docx"],
        )
        stale_shape = make_record(
            file="a.eddx", locator="1", locatorType="shape", note="",
            commentGroup=7, commentCount=3, commentFiles=["old.eddx"],
        )
        records = [stale_comment, stale_shape]

        group_duplicate_comments(records)

        for rec in records:
            self.assertIsNone(rec["commentGroup"])
            self.assertEqual(rec["commentCount"], 1)
            self.assertNotIn("commentFiles", rec)

    def test_empty_input(self):
        records: list[dict] = []
        group_duplicate_comments(records)
        self.assertEqual(records, [])


if __name__ == "__main__":
    unittest.main()
