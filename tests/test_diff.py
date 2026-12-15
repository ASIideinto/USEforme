"""Regression tests for two-version text diff (reviewhub.diff)."""
from __future__ import annotations

import unittest

from reviewhub.diff import build_diff


def _block(*runs) -> dict:
    return {"kind": "paragraph", "index": 0, "page": 1, "runs": list(runs)}


def _run(text="", **kw) -> dict:
    run = {"text": text}
    run.update(kw)
    return run


def _doc(name, blocks) -> dict:
    return {"file": name, "type": "docx", "blocks": blocks}


class DiffTest(unittest.TestCase):
    def test_requires_two_docx(self):
        with self.assertRaises(ValueError):
            build_diff([_doc("A.docx", [])])
        with self.assertRaises(ValueError):
            build_diff([_doc("A.docx", []), {"file": "x.pdf", "type": "pdf", "blocks": []}])

    def test_identical_paragraphs(self):
        a = _doc("A.docx", [_block(_run("完全一致的内容"))])
        b = _doc("B.docx", [_block(_run("完全一致的内容"))])
        data = build_diff([a, b])
        self.assertEqual(data["stats"]["totalRows"], 1)
        self.assertEqual(data["rows"][0]["kind"], "same")
        self.assertEqual(data["stats"]["changedRows"], 0)
        self.assertEqual(data["stats"]["insertChars"], 0)
        self.assertEqual(data["stats"]["deleteChars"], 0)

    def test_changed_paragraph_char_diff(self):
        a = _doc("A.docx", [_block(_run("运行太差"))])
        b = _doc("B.docx", [_block(_run("运行不好"))])
        data = build_diff([a, b])
        self.assertEqual(data["stats"]["changedRows"], 1)
        row = data["rows"][0]
        self.assertEqual(row["kind"], "changed")
        self.assertEqual(row["orig"], "运行太差")
        self.assertEqual(row["rev"], "运行不好")
        # 太/不 被替换，其余 equal
        ops = [s["op"] for s in row["segments"]]
        self.assertIn("insert", ops)
        self.assertIn("delete", ops)

    def test_added_and_removed_paragraphs(self):
        a = _doc("A.docx", [
            _block(_run("第一段")),
            _block(_run("将被删除的段落")),
            _block(_run("结尾")),
        ])
        b = _doc("B.docx", [
            _block(_run("第一段")),
            _block(_run("新增的一段内容")),
            _block(_run("结尾")),
        ])
        data = build_diff([a, b])
        kinds = {r["kind"] for r in data["rows"]}
        self.assertIn("added", kinds)
        self.assertIn("removed", kinds)
        self.assertIn("same", kinds)
        self.assertEqual(data["stats"]["addedRows"], 1)
        self.assertEqual(data["stats"]["removedRows"], 1)

    def test_stats_char_counts(self):
        a = _doc("A.docx", [_block(_run("旧文字ABC"))])
        b = _doc("B.docx", [_block(_run("新文字DEFGH"))])
        data = build_diff([a, b])
        st = data["stats"]
        self.assertGreater(st["insertChars"], 0)
        self.assertGreater(st["deleteChars"], 0)

    def test_empty_paragraphs_skipped(self):
        a = _doc("A.docx", [_block(_run("")), _block(_run("正文"))])
        b = _doc("B.docx", [_block(_run("")), _block(_run("正文"))])
        data = build_diff([a, b])
        # empty paragraph is skipped; only the "正文" paragraph remains
        self.assertEqual(data["stats"]["totalRows"], 1)

    def test_segments_are_well_formed(self):
        a = _doc("A.docx", [_block(_run("ABCD")), _block(_run("保持不变"))])
        b = _doc("B.docx", [_block(_run("AXCD")), _block(_run("保持不变"))])
        data = build_diff([a, b])
        for row in data["rows"]:
            for s in row["segments"]:
                self.assertIn(s["op"], ("equal", "insert", "delete"))
                self.assertIsInstance(s["text"], str)
            # reconstructing: delete+insert+equal of orig equals orig text for changed rows
            if row["kind"] == "changed":
                rebuilt = "".join(s["text"] for s in row["segments"] if s["op"] in ("equal", "delete"))
                self.assertEqual(rebuilt, row["orig"])


if __name__ == "__main__":
    unittest.main()
