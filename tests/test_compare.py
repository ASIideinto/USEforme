"""Regression tests for the multi-reviewer Word comparison (paragraph alignment)."""
from __future__ import annotations

import unittest
from pathlib import Path

from _fixtures import TempDirCase, make_docx, make_docx_revisions
from reviewhub.compare import build_compare
from reviewhub.extractors import extract_file


def _block(*runs) -> dict:
    return {"kind": "paragraph", "index": 0, "page": 1, "runs": list(runs)}


def _run(text="", **kw) -> dict:
    run = {"text": text}
    run.update(kw)
    return run


def _rec(file, locator, locator_type, **kw) -> dict:
    rec = {
        "file": file, "page": 1, "locator": locator, "locatorType": locator_type,
        "category": {"comment": "批注", "red": "标红", "revision": "修订-插入"}[locator_type],
        "text": "", "marked": [], "markedText": "", "note": "", "author": "",
        "commentDate": "", "anchorText": "", "revisionText": "", "revisionType": "",
        "commentCount": 1, "commentGroup": None,
    }
    rec.update(kw)
    rec.setdefault("key", f"{file}::{rec['page']}:{locator}")
    return rec


def _doc_a() -> dict:
    return {
        "file": "A.docx", "type": "docx",
        "blocks": [
            _block(_run("第一段")),
            _block(_run("共同关注段落", commentIds=[1])),
            _block(_run("甲标红段落", redLocator="red-2-0")),
            _block(_run("共同结尾")),
        ],
        "comments": {"1": {"locator": "comment-1", "author": "甲", "note": "请补充"}},
    }


def _doc_b() -> dict:
    return {
        "file": "B.docx", "type": "docx",
        "blocks": [
            _block(_run("第一段", commentIds=[0])),
            _block(_run("乙插入段落")),
            _block(_run("共同关注段落"), _run("（乙标红）", redLocator="red-2-0")),
            _block(_run("甲标红段落（乙改写）")),
            _block(_run("共同结尾")),
        ],
        "comments": {"0": {"locator": "comment-0", "author": "乙", "note": "请补充"}},
    }


def _records() -> list[dict]:
    return [
        _rec("A.docx", "comment-1", "comment", note="请补充", author="甲",
             anchorText="共同关注", commentCount=2, commentGroup=1,
             commentFiles=["A.docx", "B.docx"]),
        _rec("A.docx", "red-2-0", "red", marked=[{"text": "甲标红", "color": "#ff0000"}],
             markedText="甲标红", text="甲标红段落"),
        _rec("B.docx", "comment-0", "comment", note="请补充", author="乙",
             anchorText="第一段", commentCount=2, commentGroup=1,
             commentFiles=["A.docx", "B.docx"]),
        _rec("B.docx", "red-2-0", "red", marked=[{"text": "（乙标红）", "color": "#ff0000"}],
             markedText="（乙标红）", text="共同关注段落（乙标红）"),
    ]


class CompareTest(TempDirCase):
    def test_rows_alignment_annotations_and_stats(self):
        data = build_compare([_doc_a(), _doc_b()], _records())
        self.assertEqual([f["name"] for f in data["files"]], ["A.docx", "B.docx"])
        # A p0, B inserted, A p1/B p1, A p2/B p2, A p3/B p3
        self.assertEqual(len(data["rows"]), 5)
        rows = data["rows"]
        self.assertEqual([r["n"] for r in rows], [1, 2, 3, 4, 5])

        # row 1: equal text, only B has a comment -> not shared, not changed
        r1 = rows[0]
        self.assertFalse(r1["changed"])
        self.assertFalse(r1["shared"])
        self.assertEqual(r1["cells"][0]["annotations"], [])
        self.assertEqual(r1["cells"][1]["annotations"][0]["note"], "请补充")
        self.assertEqual(r1["cells"][1]["annotations"][0]["type"], "comment")

        # row 2: B-only inserted paragraph -> A cell missing, changed
        r2 = rows[1]
        self.assertTrue(r2["cells"][0]["missing"])
        self.assertEqual(r2["cells"][1]["text"], "乙插入段落")
        self.assertFalse(r2["changed"])  # missing counterpart alone is not "text changed"
        self.assertFalse(r2["shared"])

        # row 3: both annotate (A comment + B red), text differs -> shared + changed
        r3 = rows[2]
        self.assertTrue(r3["shared"])
        self.assertTrue(r3["changed"])
        a_ann = r3["cells"][0]["annotations"][0]
        self.assertEqual(a_ann["type"], "comment")
        self.assertEqual(a_ann["author"], "甲")
        self.assertEqual(a_ann["commentCount"], 2)
        self.assertEqual(a_ann["commentFiles"], ["A.docx", "B.docx"])
        self.assertEqual(r3["cells"][0]["paraIndex"], 1)
        self.assertEqual(r3["cells"][1]["paraIndex"], 2)
        b_ann = r3["cells"][1]["annotations"][0]
        self.assertEqual(b_ann["type"], "red")
        self.assertEqual(b_ann["markedText"], "（乙标红）")
        self.assertEqual(r3["cells"][1]["text"], "共同关注段落（乙标红）")
        # runs keep red locator-derived formatting metadata for rendering
        self.assertEqual(r3["cells"][1]["runs"][1]["text"], "（乙标红）")

        # row 4: replaced paragraph, text changed, only A annotated
        r4 = rows[3]
        self.assertTrue(r4["changed"])
        self.assertFalse(r4["shared"])
        self.assertEqual(r4["cells"][0]["text"], "甲标红段落")
        self.assertEqual(r4["cells"][1]["text"], "甲标红段落（乙改写）")
        self.assertEqual(r4["cells"][0]["annotations"][0]["type"], "red")

        # row 5: equal trailing paragraph
        r5 = rows[4]
        self.assertFalse(r5["changed"])
        self.assertFalse(r5["shared"])

        self.assertEqual(data["stats"], {
            "totalRows": 5, "annotatedRows": 3, "sharedRows": 1, "changedRows": 2,
        })
        self.assertEqual(data["files"][0]["commentCount"], 1)
        self.assertEqual(data["files"][0]["markedCount"], 1)
        self.assertEqual(data["files"][0]["authors"], ["甲"])
        self.assertEqual(data["files"][1]["authors"], ["乙"])

    def test_requires_two_docx_and_ignores_other_formats(self):
        pdf_like = {"file": "x.pdf", "type": "pdf", "blocks": [], "records": []}
        with self.assertRaises(ValueError):
            build_compare([_doc_a(), pdf_like], _records())
        with self.assertRaises(ValueError):
            build_compare([_doc_a()], _records())

    def test_revisions_appear_as_annotations(self):
        a = {
            "file": "R.docx", "type": "docx",
            "blocks": [_block(_run("正文"), _run("新增", revLocator="rev-0-0", revType="insert"))],
            "comments": {},
        }
        b = {
            "file": "S.docx", "type": "docx",
            "blocks": [_block(_run("正文"), _run("新增", revLocator="rev-0-0", revType="insert"))],
            "comments": {},
        }
        records = [
            _rec("R.docx", "rev-0-0", "revision", revisionText="新增", revisionType="insert",
                 author="张老师", text="正文新增"),
            _rec("S.docx", "rev-0-0", "revision", revisionText="新增", revisionType="insert",
                 author="李工", text="正文新增"),
        ]
        data = build_compare([a, b], records)
        self.assertEqual(len(data["rows"]), 1)
        row = data["rows"][0]
        self.assertTrue(row["shared"])
        anns = [row["cells"][0]["annotations"][0], row["cells"][1]["annotations"][0]]
        self.assertEqual([x["type"] for x in anns], ["revision", "revision"])
        self.assertEqual([x["revisionType"] for x in anns], ["insert", "insert"])
        self.assertEqual([x["author"] for x in anns], ["张老师", "李工"])

    def test_integration_with_generated_docx_fixtures(self):
        p1 = make_docx(self.tmp / "a.docx")
        p2 = make_docx_revisions(self.tmp / "b.docx")
        results = [extract_file(p) for p in (p1, p2)]
        records: list[dict] = []
        for res in results:
            records.extend(res["records"])
        data = build_compare(results, records)
        self.assertEqual(len(data["files"]), 2)
        self.assertGreater(len(data["rows"]), 0)
        # every row must expose one cell per file and consistent metadata
        for row in data["rows"]:
            self.assertEqual(len(row["cells"]), 2)
            self.assertIsInstance(row["changed"], bool)
            self.assertIsInstance(row["shared"], bool)
            for cell in row["cells"]:
                self.assertIn("annotations", cell)
                self.assertIn("runs", cell)
        # the tracked-insertion docx has revisions anchored to a paragraph
        self.assertTrue(any(
            ann["type"] == "revision"
            for row in data["rows"] for cell in row["cells"] for ann in cell["annotations"]
        ))


if __name__ == "__main__":
    unittest.main()
