"""Tests for adding a Word comment from the workbench and writing a .docx copy."""
from __future__ import annotations

import json
import re
import unittest
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from unittest.mock import patch

from fastapi.testclient import TestClient

import app as app_module
from _fixtures import TempDirCase, W_NS
from reviewhub.docx_annotate import DEFAULT_AUTHOR, MAX_NOTE_CHARS, add_docx_comment
from reviewhub.docx_extract import load_docx
from test_docx_merge import build_docx


def _q(tag: str) -> str:
    return f"{{{W_NS}}}{tag}"


def _comments(path: Path) -> list[dict]:
    with zipfile.ZipFile(path) as z:
        root = ET.fromstring(z.read("word/comments.xml"))
    out = []
    for c in root.findall(_q("comment")):
        note = "\n".join(
            "".join(t.text or "" for t in p.iter(_q("t"))) for p in c.findall(_q("p"))
        )
        out.append({
            "id": c.get(_q("id")),
            "author": c.get(_q("author")),
            "initials": c.get(_q("initials")),
            "date": c.get(_q("date")),
            "note": note,
        })
    return out


def _comment_records(path: Path) -> list[dict]:
    res = load_docx(path)
    return [r for r in res["records"] if r.get("locatorType") == "comment"], res


class AnnotateCoreCase(TempDirCase):
    def test_add_comment_creates_comments_part(self):
        src = build_docx(self.tmp / "a.docx", ["甲方应在合同签订后十日内支付首付款。"])
        out = self.tmp / "out.docx"
        st = add_docx_comment(src, out, 0, 9, 12, "期限建议改为十五日", author="张三")

        self.assertEqual(st["commentId"], 0)
        self.assertEqual(st["anchorText"], "十日内")
        self.assertEqual((st["start"], st["end"]), (9, 12))
        self.assertEqual(st["author"], "张三")
        self.assertEqual(st["commentCount"], 1)
        self.assertTrue(st["createdPart"])
        self.assertFalse(st["extended"])
        self.assertRegex(st["date"], r"^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(Z|[+-]\d{2}:\d{2})$")

        comments = _comments(out)
        self.assertEqual(len(comments), 1)
        self.assertEqual(comments[0]["id"], "0")
        self.assertEqual(comments[0]["author"], "张三")
        self.assertEqual(comments[0]["initials"], "张三")
        self.assertEqual(comments[0]["note"], "期限建议改为十五日")
        self.assertEqual(comments[0]["date"], st["date"])

        # package wiring: comments part, rels entry and content-type override
        with zipfile.ZipFile(out) as z:
            names = z.namelist()
            rels = z.read("word/_rels/document.xml.rels").decode("utf-8")
            ct = z.read("[Content_Types].xml").decode("utf-8")
            doc = z.read("word/document.xml").decode("utf-8")
            for part in names:
                if part.endswith(".xml") or part.endswith(".rels"):
                    ET.fromstring(z.read(part))
        self.assertIn("word/comments.xml", names)
        self.assertIn("relationships/comments", rels)
        self.assertIn('Target="comments.xml"', rels)
        self.assertIn('PartName="/word/comments.xml"', ct)
        self.assertIn("document.main+xml", ct)
        self.assertIn('<w:commentRangeStart w:id="0" />', doc)
        self.assertIn('<w:commentReference w:id="0" />', doc)
        self.assertLess(doc.index("commentRangeStart"), doc.index("commentRangeEnd"))
        # original source is untouched (no comments part written back)
        with zipfile.ZipFile(src) as z:
            self.assertNotIn("word/comments.xml", z.namelist())

        recs, res = _comment_records(out)
        self.assertEqual(len(recs), 1)
        self.assertEqual(recs[0]["author"], "张三")
        self.assertEqual(recs[0]["note"], "期限建议改为十五日")
        self.assertEqual(recs[0]["anchorText"], "十日内")
        self.assertEqual(recs[0]["commentDate"], st["date"].replace("T", " ")[:16])
        self.assertTrue(recs[0]["locator"].startswith("comment-"))

    def test_selection_spanning_runs_and_whitespace_trim(self):
        src = build_docx(
            self.tmp / "split.docx",
            [["乙方应在收到", " 首付款后三十日内 ", "完成交付。"]],
        )
        out = self.tmp / "out.docx"
        # " 首付款后三十日内 " crosses the first/second run boundary
        plain = "乙方应在收到 首付款后三十日内 完成交付。"
        s = plain.index("首付款")
        e = plain.index("完成交付")
        st = add_docx_comment(src, out, 0, s - 1, e, "交付期需确认", author="李四")
        self.assertEqual(st["anchorText"], "首付款后三十日内")
        self.assertEqual((st["start"], st["end"]), (s, e - 1))

        recs, res = _comment_records(out)
        self.assertEqual(len(recs), 1)
        self.assertEqual(recs[0]["anchorText"], "首付款后三十日内")
        self.assertEqual(recs[0]["note"], "交付期需确认")
        # paragraph text unchanged after marker insertion
        block = res["blocks"][0]
        self.assertEqual(
            "".join(r["text"] for r in block["runs"] if r.get("revType") != "delete"), plain
        )
        # comment is attached to the runs inside the range, not the whole paragraph
        marked = "".join(r["text"] for r in block["runs"] if r.get("commentIds"))
        self.assertEqual(marked, "首付款后三十日内")

    def test_multiline_note_and_defaults(self):
        src = build_docx(self.tmp / "m.docx", ["备注说明段落"])
        out = self.tmp / "out.docx"
        st = add_docx_comment(src, out, 0, 0, 2, "  第一行\n第二行  ", author="   ")
        self.assertEqual(st["author"], DEFAULT_AUTHOR)
        self.assertEqual(st["note"], "第一行\n第二行")
        comments = _comments(out)
        self.assertEqual(comments[0]["note"], "第一行\n第二行")
        recs, _res = _comment_records(out)
        self.assertEqual(recs[0]["note"], "第一行\n第二行")
        self.assertEqual(recs[0]["author"], DEFAULT_AUTHOR)
        self.assertEqual(recs[0]["threadDone"], False)

    def test_author_truncated(self):
        src = build_docx(self.tmp / "a.docx", ["一段文字"])
        st = add_docx_comment(src, self.tmp / "o.docx", 0, 0, 2, "意见", author="名" * 120)
        self.assertEqual(len(st["author"]), 80)

    def test_second_comment_on_same_copy_appends(self):
        src = build_docx(self.tmp / "a.docx", ["第一段文字", "第二段文字"])
        once = self.tmp / "once.docx"
        add_docx_comment(src, once, 0, 0, 3, "首条", author="甲")
        twice = self.tmp / "twice.docx"
        st = add_docx_comment(once, twice, 1, 1, 3, "第二条", author="乙")
        self.assertEqual(st["commentId"], 1)
        self.assertEqual(st["commentCount"], 2)
        self.assertFalse(st["createdPart"])
        comments = _comments(twice)
        self.assertEqual([c["note"] for c in comments], ["首条", "第二条"])
        recs, res = _comment_records(twice)
        self.assertEqual(len(recs), 2)
        self.assertEqual({r["anchorText"] for r in recs}, {"第一段", "二段"})
        # original markers for the first comment remain intact
        doc_xml = zipfile.ZipFile(twice).read("word/document.xml").decode("utf-8")
        self.assertEqual(doc_xml.count("commentRangeStart"), 2)

    def test_skips_deleted_text_in_offsets(self):
        body = (
            "<w:p>"
            "<w:r><w:t>甲方应</w:t></w:r>"
            '<w:del w:id="1" w:author="审阅人" w:date="2026-12-18T09:00:00Z">'
            "<w:r><w:delText>不得</w:delText></w:r></w:del>"
            "<w:r><w:t>在十日内付款。</w:t></w:r>"
            "</w:p>"
        )
        src = build_docx(self.tmp / "rev.docx", [], body_inner=body)
        out = self.tmp / "out.docx"
        plain = "甲方应在十日内付款。"
        s, e = plain.index("在十日内"), plain.index("付款")
        st = add_docx_comment(src, out, 0, s, e, "把付款期限改清楚", author="审阅人")
        self.assertEqual(st["anchorText"], "在十日内")
        recs, res = _comment_records(out)
        self.assertEqual(recs[0]["anchorText"], "在十日内")
        self.assertEqual(recs[0]["revisionType"], "")
        # deleted text is still present and untouched
        doc_xml = zipfile.ZipFile(out).read("word/document.xml").decode("utf-8")
        self.assertIn("delText", doc_xml)
        self.assertIn("不得", doc_xml)

    def test_paragraph_inside_table(self):
        body = (
            "<w:p><w:r><w:t>表前段落</w:t></w:r></w:p>"
            "<w:tbl><w:tr><w:tc><w:p><w:r><w:t>表格单元格文字</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"
            "<w:p><w:r><w:t>表后段落</w:t></w:r></w:p>"
        )
        src = build_docx(self.tmp / "tbl.docx", [], body_inner=body)
        out = self.tmp / "out.docx"
        st = add_docx_comment(src, out, 1, 2, 5, "表格里的批注")
        self.assertEqual(st["anchorText"], "单元格")
        recs, res = _comment_records(out)
        self.assertEqual(len(res["blocks"]), 3)
        self.assertEqual(recs[0]["anchorText"], "单元格")
        self.assertEqual(recs[0]["text"], "表格单元格文字")

    def test_existing_comments_and_extended_preserved(self):
        ann = [
            {"id": 0, "para": 0, "start": 0, "end": 3, "author": "李四",
             "note": "原有批注", "date": "2026-12-18T09:00:00Z", "paraId": "1111AAAA"},
        ]
        src = build_docx(
            self.tmp / "ext.docx", ["第一段内容", "第二段：测试新增批注"],
            annotations=ann, with_extended=True,
        )
        out = self.tmp / "out.docx"
        st = add_docx_comment(src, out, 1, 4, 10, "新增批注", author="王五",
                              date="2026-12-19T10:00:00Z")
        self.assertEqual(st["commentId"], 1)
        self.assertEqual(st["commentCount"], 2)
        self.assertFalse(st["createdPart"])
        self.assertTrue(st["extended"])
        self.assertRegex(st["paraId"] or "", r"^[0-9A-F]{8}$")
        self.assertNotEqual(st["paraId"], "1111AAAA")

        with zipfile.ZipFile(out) as z:
            ex = z.read("word/commentsExtended.xml").decode("utf-8")
            rels = z.read("word/_rels/document.xml.rels").decode("utf-8")
            ct = z.read("[Content_Types].xml").decode("utf-8")
            cxml = z.read("word/comments.xml").decode("utf-8")
        self.assertEqual(ex.count("commentEx"), 2)
        self.assertIn(f'w15:paraId="{st["paraId"]}"', ex)
        self.assertIn('w15:paraId="1111AAAA"', ex)
        self.assertIn(f'w14:paraId="{st["paraId"]}"', cxml)
        # no duplicate relationships / content-types
        self.assertEqual(rels.count("relationships/comments\""), 1)
        self.assertEqual(rels.count("relationships/commentsExtended"), 1)
        self.assertEqual(ct.count('PartName="/word/comments.xml"'), 1)
        self.assertEqual(ct.count('PartName="/word/commentsExtended.xml"'), 1)

        recs, res = _comment_records(out)
        self.assertEqual([r["author"] for r in recs], ["李四", "王五"])
        self.assertEqual(recs[0]["note"], "原有批注")

    def test_existing_comments_without_extended_does_not_create_part(self):
        ann = [
            {"id": 4, "para": 0, "start": 0, "end": 2, "author": "甲", "note": "旧批注"},
        ]
        src = build_docx(self.tmp / "plain.docx", ["第一段", "第二段"], annotations=ann)
        out = self.tmp / "out.docx"
        st = add_docx_comment(src, out, 1, 0, 2, "新批注")
        self.assertEqual(st["commentId"], 5)
        self.assertFalse(st["extended"])
        self.assertIsNone(st["paraId"])
        with zipfile.ZipFile(out) as z:
            self.assertNotIn("word/commentsExtended.xml", z.namelist())
            rels = z.read("word/_rels/document.xml.rels").decode("utf-8")
        self.assertEqual(rels.count('Target="comments.xml"'), 1)
        self.assertEqual(len(_comments(out)), 2)

    def test_new_id_avoids_ids_used_only_by_body_markers(self):
        body = (
            '<w:p><w:commentRangeStart w:id="3"/><w:r><w:t>第一段</w:t></w:r>'
            '<w:commentRangeEnd w:id="3"/><w:r><w:commentReference w:id="3"/></w:r></w:p>'
            "<w:p><w:r><w:t>第二段</w:t></w:r></w:p>"
        )
        ann = [{"id": 3, "para": 0, "start": 0, "end": 2, "author": "甲", "note": "批"}]
        src = build_docx(self.tmp / "ids.docx", [], body_inner=body, annotations=ann)
        st = add_docx_comment(src, self.tmp / "out.docx", 1, 0, 2, "新增")
        self.assertEqual(st["commentId"], 4)
        self.assertEqual([c["id"] for c in _comments(self.tmp / "out.docx")], ["3", "4"])

    def test_errors(self):
        src = build_docx(self.tmp / "a.docx", ["第一段", "第二段"])
        out = self.tmp / "err.docx"
        cases = [
            ((0, 0, 2, ""), "批注内容不能为空"),
            ((0, 0, 2, "   \n "), "批注内容不能为空"),
            ((0, 0, 2, "x" * (MAX_NOTE_CHARS + 1)), "批注内容过长"),
            ((5, 0, 1, "x"), "段落序号超出范围"),
            ((-1, 0, 1, "x"), "段落序号超出范围"),
            ((0, 0, 99, "x"), "选区超出段落文字范围"),
            ((0, -1, 1, "x"), "选区超出段落文字范围"),
            ((0, 2, 2, "x"), "请先在预览中选中要批注的文字"),
            ((0, 2, 1, "x"), "请先在预览中选中要批注的文字"),
        ]
        for (p, s, e, note), expected in cases:
            with self.subTest(p=p, s=s, e=e):
                with self.assertRaises(ValueError) as cm:
                    add_docx_comment(src, out, p, s, e, note)
                self.assertIn(expected, str(cm.exception))
        self.assertFalse(out.exists())

    def test_whitespace_only_selection_and_non_int(self):
        src = build_docx(self.tmp / "a.docx", ["  第一段  "])
        out = self.tmp / "out.docx"
        with self.assertRaises(ValueError) as cm:
            add_docx_comment(src, out, 0, 0, 2, "意见")
        self.assertIn("仅包含空白字符", str(cm.exception))
        with self.assertRaises(ValueError) as cm:
            add_docx_comment(src, out, "x", 0, 1, "意见")
        self.assertIn("必须是整数", str(cm.exception))
        with self.assertRaises(ValueError) as cm:
            add_docx_comment(src, out, 0, "a", 1, "意见")
        self.assertIn("必须是整数", str(cm.exception))
        self.assertFalse(out.exists())

    def test_bad_packages(self):
        out = self.tmp / "out.docx"
        bad = self.tmp / "bad.docx"
        bad.write_bytes(b"not a zip")
        with self.assertRaises(ValueError) as cm:
            add_docx_comment(bad, out, 0, 0, 1, "意见")
        self.assertIn("不是有效的 Word 文档", str(cm.exception))

        empty = self.tmp / "empty.docx"
        with zipfile.ZipFile(empty, "w") as z:
            z.writestr("word/document.xml", f'<w:document xmlns:w="{W_NS}"><w:body/></w:document>')
        with self.assertRaises(ValueError) as cm:
            add_docx_comment(empty, out, 0, 0, 1, "意见")
        self.assertIn("段落序号超出范围", str(cm.exception))

        missing = self.tmp / "missing.docx"
        with zipfile.ZipFile(missing, "w") as z:
            z.writestr("hello.txt", "x")
        with self.assertRaises(ValueError) as cm:
            add_docx_comment(missing, out, 0, 0, 1, "意见")
        self.assertIn("缺少 word/document.xml", str(cm.exception))

        # a valid copy with comments part, then broken comments.xml in the copy
        ok_src = build_docx(self.tmp / "ok.docx", ["一段文字"])
        ok_out = self.tmp / "ok_out.docx"
        st = add_docx_comment(ok_src, ok_out, 0, 0, 1, "x")
        self.assertTrue(st["createdPart"])
        broken = self.tmp / "broken.docx"
        with zipfile.ZipFile(ok_out) as zin, zipfile.ZipFile(broken, "w") as zout:
            for n in zin.namelist():
                data = zin.read(n)
                if n == "word/comments.xml":
                    data = b"<w:comments"
                zout.writestr(n, data)
        with self.assertRaises(ValueError) as cm:
            add_docx_comment(broken, out, 0, 0, 1, "意见")
        self.assertIn("无法写入", str(cm.exception))

        not_docx = self.tmp / "a.txt"
        not_docx.write_text("hi", encoding="utf-8")
        with self.assertRaises(ValueError) as cm:
            add_docx_comment(not_docx, out, 0, 0, 1, "意见")
        self.assertIn("仅支持 .docx", str(cm.exception))


class CommentCopyNameCase(TempDirCase):
    def setUp(self):
        super().setUp()
        self._p = patch.object(app_module, "UPLOADS_DIR", self.tmp)
        self._p.start()
        self.addCleanup(self._p.stop)

    def test_next_name(self):
        self.assertEqual(app_module._next_comment_copy_name("合同"), "合同_批注.docx")
        (self.tmp / "合同_批注.docx").write_bytes(b"x")
        self.assertEqual(app_module._next_comment_copy_name("合同"), "合同_批注_2.docx")
        # adding on the already annotated copy keeps the original base name
        self.assertEqual(app_module._next_comment_copy_name("合同_批注"), "合同_批注_2.docx")
        (self.tmp / "合同_批注_2.docx").write_bytes(b"x")
        self.assertEqual(app_module._next_comment_copy_name("合同_批注"), "合同_批注_3.docx")
        self.assertEqual(app_module._next_comment_copy_name("合同_批注_2"), "合同_批注_3.docx")
        self.assertEqual(app_module._next_comment_copy_name("a_批注_9"), "a_批注.docx")
        self.assertEqual(app_module._next_comment_copy_name("审阅_批注稿"), "审阅_批注稿_批注.docx")


class ApiCommentCase(TempDirCase):
    def setUp(self):
        super().setUp()
        self.samples = self.tmp / "samples"
        self.uploads = self.tmp / "uploads"
        self.out = self.tmp / "output"
        for d in (self.samples, self.uploads, self.out):
            d.mkdir(parents=True, exist_ok=True)
        self.src = build_docx(
            self.uploads / "合同.docx",
            ["甲方应在合同签订后十日内支付首付款。", "乙方应在收到首付款后三十日内完成交付。"],
        )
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

    def _post(self, payload):
        return self.client.post("/api/docx/comment", json=payload)

    def test_add_comment_endpoint_and_copy_naming(self):
        r = self._post({"file": "合同.docx", "paragraph": 0, "start": 9, "end": 12,
                        "note": "期限建议改为十五日", "author": "张三"})
        self.assertEqual(r.status_code, 200)
        data = r.json()
        self.assertTrue(data["ok"])
        self.assertEqual(data["saved"], "合同_批注.docx")
        self.assertEqual(data["anchorText"], "十日内")
        self.assertEqual(data["author"], "张三")
        saved = self.uploads / "合同_批注.docx"
        self.assertTrue(saved.exists())

        # the copy shows up in the file list / extraction as a normal docx
        files = json.loads(self.client.get("/api/files").text)["files"]
        item = next(f for f in files if f["name"] == "合同_批注.docx")
        self.assertEqual(item["source"], "uploads")
        ext = self.client.get("/api/extract", params={"files": ["合同_批注.docx"]}).json()
        comments = [x for x in ext["records"] if x["locatorType"] == "comment"]
        self.assertEqual(len(comments), 1)
        self.assertEqual(comments[0]["anchorText"], "十日内")
        self.assertEqual(comments[0]["note"], "期限建议改为十五日")

        # adding another comment to the copy creates _2 instead of stacking _批注
        r2 = self._post({"file": "合同_批注.docx", "paragraph": 1, "start": 4, "end": 8,
                         "note": "交付期需确认", "author": "李四"})
        self.assertEqual(r2.status_code, 200)
        self.assertEqual(r2.json()["saved"], "合同_批注_2.docx")
        self.assertEqual(r2.json()["commentId"], 1)
        self.assertEqual(r2.json()["commentCount"], 2)

    def test_endpoint_validation(self):
        r = self._post({"file": "合同.docx", "paragraph": 0, "start": 0, "end": 2, "note": ""})
        self.assertEqual(r.status_code, 400)
        self.assertIn("批注内容不能为空", r.json()["detail"])

        r = self._post({"file": "不存在.docx", "paragraph": 0, "start": 0, "end": 2, "note": "x"})
        self.assertEqual(r.status_code, 404)
        self.assertIn("Word 文件不存在", r.json()["detail"])

        r = self._post({"file": "../合同.docx", "paragraph": 0, "start": 0, "end": 2, "note": "x"})
        self.assertEqual(r.status_code, 200)  # basename lookup stays inside uploads

        build_docx(self.uploads / "坏的.docx", ["y"])
        r = self._post({"file": "坏的.docx", "paragraph": 9, "start": 0, "end": 1, "note": "x"})
        self.assertEqual(r.status_code, 400)
        self.assertIn("段落序号超出范围", r.json()["detail"])
        # no partial copy is left behind after a failure
        self.assertEqual(sorted(p.name for p in self.uploads.glob("坏的*")), ["坏的.docx"])

        r = self._post({"file": "合同.docx", "paragraph": "a", "start": 0, "end": 1, "note": "x"})
        self.assertEqual(r.status_code, 400)
        self.assertIn("无效", r.json()["detail"])
        r = self._post({"file": "合同.docx", "paragraph": 0, "start": 0, "end": 1, "note": 123})
        self.assertEqual(r.status_code, 400)
        r = self._post({"file": "合同.docx", "paragraph": 0, "start": 0, "end": 1, "note": "x", "author": ["a"]})
        self.assertEqual(r.status_code, 400)
        r = self._post([1, 2])
        self.assertEqual(r.status_code, 400)
        r = self.client.post("/api/docx/comment", content=b"{bad json",
                             headers={"Content-Type": "application/json"})
        self.assertEqual(r.status_code, 400)

    def test_comment_on_sample_saves_copy_to_uploads(self):
        sample = build_docx(self.samples / "示例.docx", ["示例段落的文字"])
        r = self._post({"file": "示例.docx", "paragraph": 0, "start": 0, "end": 4, "note": "示例批注"})
        self.assertEqual(r.status_code, 200)
        saved = self.uploads / "示例_批注.docx"
        self.assertTrue(saved.exists())
        # sample stays untouched
        with zipfile.ZipFile(sample) as z:
            self.assertNotIn("word/comments.xml", z.namelist())
        self.assertEqual(_comments(saved)[0]["note"], "示例批注")


if __name__ == "__main__":
    unittest.main()
