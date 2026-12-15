"""Regression tests for the three extractors and shared colour helpers."""
from __future__ import annotations

import unittest

from _fixtures import (
    TempDirCase,
    make_docx,
    make_eddx,
    make_eddx_fallback,
    make_pdf,
)
from reviewhub.extractors import extract_file, is_red, normalize_color


class ColorHelpersTest(unittest.TestCase):
    def test_normalize_color(self):
        self.assertEqual(normalize_color("#ffffc0be"), "#ffc0be")
        self.assertEqual(normalize_color("FF0000"), "#ff0000")
        self.assertEqual(normalize_color("#ff0000"), "#ff0000")
        self.assertIsNone(normalize_color(None))
        self.assertIsNone(normalize_color(""))
        self.assertIsNone(normalize_color("red"))

    def test_is_red(self):
        self.assertTrue(is_red("#ff0000"))
        self.assertTrue(is_red("#c00000"))
        self.assertTrue(is_red("#e03030"))
        self.assertFalse(is_red("#191919"))
        self.assertFalse(is_red("#00b050"))
        self.assertFalse(is_red("#ff9900"))  # orange, too much green
        self.assertFalse(is_red(None))


class EddxExtractorTest(TempDirCase):
    def test_records_legend_and_marked_text(self):
        path = make_eddx(self.tmp / "demo.eddx")
        res = extract_file(path)

        self.assertEqual(res["type"], "eddx")
        self.assertEqual(res["pageCount"], 1)
        self.assertEqual(res["legend"]["1"]["source"], "file legend")

        by_id = {r["locator"]: r for r in res["records"]}
        # legend shapes (1-4) and the empty shape (13) are excluded
        self.assertEqual(set(by_id), {"10", "11", "12", "15"})

        manual = by_id["10"]
        self.assertEqual(manual["category"], "手动操作")
        self.assertEqual(manual["text"], "确认XXX信号出现；")
        self.assertEqual(manual["markedText"], "XXX")
        self.assertEqual(manual["markedColors"], ["#ff0000"])
        self.assertEqual(manual["marked"], [{"text": "XXX", "color": "#ff0000"}])
        self.assertEqual(manual["locatorType"], "shape")
        self.assertEqual(manual["page"], 1)
        self.assertAlmostEqual(manual["w"], 240.0)
        self.assertAlmostEqual(manual["h"], 56.0)

        self.assertEqual(by_id["11"]["category"], "备注信息")
        self.assertEqual(by_id["12"]["category"], "未分类")
        self.assertEqual(by_id["12"]["markedText"], "")

        # duplicate note text is NOT deduplicated for eddx shapes
        self.assertEqual(by_id["15"]["text"], "现场人员待命")
        self.assertEqual(by_id["11"]["text"], by_id["15"]["text"])
        for rec in res["records"]:
            self.assertEqual(rec["key"], f"{path.name}::{rec['page']}:{rec['locator']}")
            self.assertIsNone(rec["commentGroup"])
            self.assertEqual(rec["commentCount"], 1)
            self.assertEqual(rec["note"], "")
            self.assertEqual(rec["author"], "")

        shapes = {s["id"]: s for s in res["pages"][0]["shapes"]}
        self.assertTrue(shapes["1"]["isLegend"])
        self.assertTrue(shapes["2"]["isLegend"])
        self.assertFalse(shapes["10"]["isLegend"])

    def test_falls_back_to_builtin_legend(self):
        path = make_eddx_fallback(self.tmp / "fallback.eddx")
        res = extract_file(path)

        self.assertEqual(res["legend"]["1"]["source"], "built-in default")
        self.assertEqual(len(res["records"]), 1)
        self.assertEqual(res["records"][0]["category"], "自动动作")


class DocxExtractorTest(TempDirCase):
    def test_comments_red_text_and_preview_blocks(self):
        path = make_docx(self.tmp / "review.docx")
        res = extract_file(path)

        self.assertEqual(res["type"], "docx")
        self.assertEqual(res["pageCount"], 1)
        self.assertEqual(len(res["blocks"]), 5)

        heading = res["blocks"][0]
        self.assertEqual(heading["style"], "heading")
        self.assertEqual(heading["align"], "center")

        anchored = res["blocks"][1]
        self.assertEqual(anchored["runs"][0]["text"], "功能演示")
        self.assertEqual(anchored["runs"][0]["commentIds"], ["0"])
        self.assertEqual(anchored["runs"][0]["size"], 12.0)

        self.assertEqual(res["comments"]["0"]["locator"], "comment-0")
        self.assertEqual(res["comments"]["0"]["author"], "张三")

        reds = [r for r in res["records"] if r["locatorType"] == "red"]
        comments = [r for r in res["records"] if r["locatorType"] == "comment"]
        self.assertEqual(len(reds), 3)
        self.assertEqual(len(comments), 1)

        self.assertEqual([r["locator"] for r in reds], ["red-2-0", "red-2-1", "red-3-0"])
        self.assertEqual([r["markedText"] for r in reds], ["注意", "不得雷同。", "红1"])
        self.assertEqual(reds[0]["text"], "注意：不得雷同。")
        self.assertEqual(reds[0]["markedColors"], ["#ff0000"])
        self.assertEqual(reds[1]["markedColors"], ["#c00000"])
        # adjacent red runs "不得" + "雷同。" are merged into one marked span
        self.assertEqual(reds[1]["marked"], [{"text": "不得雷同。", "color": "#c00000"}])
        for rec in reds:
            self.assertEqual(rec["category"], "标红")
            self.assertEqual(rec["shapeType"], "标红文本")
            self.assertEqual(rec["note"], "")

        comment = comments[0]
        self.assertEqual(comment["locator"], "comment-0")
        self.assertEqual(comment["page"], 1)
        self.assertEqual(comment["category"], "批注")
        self.assertEqual(comment["text"], "功能演示请核对。")
        self.assertEqual(comment["note"], "请补充演示步骤")
        self.assertEqual(comment["author"], "张三")
        self.assertEqual(comment["commentDate"], "2026-12-15 10:00")
        self.assertEqual(comment["anchorText"], "功能演示")
        self.assertEqual(comment["markedText"], "")

        for rec in res["records"]:
            self.assertEqual(rec["key"], f"{path.name}::{rec['page']}:{rec['locator']}")


class PdfExtractorTest(TempDirCase):
    def test_annotations_red_text_and_page_render(self):
        from reviewhub.pdf_extract import _fmt_pdf_date, render_page_png

        path = make_pdf(self.tmp / "review.pdf")
        res = extract_file(path)

        self.assertEqual(res["type"], "pdf")
        self.assertEqual(res["pageCount"], 1)
        self.assertEqual(res["pdfPages"], [{"page": 1, "width": 595.0, "height": 842.0}])

        comments = [r for r in res["records"] if r["locatorType"] == "comment"]
        reds = [r for r in res["records"] if r["locatorType"] == "red"]
        self.assertEqual(len(comments), 1)
        self.assertEqual(len(reds), 1)

        comment = comments[0]
        self.assertTrue(comment["locator"].startswith("annot-"))
        self.assertEqual(comment["page"], 1)
        self.assertEqual(comment["shapeType"], "高亮批注")
        self.assertEqual(comment["category"], "批注")
        self.assertEqual(comment["note"], "请核对这一段")
        self.assertEqual(comment["author"], "李四")
        self.assertEqual(comment["anchorText"], "This is a normal line.")
        self.assertEqual(comment["text"], "This is a normal line.")
        self.assertEqual(len(comment["rects"]), 1)
        self.assertEqual(comment["commentGroup"], None)
        self.assertEqual(comment["commentCount"], 1)

        red = reds[0]
        self.assertEqual(red["locator"], "red-1-0")
        self.assertEqual(red["page"], 1)
        self.assertEqual(red["shapeType"], "标红文本")
        self.assertEqual(red["markedText"], "Attention red warning")
        self.assertEqual(red["markedColors"], ["#ff0000"])
        self.assertEqual(red["text"], "Attention red warning")
        self.assertEqual(red["author"], "")
        self.assertEqual(len(red["rects"]), 1)

        for rec in res["records"]:
            self.assertEqual(rec["key"], f"{path.name}::{rec['page']}:{rec['locator']}")

        png = render_page_png(path, 1, scale=1.0)
        self.assertTrue(png.startswith(b"\x89PNG\r\n\x1a\n"))
        with self.assertRaises(ValueError):
            render_page_png(path, 2, scale=1.0)

        self.assertEqual(_fmt_pdf_date("D:20261215220000+08'00'"), "2026-12-15 22:00")
        self.assertEqual(_fmt_pdf_date(""), "")
        self.assertEqual(_fmt_pdf_date("raw-date"), "raw-date")


class DispatcherTest(TempDirCase):
    def test_unsupported_extension_returns_placeholder(self):
        path = self.tmp / "notes.txt"
        path.write_text("x", encoding="utf-8")
        res = extract_file(path)
        self.assertTrue(res["unsupported"])
        self.assertEqual(res["records"], [])
        self.assertEqual(res["type"], "txt")


if __name__ == "__main__":
    unittest.main()
