"""Optional regression tests against the local real samples.

``samples/`` is gitignored, so these tests are skipped automatically when the
samples are not present (fresh clone / CI). On the author's machine they guard
the exact counts produced for the four review samples.
"""
from __future__ import annotations

import unittest
from collections import Counter
from pathlib import Path

from reviewhub.extractors import extract_file, group_duplicate_comments

SAMPLE_DIR = Path(__file__).resolve().parents[1] / "samples" / "real"
EDDX = SAMPLE_DIR / "飞行器启动流程图.eddx"
DOCX_A = SAMPLE_DIR / "专业综合创新实验指导书.docx"
DOCX_B = SAMPLE_DIR / "专业综合创新实验指导书1.docx"
DOCX_REV = SAMPLE_DIR / "专业综合创新实验指导书_修订版.docx"
PDF = SAMPLE_DIR / "专业综合创新实验指导书.pdf"
MISSING_NOTE = "本地真实样本不存在（samples/ 已 gitignore）"


class RealEddxSampleTest(unittest.TestCase):
    @unittest.skipUnless(EDDX.is_file(), MISSING_NOTE)
    def test_eddx_baseline(self):
        res = extract_file(EDDX)
        records = res["records"]

        self.assertEqual(res["type"], "eddx")
        self.assertEqual(res["pageCount"], 1)
        self.assertEqual(len(records), 44)
        self.assertEqual(
            dict(Counter(r["category"] for r in records)),
            {
                "未分类": 1,
                "前提条件确认": 3,
                "主要阶段名称": 4,
                "手动操作": 21,
                "启动过程中小阶段名称": 4,
                "自动动作": 6,
                "备注信息": 5,
            },
        )

        marked = {r["locator"]: r for r in records if r["marked"]}
        self.assertEqual(set(marked), {"126", "152"})
        self.assertEqual(marked["126"]["markedText"], "XXX")
        self.assertEqual(marked["152"]["markedText"], "前置设备A启动")
        self.assertEqual(marked["126"]["markedColors"], ["#ff0000"])

        # duplicate shape texts are both kept and never treated as duplicate comments
        dup_notes = [r for r in records if r["text"] == "现场人员待命"]
        self.assertEqual(len(dup_notes), 2)
        for rec in records:
            self.assertEqual(rec["locatorType"], "shape")
            self.assertIsNone(rec["commentGroup"])
            self.assertEqual(rec["commentCount"], 1)


class RealDocxSampleTest(unittest.TestCase):
    @unittest.skipUnless(DOCX_A.is_file(), MISSING_NOTE)
    def test_first_docx_baseline(self):
        res = extract_file(DOCX_A)
        recs = res["records"]
        self.assertEqual(res["type"], "docx")
        self.assertEqual(len(recs), 5)

        comments = [r for r in recs if r["locatorType"] == "comment"]
        reds = [r for r in recs if r["locatorType"] == "red"]
        self.assertEqual(len(comments), 3)
        self.assertEqual(len(reds), 2)
        self.assertEqual({r["author"] for r in comments}, {"炼光"})
        self.assertEqual({r["note"] for r in comments}, {"运行太差", "完成太少", "请完整说明状况"})
        self.assertEqual(
            [r["markedText"] for r in reds],
            ["注意", "注意：组内实验报告不能雷同。"],
        )
        self.assertEqual(
            [(r["locator"], r["anchorText"]) for r in comments],
            [("comment-0", "常运行"), ("comment-1", "做考核要求"), ("comment-2", "逆时针调")],
        )

    @unittest.skipUnless(DOCX_B.is_file(), MISSING_NOTE)
    def test_second_docx_baseline(self):
        res = extract_file(DOCX_B)
        recs = res["records"]
        self.assertEqual(len(recs), 7)

        comments = [r for r in recs if r["locatorType"] == "comment"]
        reds = [r for r in recs if r["locatorType"] == "red"]
        self.assertEqual(len(comments), 5)
        self.assertEqual(len(reds), 2)
        self.assertEqual({r["author"] for r in comments}, {"WPS_1776688026"})
        self.assertEqual(
            {r["note"] for r in comments},
            {"运行不好", "怒刚刚", "安装", "完成太少", "shiww"},
        )
        self.assertEqual(
            [r["markedText"] for r in reds],
            ["注意", "注意：组内实验报告不能雷同。"],
        )


class RealRevisionSampleTest(unittest.TestCase):
    @unittest.skipUnless(DOCX_REV.is_file(), MISSING_NOTE)
    def test_revision_docx_baseline(self):
        res = extract_file(DOCX_REV)
        recs = res["records"]
        self.assertEqual(res["type"], "docx")
        self.assertEqual(len(recs), 9)

        revs = [r for r in recs if r["locatorType"] == "revision"]
        reds = [r for r in recs if r["locatorType"] == "red"]
        comments = [r for r in recs if r["locatorType"] == "comment"]
        self.assertEqual(len(revs), 7)
        self.assertEqual(len(reds), 1)
        self.assertEqual(len(comments), 1)

        self.assertEqual(
            [(r["locator"], r["category"], r["revisionText"]) for r in revs],
            [
                ("rev-4-0", "修订-删除", "实验报告不得抄袭。"),
                ("rev-4-1", "修订-插入", "实验报告须独立完成，并附原始数据记录与误差分析。"),
                ("rev-5-0", "修订-插入", "设计、搭建、"),
                ("rev-5-1", "修订-删除", "不超过两人"),
                ("rev-5-2", "修订-插入", "不超过三人"),
                ("rev-8-0", "修订-插入", "其中实验报告须附签到表。"),
                ("rev-10-0", "修订-删除", "逾期提交者按零分处理。"),
            ],
        )
        self.assertEqual({r["author"] for r in revs}, {"张老师", "李工"})
        self.assertEqual(revs[0]["commentDate"], "2026-12-16 09:15")
        # deleted text disappears from the final paragraph text
        self.assertEqual(revs[0]["text"], "实验报告须独立完成，并附原始数据记录与误差分析。")
        self.assertEqual(revs[1]["text"], "实验报告须独立完成，并附原始数据记录与误差分析。")
        self.assertEqual(
            revs[2]["text"],
            "实验分为设计、搭建、调试三个环节，每组人数不超过三人。",
        )
        self.assertEqual(revs[6]["text"], "实验成绩按优秀、良好、合格、不合格四级记载。")

        self.assertEqual(reds[0]["markedText"], "注意：")
        self.assertEqual(reds[0]["text"], "注意：组内实验报告不能雷同。")
        self.assertEqual(comments[0]["author"], "王主任")
        self.assertEqual(comments[0]["anchorText"], "不能雷同")


class RealPdfSampleTest(unittest.TestCase):
    @unittest.skipUnless(PDF.is_file(), MISSING_NOTE)
    def test_pdf_baseline(self):
        res = extract_file(PDF)
        recs = res["records"]
        self.assertEqual(res["type"], "pdf")
        self.assertEqual(res["pageCount"], 6)
        self.assertEqual(len(recs), 5)

        comments = {r["locator"]: r for r in recs if r["locatorType"] == "comment"}
        reds = [r for r in recs if r["locatorType"] == "red"]
        self.assertEqual(set(comments), {"annot-101", "annot-109", "annot-116"})
        self.assertEqual(len(reds), 2)
        self.assertEqual({r["author"] for r in comments.values()}, {"WPS_1776688026"})
        self.assertEqual(
            [r["markedText"] for r in reds],
            ["注意", "注意：组内实验报告不能雷同。"],
        )

        self.assertEqual(
            [(comments[k]["page"], comments[k]["note"], comments[k]["anchorText"]) for k in ("annot-101", "annot-109", "annot-116")],
            [(2, "qqqq", "功能演示"), (3, "wqq", "Arduino IDE"), (3, "嗡嗡嗡", "体步")],
        )


class RealCrossFileDuplicateTest(unittest.TestCase):
    @unittest.skipUnless(DOCX_A.is_file() and DOCX_B.is_file(), MISSING_NOTE)
    def test_duplicate_comments_across_files(self):
        sources = [DOCX_A, DOCX_B]
        if PDF.is_file():
            sources.append(PDF)
        records = []
        for path in sources:
            records.extend(extract_file(path)["records"])
        group_duplicate_comments(records)

        grouped = [r for r in records if r.get("commentGroup")]
        self.assertEqual(len(grouped), 2)
        for rec in grouped:
            self.assertEqual(rec["note"], "完成太少")
            self.assertEqual(rec["commentGroup"], 1)
            self.assertEqual(rec["commentCount"], 2)
            self.assertEqual(set(rec["commentFiles"]), {DOCX_A.name, DOCX_B.name})

        for rec in records:
            if rec["locatorType"] != "comment":
                self.assertIsNone(rec["commentGroup"])
                self.assertEqual(rec["commentCount"], 1)


if __name__ == "__main__":
    unittest.main()
