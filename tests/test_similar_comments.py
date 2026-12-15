"""Regression tests for near-identical comment clustering (similarity layer)."""
from __future__ import annotations

import unittest
from pathlib import Path

from _fixtures import make_record
from reviewhub.excel_export import build_workbook
from reviewhub.extractors import (
    cluster_similar_comments,
    extract_file,
    group_duplicate_comments,
)

SAMPLE_DIR = Path(__file__).resolve().parents[1] / "samples" / "real"
DOCX_A = SAMPLE_DIR / "专业综合创新实验指导书.docx"
DOCX_B = SAMPLE_DIR / "专业综合创新实验指导书1.docx"
MISSING_NOTE = "本地真实样本不存在（samples/ 已 gitignore）"


class SimilarCommentTest(unittest.TestCase):
    def test_short_variants_with_same_context_merge(self):
        para = "组装 Arduino 智能小车，实现正常运行。"
        r1 = make_record(file="a.docx", locator="comment-0", note="运行太差", text=para, anchorText="常运行")
        r2 = make_record(file="b.docx", locator="comment-1", note="运行不好", text=para, anchorText="正常运行")
        r3 = make_record(file="a.docx", locator="comment-2", note="运行太差", text=para, anchorText="常运行")
        records = [r1, r2, r3]

        group_duplicate_comments(records)
        cluster_similar_comments(records)

        for rec in records:
            self.assertEqual(rec["similarGroup"], 1)
            self.assertEqual(rec["similarCount"], 3)
            self.assertEqual(rec["similarFiles"], ["a.docx", "b.docx"])
            self.assertEqual(rec["similarTexts"], ["运行不好", "运行太差"])

        # exact duplicate grouping is untouched by the similarity pass
        self.assertEqual(r1["commentGroup"], 1)
        self.assertEqual(r1["commentCount"], 2)
        self.assertIsNone(r2["commentGroup"])
        self.assertEqual(r2["commentCount"], 1)

    def test_negation_is_never_merged(self):
        para = "该段结论正确。"
        r1 = make_record(file="a.docx", locator="comment-0", note="同意", text=para)
        r2 = make_record(file="b.docx", locator="comment-1", note="不同意", text=para)
        r3 = make_record(file="a.docx", locator="comment-2", note="同意。", text=para)
        records = [r1, r2, r3]

        cluster_similar_comments(records)

        # "同意" / "同意。" normalise to the same phrase, yet neither may join "不同意"
        for rec in records:
            self.assertIsNone(rec["similarGroup"])
            self.assertEqual(rec["similarCount"], 0)

    def test_paraphrase_merges_across_different_contexts(self):
        r1 = make_record(
            file="a.docx", locator="comment-0", note="请补充实验数据并说明来源", text="实验方法。",
        )
        r2 = make_record(
            file="b.docx", locator="comment-1", note="请补充实验数据并注明来源", text="另外一段完全不同的正文内容。",
        )
        records = [r1, r2]

        cluster_similar_comments(records)

        self.assertEqual(r1["similarGroup"], 1)
        self.assertEqual(r2["similarGroup"], 1)
        self.assertEqual(r1["similarCount"], 2)
        self.assertEqual(r1["similarTexts"], ["请补充实验数据并注明来源", "请补充实验数据并说明来源"])

    def test_unrelated_comments_stay_separate_and_shapes_are_ignored(self):
        too_short = make_record(file="a.docx", locator="comment-0", note="好的", text="第一章引言")
        too_short2 = make_record(file="a.docx", locator="comment-1", note="收到", text="第一章引言")
        shape = make_record(
            file="a.eddx", locator="126", locatorType="shape", shapeType="Shape",
            category="手动操作", note="好的", text="确认XXX信号出现；",
        )
        records = [too_short, too_short2, shape]

        cluster_similar_comments(records)

        for rec in records:
            self.assertIsNone(rec["similarGroup"])
            self.assertEqual(rec["similarCount"], 0)
            self.assertNotIn("similarFiles", rec)
            self.assertNotIn("similarTexts", rec)
        self.assertEqual(shape["note"], "好的")

    def test_frequency_ranking_puts_biggest_cluster_first(self):
        a = make_record(file="a.docx", locator="comment-0", note="需要修改", text="段落一内容")
        b = make_record(file="b.docx", locator="comment-1", note="需要修改", text="段落一内容")
        c = make_record(file="c.docx", locator="comment-2", note="需要修订", text="段落一内容")
        d = make_record(file="a.docx", locator="comment-3", note="建议补充案例", text="段落二内容")
        e = make_record(file="b.docx", locator="comment-4", note="建议补充案例并给出细节", text="段落二内容")
        records = [d, e, a, b, c]  # deliberately not in frequency order

        cluster_similar_comments(records)

        self.assertEqual({a["similarGroup"], b["similarGroup"], c["similarGroup"]}, {1})
        self.assertEqual(a["similarCount"], 3)
        self.assertEqual({d["similarGroup"], e["similarGroup"]}, {2})
        self.assertEqual(d["similarCount"], 2)
        self.assertEqual(d["similarTexts"], ["建议补充案例", "建议补充案例并给出细节"])

    def test_resets_stale_fields_on_every_record(self):
        stale_comment = make_record(
            file="a.docx", locator="comment-0", note="独立批注",
            similarGroup=5, similarCount=9, similarFiles=["x.docx"], similarTexts=["旧表述"],
        )
        stale_shape = make_record(
            file="a.eddx", locator="1", locatorType="shape",
            similarGroup=3, similarCount=4, similarFiles=["y.eddx"], similarTexts=["图形文本"],
        )
        records = [stale_comment, stale_shape]

        cluster_similar_comments(records)

        for rec in records:
            self.assertIsNone(rec["similarGroup"])
            self.assertEqual(rec["similarCount"], 0)
            self.assertNotIn("similarFiles", rec)
            self.assertNotIn("similarTexts", rec)

    def test_empty_and_single_record_inputs(self):
        records: list[dict] = []
        cluster_similar_comments(records)
        self.assertEqual(records, [])

        only = make_record(file="a.docx", locator="comment-0", note="唯一批注")
        cluster_similar_comments([only])
        self.assertIsNone(only["similarGroup"])
        self.assertEqual(only["similarCount"], 0)

    def test_strictness_levels_control_merging(self):
        # "补充参考文献" / "增加参考文献" -> body sim 0.667
        # strict(0.72) does NOT merge; loose(0.52) merges. Contexts differ so the
        # context-rescue path (>=0.6 floor) cannot pull them together either.
        s1 = make_record(file="a.docx", locator="comment-2", note="补充参考文献", text="第一章引言")
        s2 = make_record(file="b.docx", locator="comment-3", note="增加参考文献", text="另一段完全不同的正文")

        strict_recs = [s1, s2]
        cluster_similar_comments(strict_recs, level="strict")
        self.assertIsNone(strict_recs[0]["similarGroup"])
        self.assertIsNone(strict_recs[1]["similarGroup"])

        loose_recs = [s1, s2]
        cluster_similar_comments(loose_recs, level="loose")
        self.assertEqual(loose_recs[0]["similarGroup"], 1)
        self.assertEqual(loose_recs[1]["similarGroup"], 1)

    def test_unknown_level_falls_back_to_standard(self):
        para = "组装 Arduino 智能小车，实现正常运行。"
        r1 = make_record(file="a.docx", locator="comment-0", note="运行太差", text=para)
        r2 = make_record(file="b.docx", locator="comment-1", note="运行不好", text=para)
        records = [r1, r2]
        cluster_similar_comments(records, level="bogus")
        # standard behaviour: the short-variant pair still clusters via context rescue
        self.assertEqual(r1["similarGroup"], 1)
        self.assertEqual(r2["similarGroup"], 1)


class SimilarCommentExcelTest(unittest.TestCase):
    def test_detail_column_and_stats_block(self):
        para = "组装 Arduino 智能小车，实现正常运行。"
        r1 = make_record(file="a.docx", locator="comment-0", note="运行太差", text=para, author="张三")
        r2 = make_record(file="b.docx", locator="comment-1", note="运行不好", text=para, author="李四")
        records = [r1, r2]
        cluster_similar_comments(records)

        wb = build_workbook(records, "http://127.0.0.1:8000")
        ws = wb["明细"]
        self.assertEqual(ws["P1"].value, "相似批注")
        self.assertEqual(ws["P2"].value, "相似组S1 ×2（2种表述）")
        self.assertEqual(ws["P3"].value, "相似组S1 ×2（2种表述）")

        rows = [[c.value for c in row] for row in wb["统计"].iter_rows()]
        idx = next(
            i for i, row in enumerate(rows)
            if row and "批注相似聚类（近似表述归组，按出现次数排序）" in row
        )
        self.assertEqual(
            rows[idx + 1][:6],
            ["相似组", "代表文案", "出现次数", "批注人", "全部表述", "涉及文件"],
        )
        detail = rows[idx + 2][:6]
        self.assertEqual(detail[0], "相似组S1")
        self.assertIn(detail[1], ("运行太差", "运行不好"))
        self.assertEqual(detail[2], 2)
        self.assertEqual(detail[3], "张三、李四")
        self.assertEqual(detail[4], "运行不好 / 运行太差")
        self.assertEqual(set(detail[5].split("、")), {"a.docx", "b.docx"})

    def test_stats_reports_no_similar_comments(self):
        rec = make_record(file="a.docx", locator="comment-0", note="独立批注", author="张三")
        wb = build_workbook([rec], "http://127.0.0.1:8000")
        values = [c.value for row in wb["统计"].iter_rows() for c in row if c.value is not None]
        self.assertIn("（无相似批注）", values)
        self.assertIn("（无重复批注）", values)


class RealSampleSimilarCommentTest(unittest.TestCase):
    @unittest.skipUnless(DOCX_A.is_file() and DOCX_B.is_file(), MISSING_NOTE)
    def test_real_pair_short_variants_cluster(self):
        records: list[dict] = []
        for path in (DOCX_A, DOCX_B):
            records.extend(extract_file(path)["records"])
        group_duplicate_comments(records)
        cluster_similar_comments(records)

        by_note = {r["note"]: r for r in records if r["locatorType"] == "comment"}
        self.assertEqual(by_note["运行太差"]["similarGroup"], by_note["运行不好"]["similarGroup"])
        self.assertEqual(by_note["运行太差"]["similarCount"], 2)
        self.assertEqual(by_note["运行太差"]["similarTexts"], ["运行不好", "运行太差"])

        # exact duplicates keep their commentGroup but are not a similarity cluster
        self.assertEqual(by_note["完成太少"]["commentGroup"], 1)
        self.assertIsNone(by_note["完成太少"]["similarGroup"])


if __name__ == "__main__":
    unittest.main()
