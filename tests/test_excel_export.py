"""Regression tests for the Excel export (headers, hyperlinks, duplicate summary)."""
from __future__ import annotations

import unittest
from pathlib import Path
from urllib.parse import quote

from openpyxl import load_workbook

from _fixtures import TempDirCase, make_record
from reviewhub.excel_export import HEADERS, build_workbook, save_workbook


class ExcelExportTest(TempDirCase):
    def _records(self) -> list[dict]:
        a = make_record(
            file="专业指导书.docx", locator="comment-0", text="做考核要求",
            note="完成太少", author="张三", commentDate="2026-12-15 10:00",
            anchorText="做考核要求", commentGroup=1, commentCount=2,
        )
        d = make_record(
            file="b.pdf", page=2, locator="annot-9", shapeType="高亮批注",
            text="功能演示", note="完成太少", author="张三",
            commentGroup=1, commentCount=2,
        )
        b = make_record(
            file="b.pdf", page=2, locator="red-1-0", locatorType="red",
            shapeType="标红文本", category="标红", text="注意：不得雷同。",
            marked=[{"text": "注意", "color": "#ff0000"}],
            markedText="注意", markedColors=["#ff0000"],
        )
        c = make_record(
            file="c.eddx", locator="126", locatorType="shape", shapeType="Shape",
            category="手动操作", text="确认XXX信号出现；",
            marked=[{"text": "XXX", "color": "#ff0000"}],
            markedText="XXX", markedColors=["#ff0000"],
            commentGroup=9, commentCount=5,  # stale values must be ignored for shapes
        )
        rev = make_record(
            file="a.docx", locator="rev-2-0", locatorType="revision", shapeType="修订",
            category="修订-插入", text="最终文本", revisionText="新增内容",
            revisionType="insert", author="王五", commentDate="2026-12-16 09:00",
        )
        return [a, d, b, c, rev]

    def test_workbook_layout_links_and_duplicate_summary(self):
        records = self._records()
        local = self.tmp / "专业指导书.docx"
        local.write_text("placeholder", encoding="utf-8")

        out = save_workbook(
            records, "http://127.0.0.1:8000/", {records[0]["file"]: str(local)}, self.tmp / "out"
        )
        self.assertTrue(out.exists())
        self.assertRegex(out.name, r"^审阅汇总_\d{8}_\d{6}\.xlsx$")

        second = save_workbook(records, "http://127.0.0.1:8000/", None, self.tmp / "out")
        self.assertNotEqual(second, out)
        self.assertTrue(second.exists())
        self.assertRegex(second.name, r"^审阅汇总_\d{8}_\d{6}(_\d+)?\.xlsx$")

        wb = load_workbook(out)
        self.assertEqual(wb.sheetnames, ["明细", "统计"])
        ws = wb["明细"]

        # header row 1 intact, 21 columns, one row per record
        self.assertEqual(
            [ws.cell(row=1, column=i).value for i in range(1, ws.max_column + 1)],
            [h for h, _ in HEADERS],
        )
        self.assertEqual(ws.max_row, 6)
        self.assertEqual(ws.max_column, 22)
        self.assertEqual(ws["A1"].value, "序号")
        self.assertEqual(ws["N1"].value, "修订内容")
        self.assertEqual(ws.auto_filter.ref, "A1:V6")

        base = "http://127.0.0.1:8000"
        # row 2: comment with duplicate group
        expected = [
            ("A", 1), ("B", "专业指导书.docx"), ("C", 1), ("D", "comment-0"),
            ("E", "批注"), ("F", "批注"), ("G", "做考核要求"),
            ("J", "完成太少"), ("K", "张三"), ("L", "2026-12-15 10:00"),
            ("M", "做考核要求"), ("O", "组1 ×2"), ("U", "跳转到工作台"),
            ("V", str(local)),
        ]
        for col, value in expected:
            self.assertEqual(ws[f"{col}2"].value, value, col)
        self.assertIn(ws["H2"].value, (None, ""))
        self.assertIn(ws["I2"].value, (None, ""))
        self.assertIn(ws["N2"].value, (None, ""))
        self.assertIn(ws["P2"].value, (None, ""))
        self.assertEqual(
            ws["U2"].hyperlink.target,
            f"{base}/view?file={quote(records[0]['file'], safe='')}&page=1&shape=comment-0",
        )
        self.assertEqual(ws["V2"].hyperlink.target, Path(local).resolve().as_uri())

        # row 3: second comment in the same duplicate group
        self.assertEqual(ws["B3"].value, "b.pdf")
        self.assertEqual(ws["D3"].value, "annot-9")
        self.assertEqual(ws["O3"].value, "组1 ×2")
        self.assertTrue(ws["U3"].hyperlink.target.endswith("&page=2&shape=annot-9"))

        # row 4: red text
        self.assertEqual(ws["D4"].value, "red-1-0")
        self.assertEqual(ws["F4"].value, "标红")
        self.assertEqual(ws["H4"].value, "注意")
        self.assertEqual(ws["I4"].value, "#ff0000")
        self.assertIn(ws["O4"].value, (None, ""))
        self.assertIn(ws["J4"].value, (None, ""))
        self.assertTrue(ws["H4"].font.bold)
        self.assertIn("C00000", ws["H4"].font.color.rgb)
        self.assertTrue(ws["U4"].hyperlink.target.endswith("&page=2&shape=red-1-0"))

        # row 5: shape record never shows a duplicate badge
        self.assertEqual(ws["B5"].value, "c.eddx")
        self.assertEqual(ws["D5"].value, "126")
        self.assertIn(ws["O5"].value, (None, ""))
        self.assertIn(ws["N5"].value, (None, ""))

        # row 6: Word revision (insert) - content in 修订内容, author/date shared columns
        self.assertEqual(ws["E6"].value, "修订")
        self.assertEqual(ws["F6"].value, "修订-插入")
        self.assertEqual(ws["K6"].value, "王五")
        self.assertEqual(ws["L6"].value, "2026-12-16 09:00")
        self.assertEqual(ws["N6"].value, "新增内容")
        self.assertIn("1D4ED8", ws["N6"].font.color.rgb)
        self.assertIn(ws["O6"].value, (None, ""))
        self.assertTrue(ws["U6"].hyperlink.target.endswith("&page=1&shape=rev-2-0"))

        # ---- statistics sheet ----
        st = wb["统计"]
        rows = [[c.value for c in row] for row in st.iter_rows()]
        self.assertIn("其中含标红", rows[0])
        title_idx = next(
            i for i, row in enumerate(rows) if "批注重复汇总（仅批注文案）" in row
        )
        self.assertEqual(
            rows[title_idx + 1][:5],
            ["重复组", "批注内容", "出现次数", "批注人", "涉及文件"],
        )
        dup_row = rows[title_idx + 2][:5]
        self.assertEqual(dup_row[:4], ["组1", "完成太少", 2, "张三"])
        self.assertEqual(set(dup_row[4].split("、")), {"专业指导书.docx", "b.pdf"})

        rev_idx = next(
            i for i, row in enumerate(rows) if "Word 修订汇总（按修订人）" in row
        )
        self.assertEqual(rows[rev_idx + 1][:4], ["修订人", "插入", "删除", "合计"])
        self.assertEqual(rows[rev_idx + 2][:4], ["王五", 1, 0, 1])

    def test_redact_hides_local_paths(self):
        records = self._records()
        local = self.tmp / "专业指导书.docx"
        local.write_text("placeholder", encoding="utf-8")

        out = save_workbook(
            records,
            "http://127.0.0.1:8000/",
            {records[0]["file"]: str(local)},
            self.tmp / "out",
            hide_paths=True,
        )
        wb = load_workbook(out)
        ws = wb["明细"]
        self.assertEqual(ws["V1"].value, "本地文件路径")
        for row in range(2, 7):
            self.assertIn(ws[f"V{row}"].value, (None, ""), row)
            self.assertIsNone(ws[f"V{row}"].hyperlink, row)
        # workbench jump links are not local filesystem paths and stay intact
        self.assertIsNotNone(ws["U2"].hyperlink)
        self.assertIn("/view?file=", ws["U2"].hyperlink.target)

        # default (non-redacted) export still carries the local path hyperlink
        plain = load_workbook(
            save_workbook(
                records,
                "http://127.0.0.1:8000/",
                {records[0]["file"]: str(local)},
                self.tmp / "out",
            )
        )["明细"]
        self.assertEqual(plain["V2"].value, str(local))
        self.assertEqual(plain["V2"].hyperlink.target, Path(local).resolve().as_uri())

    def test_empty_records_workbook(self):
        wb = build_workbook([], "http://127.0.0.1:8000")
        ws = wb["明细"]
        self.assertEqual(ws.max_row, 1)
        self.assertEqual(ws.max_column, len(HEADERS))
        self.assertIsNone(ws.auto_filter.ref)
        st = wb["统计"]
        values = [c.value for row in st.iter_rows() for c in row if c.value is not None]
        self.assertIn("（无重复批注）", values)


if __name__ == "__main__":
    unittest.main()
