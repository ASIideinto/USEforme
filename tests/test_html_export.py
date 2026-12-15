"""Regression tests for the offline single-file HTML workbench export."""
from __future__ import annotations

import base64
import io
import json
import re
import unittest
from pathlib import Path

from openpyxl import load_workbook

from _fixtures import TempDirCase, make_docx, make_docx_revisions, make_eddx, make_pdf
from reviewhub.compare import build_compare
from reviewhub.excel_export import save_workbook
from reviewhub.extractors import extract_file, group_duplicate_comments
from reviewhub.html_export import build_inline_data, render_html, save_static_workbench


class HtmlExportTest(TempDirCase):
    def _build_all(self):
        paths = [
            make_eddx(self.tmp / "图.eddx"),
            make_docx(self.tmp / "文档.docx"),
            make_docx_revisions(self.tmp / "修订.docx"),
            make_pdf(self.tmp / "说明.pdf"),
        ]
        results = [extract_file(p) for p in paths]
        records: list[dict] = []
        for res in results:
            records.extend(res["records"])
        group_duplicate_comments(records)
        local_paths = {res["file"]: str(p) for res, p in zip(results, paths)}
        files = [
            {
                "name": p.name,
                "ext": p.suffix.lower(),
                "size": p.stat().st_size,
                "mtime": int(p.stat().st_mtime),
                "source": "samples",
                "path": str(p),
            }
            for p in paths
        ]
        return results, records, files, local_paths

    def test_inline_data_contains_everything_frontend_needs(self):
        results, records, files, local_paths = self._build_all()
        xlsx = save_workbook(records, "http://127.0.0.1:8000", local_paths, self.tmp / "out")
        data = build_inline_data(
            results, records, files, base_url="http://127.0.0.1:8000",
            local_paths=local_paths, xlsx_path=xlsx,
        )
        self.assertEqual(data["mode"], "offline")
        self.assertEqual(len(data["records"]), len(records))
        self.assertEqual({f["name"] for f in data["files"]}, {f["name"] for f in files})
        self.assertTrue(all("path" not in f for f in data["files"]))
        self.assertEqual({s["name"] for s in data["summaries"]}, {r["file"] for r in results})
        # previews for all three formats
        by_name = {r["file"]: r for r in results}
        for name, res in by_name.items():
            self.assertIn(name, data["previews"])
            self.assertEqual(data["previews"][name]["type"], res.get("type"))
        # pdf pages rendered and embedded as data URLs
        pdf_name = next(r["file"] for r in results if r.get("type") == "pdf")
        self.assertIn(pdf_name, data["pdfImages"])
        img = data["pdfImages"][pdf_name]["1"]
        self.assertTrue(img.startswith("data:image/jpeg;base64,"))
        # embedded xlsx
        self.assertEqual(data["xlsx"]["name"], xlsx.name)
        self.assertTrue(data["xlsx"]["data"].startswith("data:application/vnd.openxmlformats"))

    def test_rendered_html_is_self_contained(self):
        results, records, files, local_paths = self._build_all()
        xlsx = save_workbook(records, "http://127.0.0.1:8000", local_paths, self.tmp / "out")
        out = save_static_workbench(
            results, records, files, self.tmp / "out",
            base_url="http://127.0.0.1:8000", local_paths=local_paths, xlsx_path=xlsx,
        )
        html = out.read_text(encoding="utf-8")
        self.assertTrue(html.startswith("<!DOCTYPE html>"))
        # no external asset references remain
        self.assertNotIn('href="/static/', html)
        self.assertNotIn('src="/static/', html)
        self.assertNotIn('src="/api/', html)
        self.assertIn("window.__INLINE__ = ", html)
        # payload is valid JSON and contains the review content
        m = re.search(r"window\.__INLINE__ = (.*?);</script>", html, re.S)
        self.assertIsNotNone(m)
        data = json.loads(m.group(1).replace("<\\/", "</"))
        self.assertEqual(len(data["records"]), len(records))
        self.assertIn("请补充演示步骤", html)
        self.assertIn("请核对这一段", html)
        self.assertIn("doc-rev", html)  # app.js revision styling still inlined
        self.assertIn("data:image/jpeg;base64,", html)
        self.assertIn("xlsx", data)

    def test_inline_payload_cannot_break_out_of_script_tag(self):
        html = render_html({
            "mode": "offline", "files": [], "summaries": [], "records": [],
            "previews": {}, "pdfImages": {},
            "note": "</script><script>alert(1)</script>",
        })
        self.assertNotIn("</script><script>alert(1)", html)
        self.assertIn("<\\/script>", html)
        self.assertEqual(html.count("window.__INLINE__ = "), 1)

    def test_compare_payload_is_embedded_and_ui_included(self):
        results, records, files, local_paths = self._build_all()
        compare = build_compare(results, records)
        data = build_inline_data(results, records, files, local_paths=local_paths, compare=compare)
        self.assertEqual(len(data["compare"]["files"]), 2)
        self.assertGreater(len(data["compare"]["rows"]), 0)
        out = save_static_workbench(
            results, records, files, self.tmp / "out",
            local_paths=local_paths, compare=compare,
        )
        html = out.read_text(encoding="utf-8")
        self.assertIn("btnCompare", html)
        self.assertIn("compareModal", html)
        self.assertIn('"sharedRows"', html)

    def test_output_filename_is_unique(self):
        results, records, files, local_paths = self._build_all()
        out_dir = self.tmp / "out"
        first = save_static_workbench(results, records, files, out_dir, local_paths=local_paths)
        second = save_static_workbench(results, records, files, out_dir, local_paths=local_paths)
        self.assertNotEqual(first, second)
        self.assertTrue(first.exists() and second.exists())
        self.assertTrue(first.name.startswith("审阅工作台_") and first.suffix == ".html")


    def test_redacted_snapshot_omits_local_paths(self):
        results, records, files, local_paths = self._build_all()
        xlsx = save_workbook(
            records, "http://127.0.0.1:8000", local_paths, self.tmp / "out", hide_paths=True,
        )
        data = build_inline_data(
            results, records, files, base_url="http://127.0.0.1:8000",
            local_paths=local_paths, xlsx_path=xlsx,
        )
        # local_paths are still used for PDF rendering, but never serialised
        self.assertNotIn(str(self.tmp), json.dumps(data, ensure_ascii=False))

        # embedded Excel has blank local-path column and no hyperlinks
        b64 = data["xlsx"]["data"].split(",", 1)[1]
        wb = load_workbook(io.BytesIO(base64.b64decode(b64)))
        ws = wb["明细"]
        for row in range(2, ws.max_row + 1):
            self.assertIn(ws[f"V{row}"].value, (None, ""), row)
            self.assertIsNone(ws[f"V{row}"].hyperlink, row)

        # PDF page images are still embedded in the redacted snapshot
        pdf_name = next(r["file"] for r in results if r.get("type") == "pdf")
        self.assertIn(pdf_name, data["pdfImages"])
        self.assertTrue(data["pdfImages"][pdf_name]["1"].startswith("data:image/jpeg;base64,"))


if __name__ == "__main__":
    unittest.main()
