"""Tests for EDDX classification features: confidence marking, legend sharing,
category templates and copying categories across files."""
from __future__ import annotations

import unittest
from pathlib import Path
from unittest.mock import patch

from fastapi.testclient import TestClient

import app as app_module
from _fixtures import (
    TempDirCase,
    _shape_xml,
    _write_eddx,
    make_eddx,
    make_eddx_fallback,
)
from reviewhub.extractors import LOW_CONFIDENCE_SOURCES, apply_shared_legend, extract_file


def make_eddx_near(path: Path) -> Path:
    """Legend swatch #ffc0be, node fill slightly drifted (#ffc2c0) -> fuzzy match."""
    shapes = [
        _shape_xml(1, paragraphs=[[("：手动操作", "#191919")]], x=200, y=10, w=120, h=20),
        _shape_xml(2, fill="#ffffc0be", x=150, y=10, w=30, h=20),
        _shape_xml(
            10, fill="#ffffc2c0", line="#ff101843", x=100, y=200, w=240, h=56,
            paragraphs=[[("近似色节点", "#191919")]],
        ),
    ]
    return _write_eddx(path, shapes)


def make_eddx_plain(path: Path, shapes: list[dict]) -> Path:
    """eddx with NO legend: each shape dict -> {id, fill, text}."""
    xml = []
    for i, s in enumerate(shapes):
        xml.append(_shape_xml(
            str(s["id"]), fill=s.get("fill"), line=s.get("line"),
            x=100 + i * 20, y=200 + i * 60, w=160, h=40,
            paragraphs=[[(s.get("text", "节点"), "#191919")]],
        ))
    return _write_eddx(path, xml)


def make_eddx_custom_legend(path: Path) -> Path:
    """eddx with its own legend mapping green fill -> 特殊阶段."""
    shapes = [
        _shape_xml(1, paragraphs=[[("：特殊阶段", "#191919")]], x=200, y=10, w=120, h=20),
        _shape_xml(2, fill="#ff00ff00", x=150, y=10, w=30, h=20),
        _shape_xml(
            10, fill="#ff00ff00", line="#ff101843", x=100, y=200, w=240, h=56,
            paragraphs=[[("阶段节点", "#191919")]],
        ),
    ]
    return _write_eddx(path, shapes)


class ConfidenceCase(TempDirCase):
    def test_file_legend_is_high_confidence(self):
        res = extract_file(make_eddx(self.tmp / "c.eddx"))
        shapes = {s["id"]: s for s in res["pages"][0]["shapes"]}
        self.assertEqual(shapes["10"]["category"], "手动操作")
        self.assertEqual(shapes["10"]["categorySource"], "legend")
        self.assertEqual(shapes["12"]["categorySource"], "none")
        rec = next(r for r in res["records"] if r["locator"] == "10")
        self.assertEqual(rec["categorySource"], "legend")

    def test_near_color_is_low_confidence(self):
        res = extract_file(make_eddx_near(self.tmp / "n.eddx"))
        shape = next(s for s in res["pages"][0]["shapes"] if s["id"] == "10")
        self.assertEqual(shape["category"], "手动操作")
        self.assertEqual(shape["categorySource"], "near")
        self.assertIn(shape["categorySource"], LOW_CONFIDENCE_SOURCES)
        rec = next(r for r in res["records"] if r["locator"] == "10")
        self.assertEqual(rec["categorySource"], "near")

    def test_builtin_fallback_is_low_confidence(self):
        res = extract_file(make_eddx_fallback(self.tmp / "f.eddx"))
        shape = next(s for s in res["pages"][0]["shapes"] if s["id"] == "20")
        self.assertEqual(shape["category"], "自动动作")
        self.assertEqual(shape["categorySource"], "default")
        self.assertIn("default", LOW_CONFIDENCE_SOURCES)
        rec = res["records"][0]
        self.assertEqual(rec["categorySource"], "default")

    def test_apply_shared_legend_updates_shapes_records_and_meta(self):
        res = extract_file(make_eddx_plain(self.tmp / "p.eddx", [
            {"id": 30, "fill": "#ff00ff00", "text": "阶段节点"},
            {"id": 31, "fill": "#ff123456", "text": "其他节点"},
        ]))
        self.assertEqual(res["records"][0]["category"], "未分类")
        changed = apply_shared_legend(
            res, {"#00ff00|": "特殊阶段"}, source_files=["legend.eddx"]
        )
        self.assertEqual(changed, 1)
        shapes = {s["id"]: s for s in res["pages"][0]["shapes"]}
        self.assertEqual(shapes["30"]["category"], "特殊阶段")
        self.assertEqual(shapes["30"]["categorySource"], "shared")
        self.assertEqual(shapes["31"]["category"], "")
        self.assertEqual(shapes["31"]["categorySource"], "none")
        info = res["legend"]["1"]
        self.assertEqual(info["source"], "shared legend")
        self.assertEqual(info["sharedFrom"], ["legend.eddx"])
        rec = next(r for r in res["records"] if r["locator"] == "30")
        self.assertEqual(rec["category"], "特殊阶段")
        self.assertEqual(rec["categorySource"], "shared")
        other = next(r for r in res["records"] if r["locator"] == "31")
        self.assertEqual(other["category"], "未分类")

    def test_apply_shared_legend_skips_file_with_own_legend(self):
        res = extract_file(make_eddx_custom_legend(self.tmp / "own.eddx"))
        changed = apply_shared_legend(res, {"#00ff00|": "被覆盖"})
        self.assertEqual(changed, 0)
        shape = next(s for s in res["pages"][0]["shapes"] if s["id"] == "10")
        self.assertEqual(shape["category"], "特殊阶段")


class _ApiBase(TempDirCase):
    def setUp(self):
        super().setUp()
        self.samples = self.tmp / "samples"
        self.uploads = self.tmp / "uploads"
        self.out = self.tmp / "output"
        for d in (self.samples, self.uploads, self.out):
            d.mkdir(parents=True, exist_ok=True)
        self._patches = [
            patch.object(app_module, "SAMPLES_DIR", self.samples),
            patch.object(app_module, "UPLOADS_DIR", self.uploads),
            patch.object(app_module, "OUTPUT_DIR", self.out),
            patch.object(app_module, "CLASSIFICATIONS_FILE", self.tmp / "classifications.json"),
            patch.object(app_module, "CATEGORY_TEMPLATES_FILE", self.tmp / "category_templates.json"),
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

    def _shape_rec(self, file: str, locator: str):
        r = self.client.get("/api/extract?files=" + file)
        self.assertEqual(r.status_code, 200)
        return next(
            x for x in r.json()["records"]
            if x["locator"] == locator and x["locatorType"] == "shape"
        )


class SharedLegendApiCase(_ApiBase):
    def test_sibling_legend_shared_with_plain_eddx(self):
        make_eddx_custom_legend(self.samples / "legend.eddx")
        make_eddx_plain(self.samples / "plain.eddx", [
            {"id": 30, "fill": "#ff00ff00", "text": "阶段节点"},
        ])
        rec = self._shape_rec("plain.eddx", "30")
        self.assertEqual(rec["category"], "特殊阶段")
        self.assertEqual(rec["categorySource"], "shared")
        pv = self.client.get("/api/preview?file=plain.eddx").json()
        self.assertEqual(pv["legend"]["1"]["source"], "shared legend")

    def test_conflicting_sibling_legends_disable_sharing(self):
        make_eddx_custom_legend(self.samples / "legend1.eddx")
        # second file with a different legend (same colour, different name)
        shapes = [
            _shape_xml(1, paragraphs=[[("：另一阶段", "#191919")]], x=200, y=10, w=120, h=20),
            _shape_xml(2, fill="#ff00ff00", x=150, y=10, w=30, h=20),
        ]
        _write_eddx(self.samples / "legend2.eddx", shapes)
        make_eddx_plain(self.samples / "plain.eddx", [
            {"id": 30, "fill": "#ff00ff00", "text": "阶段节点"},
        ])
        rec = self._shape_rec("plain.eddx", "30")
        self.assertEqual(rec["category"], "未分类")
        self.assertEqual(rec["categorySource"], "none")


class TemplateApiCase(_ApiBase):
    def setUp(self):
        super().setUp()
        make_eddx(self.samples / "c.eddx")          # legend: #ffc0be -> 手动操作, #fe9d17 -> 备注信息
        make_eddx_fallback(self.samples / "f.eddx")  # no legend, #92d050 -> default 自动动作
        make_eddx_plain(self.samples / "p.eddx", [
            {"id": 30, "fill": "#ffffc0be", "text": "节点A"},
            {"id": 31, "fill": "#fffe9d17", "text": "节点B"},
            {"id": 32, "fill": "#ff123456", "text": "节点C"},
        ])

    def test_list_empty(self):
        r = self.client.get("/api/templates")
        self.assertEqual(r.status_code, 200)
        self.assertEqual(r.json()["templates"], [])

    def test_save_from_file_records_color_rules(self):
        r = self.client.post("/api/templates", json={"name": "模板A", "file": "c.eddx"})
        self.assertEqual(r.status_code, 200)
        body = r.json()
        self.assertEqual(body["name"], "模板A")
        self.assertFalse(body["overwritten"])
        self.assertGreaterEqual(body["colorCount"], 2)
        self.assertEqual(body["shapeCount"], 0)
        lst = self.client.get("/api/templates").json()["templates"]
        self.assertEqual([t["name"] for t in lst], ["模板A"])
        self.assertEqual(lst[0]["source"], "c.eddx")

    def test_save_includes_manual_overrides_as_shape_rules(self):
        self.client.post("/api/classify", json={"file": "c.eddx", "shape": "10", "category": "手工核对"})
        r = self.client.post("/api/templates", json={"name": "带手动", "file": "c.eddx"})
        self.assertEqual(r.json()["shapeCount"], 1)
        # overwrite existing template
        r2 = self.client.post("/api/templates", json={"name": "带手动", "file": "c.eddx", "auto": True})
        self.assertTrue(r2.json()["overwritten"])
        self.assertTrue(r2.json()["auto"])

    def test_save_validation(self):
        self.assertEqual(self.client.post("/api/templates", json={"file": "c.eddx"}).status_code, 400)
        self.assertEqual(self.client.post("/api/templates", json={"name": "x", "file": "ghost.eddx"}).status_code, 404)
        self.assertEqual(self.client.post("/api/templates", json={"name": "x", "file": "a.docx"}).status_code, 404)
        # valid file but wrong type
        (self.samples / "note.docx").write_bytes(b"not a real docx")
        self.assertEqual(self.client.post("/api/templates", json={"name": "x", "file": "note.docx"}).status_code, 400)

    def test_apply_template_to_other_eddx_by_color(self):
        self.client.post("/api/templates", json={"name": "模板A", "file": "c.eddx"})
        r = self.client.post("/api/templates/apply", json={"name": "模板A", "files": ["p.eddx"]})
        self.assertEqual(r.status_code, 200)
        self.assertEqual(r.json()["applied"], {"p.eddx": 2})
        self.assertEqual(r.json()["total"], 2)
        rec_a = self._shape_rec("p.eddx", "30")
        rec_b = self._shape_rec("p.eddx", "31")
        rec_c = self._shape_rec("p.eddx", "32")
        self.assertEqual(rec_a["category"], "手动操作")
        self.assertEqual(rec_a["categorySource"], "manual")
        self.assertEqual(rec_b["category"], "备注信息")
        self.assertEqual(rec_c["category"], "未分类")
        # overrides persisted
        cls = self.client.get("/api/classifications?file=p.eddx").json()["classifications"]
        self.assertEqual(cls.get("30"), "手动操作")
        self.assertEqual(cls.get("31"), "备注信息")
        self.assertNotIn("32", cls)

    def test_apply_keeps_existing_manual_override(self):
        self.client.post("/api/classify", json={"file": "p.eddx", "shape": "30", "category": "保留分类"})
        self.client.post("/api/templates", json={"name": "模板A", "file": "c.eddx"})
        r = self.client.post("/api/templates/apply", json={"name": "模板A", "files": ["p.eddx"]})
        self.assertEqual(r.json()["applied"], {"p.eddx": 1})
        self.assertEqual(self._shape_rec("p.eddx", "30")["category"], "保留分类")

    def test_apply_upgrades_low_confidence_shape(self):
        # f.eddx shape 20 is #92d050 (default 自动动作, low confidence); template
        # with the same colour but a custom name should override it.
        res = extract_file(self.samples / "c.eddx")
        self.assertTrue(res["legend"])
        tpl = self.client.post("/api/templates", json={"name": "T", "file": "c.eddx"})
        self.assertEqual(tpl.status_code, 200)
        # craft a template whose colour rule targets #92d050 via a manual edit
        path = self.tmp / "category_templates.json"
        import json
        data = json.loads(path.read_text(encoding="utf-8"))
        data["templates"]["T"]["colors"]["#92d050"] = "自定义动作"
        path.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
        r = self.client.post("/api/templates/apply", json={"name": "T", "files": ["f.eddx"]})
        self.assertEqual(r.json()["applied"], {"f.eddx": 1})
        rec = self._shape_rec("f.eddx", "20")
        self.assertEqual(rec["category"], "自定义动作")
        self.assertEqual(rec["categorySource"], "manual")

    def test_apply_missing_template_404(self):
        r = self.client.post("/api/templates/apply", json={"name": "不存在", "files": ["p.eddx"]})
        self.assertEqual(r.status_code, 404)

    def test_apply_without_files_targets_all_eddx(self):
        self.client.post("/api/templates", json={"name": "模板A", "file": "c.eddx"})
        r = self.client.post("/api/templates/apply", json={"name": "模板A"})
        self.assertEqual(r.status_code, 200)
        self.assertIn("p.eddx", r.json()["applied"])

    def test_delete_template(self):
        self.client.post("/api/templates", json={"name": "模板A", "file": "c.eddx"})
        r = self.client.delete("/api/templates", params={"name": "模板A"})
        self.assertEqual(r.status_code, 200)
        self.assertEqual(r.json()["deleted"], "模板A")
        self.assertEqual(self.client.get("/api/templates").json()["templates"], [])
        self.assertEqual(self.client.delete("/api/templates", params={"name": "模板A"}).status_code, 404)

    def test_auto_template_applied_on_upload(self):
        self.client.post("/api/templates", json={"name": "自动模板", "file": "c.eddx", "auto": True})
        new_path = make_eddx_plain(self.tmp / "upload_src.eddx", [
            {"id": 40, "fill": "#ffffc0be", "text": "新节点"},
        ])
        content = new_path.read_bytes()
        r = self.client.post(
            "/api/upload",
            files=[("files", ("new.eddx", content, "application/octet-stream"))],
        )
        self.assertEqual(r.status_code, 200)
        self.assertEqual(r.json()["templateApplied"], {"new.eddx": 1})
        rec = self._shape_rec("new.eddx", "40")
        self.assertEqual(rec["category"], "手动操作")
        self.assertEqual(rec["categorySource"], "manual")

    def test_non_auto_template_not_applied_on_upload(self):
        self.client.post("/api/templates", json={"name": "手动模板", "file": "c.eddx"})
        new_path = make_eddx_plain(self.tmp / "upload_src.eddx", [
            {"id": 40, "fill": "#ffffc0be", "text": "新节点"},
        ])
        r = self.client.post(
            "/api/upload",
            files=[("files", ("new.eddx", new_path.read_bytes(), "application/octet-stream"))],
        )
        self.assertEqual(r.json()["templateApplied"], {})
        # category still comes from auto detection (shared/default legend), not the template
        rec = self._shape_rec("new.eddx", "40")
        self.assertEqual(rec["category"], "手动操作")
        self.assertIn(rec["categorySource"], ("shared", "default"))
        self.assertEqual(self.client.get("/api/classifications?file=new.eddx").json()["classifications"], {})

    def test_copy_classification_to_selected(self):
        self.client.post("/api/classify", json={"file": "c.eddx", "shape": "10", "category": "手工核对"})
        r = self.client.post("/api/classify/copy", json={"from": "c.eddx", "to": ["p.eddx"]})
        self.assertEqual(r.status_code, 200)
        # p.eddx has 2 legend colours + no shape id 10
        self.assertEqual(r.json()["applied"], {"p.eddx": 2})
        self.assertEqual(self._shape_rec("p.eddx", "30")["category"], "手动操作")
        self.assertEqual(self._shape_rec("p.eddx", "31")["category"], "备注信息")

    def test_copy_shape_rule_by_id(self):
        # target with the same shape id as the source's manual override
        make_eddx_plain(self.samples / "same_id.eddx", [
            {"id": 10, "fill": "#ff123456", "text": "同ID节点"},
        ])
        self.client.post("/api/classify", json={"file": "c.eddx", "shape": "10", "category": "手工核对"})
        r = self.client.post("/api/classify/copy", json={"from": "c.eddx", "to": ["same_id.eddx"]})
        self.assertEqual(r.json()["applied"], {"same_id.eddx": 1})
        self.assertEqual(self._shape_rec("same_id.eddx", "10")["category"], "手工核对")

    def test_copy_without_to_targets_all_other_eddx(self):
        r = self.client.post("/api/classify/copy", json={"from": "c.eddx"})
        self.assertEqual(r.status_code, 200)
        self.assertIn("p.eddx", r.json()["applied"])
        self.assertNotIn("c.eddx", r.json()["applied"])

    def test_copy_validation(self):
        self.assertEqual(self.client.post("/api/classify/copy", json={}).status_code, 400)
        self.assertEqual(self.client.post("/api/classify/copy", json={"from": "ghost.eddx"}).status_code, 404)
        self.assertEqual(self.client.post("/api/classify/copy", json={"from": "f.eddx", "to": ["a.docx"]}).status_code, 200)

    def test_manual_override_marks_manual_confidence(self):
        self.client.post("/api/classify", json={"file": "f.eddx", "shape": "20", "category": "人工确认"})
        rec = self._shape_rec("f.eddx", "20")
        self.assertEqual(rec["category"], "人工确认")
        self.assertEqual(rec["categorySource"], "manual")


if __name__ == "__main__":
    unittest.main()
