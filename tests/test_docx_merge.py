"""Tests for merging comments from several .docx versions into one .docx."""
from __future__ import annotations

import base64
import json
import unittest
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from unittest.mock import patch
from xml.sax.saxutils import escape

from fastapi.testclient import TestClient

import app as app_module
from _fixtures import TempDirCase, W_NS
from reviewhub.docx_merge import merge_docx_comments

W14_NS = "http://schemas.microsoft.com/office/word/2010/wordml"
W15_NS = "http://schemas.microsoft.com/office/word/2012/wordml"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"


def _q(tag: str) -> str:
    return f"{{{W_NS}}}{tag}"


def _run_xml(text: str) -> str:
    return f'<w:r><w:t xml:space="preserve">{escape(text)}</w:t></w:r>'


def _para_xml(idx: int, para, annotations: list[dict]) -> str:
    """Build one ``<w:p>``; *para* is a string or a list of run strings."""
    if isinstance(para, list):
        runs = [r for r in para if r]
        text = "".join(runs)
    else:
        runs = None
        text = para
    here = sorted([a for a in annotations if a["para"] == idx], key=lambda a: a["start"])
    if not here:
        if runs is not None:
            inner = "".join(_run_xml(t) for t in runs)
        else:
            inner = _run_xml(text) if text else ""
        return f"<w:p>{inner}</w:p>"
    parts: list[str] = []
    pos = 0
    for a in here:
        s, e = a["start"], a["end"]
        if s > pos:
            parts.append(_run_xml(text[pos:s]))
        parts.append(f'<w:commentRangeStart w:id="{a["id"]}"/>')
        if e > s:
            parts.append(_run_xml(text[s:e]))
        parts.append(f'<w:commentRangeEnd w:id="{a["id"]}"/>')
        parts.append(f'<w:r><w:commentReference w:id="{a["id"]}"/></w:r>')
        pos = e
    if pos < len(text):
        parts.append(_run_xml(text[pos:]))
    return f"<w:p>{''.join(parts)}</w:p>"


def build_docx(path: Path, paragraphs, annotations=(), *, with_comments=None, with_extended=False) -> Path:
    """Write a minimal .docx with optional comment markers + comments part."""
    annotations = list(annotations)
    if with_comments is None:
        with_comments = bool(annotations)
    body = "".join(_para_xml(i, p, annotations) for i, p in enumerate(paragraphs))
    document = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{W_NS}"><w:body>{body}</w:body></w:document>'
    )
    ct_overrides = [
        '<Override PartName="/word/document.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
    ]
    rels = []
    parts: dict[str, bytes] = {"word/document.xml": document.encode("utf-8")}

    if with_comments:
        if with_extended:
            root = f'<w:comments xmlns:w="{W_NS}" xmlns:w14="{W14_NS}">'
        else:
            root = f'<w:comments xmlns:w="{W_NS}">'
        c_parts = [root]
        for a in annotations:
            attrs = f'w:id="{a["id"]}" w:author="{escape(a.get("author", ""))}"'
            if a.get("date"):
                attrs += f' w:date="{a["date"]}"'
            pid = a.get("paraId") if with_extended else None
            p_attr = f' w14:paraId="{pid}"' if pid else ""
            note = escape(a.get("note", ""))
            c_parts.append(
                f'<w:comment {attrs}><w:p{p_attr}><w:r><w:t>{note}</w:t></w:r></w:p></w:comment>'
            )
        c_parts.append("</w:comments>")
        parts["word/comments.xml"] = "".join(c_parts).encode("utf-8")
        rels.append(
            '<Relationship Id="rId1" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" '
            'Target="comments.xml"/>'
        )
        ct_overrides.append(
            '<Override PartName="/word/comments.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>'
        )
        if with_extended:
            ex = [f'<w15:commentsEx xmlns:w15="{W15_NS}" xmlns:w14="{W14_NS}">']
            for a in annotations:
                if a.get("paraId"):
                    ex.append(f'<w15:commentEx w15:paraId="{a["paraId"]}" w15:done="0"/>')
            ex.append("</w15:commentsEx>")
            parts["word/commentsExtended.xml"] = "".join(ex).encode("utf-8")
            rels.append(
                '<Relationship Id="rId2" '
                'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/commentsExtended" '
                'Target="commentsExtended.xml"/>'
            )
            ct_overrides.append(
                '<Override PartName="/word/commentsExtended.xml" '
                'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml"/>'
            )

    rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<Relationships xmlns="{REL_NS}">' + "".join(rels) + "</Relationships>"
    )
    parts["word/_rels/document.xml.rels"] = rels_xml.encode("utf-8")
    ct_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<Types xmlns="{CT_NS}">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        + "".join(ct_overrides)
        + "</Types>"
    )
    parts["[Content_Types].xml"] = ct_xml.encode("utf-8")

    path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in parts.items():
            z.writestr(name, data)
    return path


def read_comments(path: Path) -> dict[str, dict]:
    with zipfile.ZipFile(path) as z:
        root = ET.fromstring(z.read("word/comments.xml"))
    out: dict[str, dict] = {}
    for c in root.findall(_q("comment")):
        cid = c.get(_q("id"))
        note = "\n".join(
            "".join(t.text or "" for t in p.iter(_q("t"))) for p in c.findall(_q("p"))
        )
        out[cid] = {
            "author": c.get(_q("author")),
            "date": c.get(_q("date")),
            "note": note,
        }
    return out


def anchored_texts(path: Path) -> dict[str, str]:
    """Return {comment_id: visible text inside its comment range}."""
    with zipfile.ZipFile(path) as z:
        root = ET.fromstring(z.read("word/document.xml"))
    body = root.find(_q("body"))
    active: set[str] = set()
    texts: dict[str, str] = {}

    def walk(el: ET.Element) -> None:
        for child in el:
            tag = child.tag
            if tag in (_q("del"), _q("moveFrom")):
                continue
            if tag == _q("commentRangeStart"):
                cid = child.get(_q("id"))
                if cid is not None:
                    active.add(cid)
            elif tag == _q("commentRangeEnd"):
                cid = child.get(_q("id"))
                active.discard(cid)
            elif tag == _q("r"):
                txt = "".join(t.text or "" for t in child.findall(_q("t")))
                if txt:
                    for cid in active:
                        texts[cid] = texts.get(cid, "") + txt
            elif tag == _q("pPr"):
                continue
            else:
                walk(child)

    walk(body)
    return texts


def paragraph_texts(path: Path) -> list[str]:
    with zipfile.ZipFile(path) as z:
        root = ET.fromstring(z.read("word/document.xml"))
    body = root.find(_q("body"))
    out = []
    for p in body.findall(_q("p")):
        out.append("".join(t.text or "" for t in p.iter(_q("t"))))
    return out


class MergeDocxCase(TempDirCase):
    PARAS = ["第一段内容。", "第二段需要核对。", "第三段结束。"]

    def test_merge_two_reviewers_into_base_without_comments(self):
        base = build_docx(self.tmp / "base.docx", self.PARAS, [], with_comments=False)
        r1 = build_docx(self.tmp / "r1.docx", self.PARAS, [
            {"para": 0, "start": 0, "end": 5, "id": 0, "author": "甲",
             "note": "第一条意见", "date": "2026-12-16T09:00:00Z"},
            {"para": 1, "start": 5, "end": 7, "id": 1, "author": "甲",
             "note": "第二条意见", "date": "2026-12-16T09:05:00Z"},
        ])
        r2 = build_docx(self.tmp / "r2.docx", self.PARAS, [
            {"para": 2, "start": 0, "end": 3, "id": 0, "author": "乙",
             "note": "第三条意见", "date": "2026-12-16T10:00:00Z"},
        ])
        out = self.tmp / "out.docx"
        stats = merge_docx_comments(base, [r1, r2], out)

        self.assertEqual(stats["merged"], 3)
        self.assertEqual(stats["existing"], 0)
        self.assertEqual(stats["approximate"], 0)
        self.assertEqual(stats["skipped"], [])
        self.assertEqual(sorted(stats["authors"]), ["乙", "甲"])
        self.assertEqual(stats["perFile"], {"r1.docx": 2, "r2.docx": 1})

        comments = read_comments(out)
        self.assertEqual(len(comments), 3)
        by_note = {v["note"]: v for v in comments.values()}
        self.assertEqual(by_note["第一条意见"]["author"], "甲")
        self.assertEqual(by_note["第一条意见"]["date"], "2026-12-16T09:00:00Z")
        self.assertEqual(by_note["第三条意见"]["author"], "乙")

        # ids are unique and each has a range in document order
        anchors = anchored_texts(out)
        note_by_id = {cid: v["note"] for cid, v in comments.items()}
        anchored = {note_by_id[cid]: text for cid, text in anchors.items()}
        self.assertEqual(anchored["第一条意见"], "第一段内容")
        self.assertEqual(anchored["第二条意见"], "核对")
        self.assertEqual(anchored["第三条意见"], "第三段")

        # base text untouched
        self.assertEqual(
            [t for t in paragraph_texts(out) if t.strip()], self.PARAS
        )

    def test_base_without_comments_gets_part_rel_and_content_type(self):
        base = build_docx(self.tmp / "base.docx", self.PARAS, [], with_comments=False)
        r = build_docx(self.tmp / "r.docx", self.PARAS, [
            {"para": 0, "start": 0, "end": 2, "id": 0, "author": "甲", "note": "意见"},
        ])
        out = self.tmp / "out.docx"
        merge_docx_comments(base, [r], out)
        with zipfile.ZipFile(out) as z:
            names = set(z.namelist())
            rels = z.read("word/_rels/document.xml.rels").decode("utf-8")
            ct = z.read("[Content_Types].xml").decode("utf-8")
        self.assertIn("word/comments.xml", names)
        self.assertIn("relationships/comments", rels)
        self.assertIn('Target="comments.xml"', rels)
        self.assertIn('PartName="/word/comments.xml"', ct)

    def test_merge_keeps_base_comments_and_extended_entries(self):
        base_ann = [{
            "para": 0, "start": 0, "end": 3, "id": 0, "author": "底稿人",
            "note": "底稿批注", "date": "2026-12-15T08:00:00Z", "paraId": "11111111",
        }]
        base = build_docx(self.tmp / "base.docx", self.PARAS, base_ann, with_extended=True)
        r = build_docx(self.tmp / "r.docx", self.PARAS, [
            {"para": 1, "start": 2, "end": 6, "id": 0, "author": "乙",
             "note": "新增意见", "date": "2026-12-16T10:00:00Z"},
        ])
        out = self.tmp / "out.docx"
        stats = merge_docx_comments(base, [r], out)
        self.assertEqual(stats["existing"], 1)
        self.assertEqual(stats["merged"], 1)

        comments = read_comments(out)
        self.assertEqual(set(comments), {"0", "1"})
        self.assertEqual(comments["0"]["author"], "底稿人")
        self.assertEqual(comments["1"]["author"], "乙")
        self.assertEqual(comments["1"]["note"], "新增意见")
        anchors = anchored_texts(out)
        self.assertEqual(anchors["0"], "第一段")
        self.assertEqual(anchors["1"], "段需要核")

        with zipfile.ZipFile(out) as z:
            ex_root = ET.fromstring(z.read("word/commentsExtended.xml"))
            c_root = ET.fromstring(z.read("word/comments.xml"))
        ex_ids = [
            e.get(f"{{{W15_NS}}}paraId")
            for e in ex_root.findall(f"{{{W15_NS}}}commentEx")
        ]
        self.assertEqual(len(ex_ids), 2)
        self.assertIn("11111111", ex_ids)
        new_comment = [c for c in c_root.findall(_q("comment")) if c.get(_q("id")) == "1"][0]
        pids = [p.get(f"{{{W14_NS}}}paraId") for p in new_comment.findall(_q("p"))]
        self.assertTrue(pids[-1])
        self.assertIn(pids[-1], ex_ids)

    def test_split_anchor_across_many_runs(self):
        base_paras = [list("第一段内容。"), list("第二段需要核对。"), list("第三段结束。")]
        base = build_docx(self.tmp / "base.docx", base_paras, [], with_comments=False)
        r = build_docx(self.tmp / "r.docx", self.PARAS, [
            {"para": 0, "start": 2, "end": 5, "id": 0, "author": "甲", "note": "跨多个 run"},
        ])
        out = self.tmp / "out.docx"
        stats = merge_docx_comments(base, [r], out)
        self.assertEqual(stats["merged"], 1)
        self.assertEqual(anchored_texts(out)["0"], "段内容")
        self.assertEqual(paragraph_texts(out), self.PARAS)

    def test_fuzzy_match_whole_paragraph_fallback_and_skip(self):
        long_text = "本实验要求学生在规定时间内独立完成全部操作并提交报告。"
        base = build_docx(self.tmp / "base.docx", ["第一段内容。", long_text, "第三段结束。"], [], with_comments=False)
        changed = "本实验要求学生在规定时间内自行完成全部操作并提交报告。"
        anchor = "自行完成"
        s = changed.index(anchor)
        r = build_docx(self.tmp / "r.docx", [
            "第一段内容。", changed, "第三段结束。", "完全不存在的新段落内容。",
        ], [
            {"para": 1, "start": s, "end": s + len(anchor), "id": 0, "author": "丙",
             "note": "建议改为自行完成"},
            {"para": 3, "start": 0, "end": 5, "id": 1, "author": "丙", "note": "找不到段落"},
        ])
        out = self.tmp / "out.docx"
        stats = merge_docx_comments(base, [r], out)
        self.assertEqual(stats["merged"], 1)
        self.assertEqual(stats["approximate"], 1)
        self.assertEqual(len(stats["skipped"]), 1)
        self.assertIn("未找到", stats["skipped"][0]["reason"])
        self.assertEqual(anchored_texts(out)["0"], long_text)

    def test_comment_inside_tracked_insertion(self):
        base = build_docx(self.tmp / "base.docx", ["开头文字新增内容结尾。"], [], with_comments=False)
        document = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<w:document xmlns:w="{W_NS}"><w:body><w:p>'
            "<w:r><w:t>开头文字</w:t></w:r>"
            '<w:ins w:id="5" w:author="赵" w:date="2026-12-16T09:00:00Z">'
            '<w:commentRangeStart w:id="0"/>'
            "<w:r><w:t>新增内容</w:t></w:r>"
            '<w:commentRangeEnd w:id="0"/>'
            '<w:r><w:commentReference w:id="0"/></w:r>'
            "</w:ins>"
            "<w:r><w:t>结尾。</w:t></w:r>"
            "</w:p></w:body></w:document>"
        )
        comments = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<w:comments xmlns:w="{W_NS}">'
            '<w:comment w:id="0" w:author="赵" w:date="2026-12-16T09:00:00Z">'
            "<w:p><w:r><w:t>插入内容的批注</w:t></w:r></w:p>"
            "</w:comment></w:comments>"
        )
        src = self.tmp / "r.docx"
        with zipfile.ZipFile(src, "w", zipfile.ZIP_DEFLATED) as z:
            z.writestr("word/document.xml", document.encode("utf-8"))
            z.writestr("word/comments.xml", comments.encode("utf-8"))
        out = self.tmp / "out.docx"
        stats = merge_docx_comments(base, [src], out)
        self.assertEqual(stats["merged"], 1)
        self.assertEqual(anchored_texts(out)["0"], "新增内容")


class MergeApiCase(TempDirCase):
    def setUp(self):
        super().setUp()
        self.samples = self.tmp / "samples"
        self.uploads = self.tmp / "uploads"
        self.out = self.tmp / "output"
        for d in (self.samples, self.uploads, self.out):
            d.mkdir(parents=True, exist_ok=True)
        paras = MergeDocxCase.PARAS
        build_docx(self.samples / "base.docx", paras, [], with_comments=False)
        build_docx(self.samples / "r1.docx", paras, [
            {"para": 0, "start": 0, "end": 3, "id": 0, "author": "甲", "note": "意见一"},
        ])
        build_docx(self.samples / "r2.docx", paras, [
            {"para": 2, "start": 0, "end": 2, "id": 0, "author": "乙", "note": "意见二"},
        ])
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

    def test_merge_endpoint_returns_docx_and_summary(self):
        r = self.client.get("/api/merge_docx?files=base.docx&files=r1.docx&files=r2.docx")
        self.assertEqual(r.status_code, 200)
        self.assertIn("wordprocessingml", r.headers["content-type"])
        self.assertIn(".docx", r.headers["content-disposition"])
        header = r.headers.get("x-merge-summary")
        self.assertTrue(header)
        summary = json.loads(base64.b64decode(header).decode("utf-8"))
        self.assertEqual(summary["base"], "base.docx")
        self.assertEqual(summary["merged"], 2)
        self.assertEqual(summary["skipped"], 0)
        self.assertEqual(sorted(summary["authors"]), ["乙", "甲"])

        downloaded = self.tmp / "dl.docx"
        downloaded.write_bytes(r.content)
        comments = read_comments(downloaded)
        self.assertEqual(len(comments), 2)
        self.assertEqual({c["author"] for c in comments.values()}, {"甲", "乙"})

    def test_merge_endpoint_base_param(self):
        r = self.client.get(
            "/api/merge_docx?files=r1.docx&files=r2.docx&files=base.docx&base=r1.docx"
        )
        self.assertEqual(r.status_code, 200)
        summary = json.loads(base64.b64decode(r.headers["x-merge-summary"]).decode("utf-8"))
        self.assertEqual(summary["base"], "r1.docx")
        self.assertEqual(summary["merged"], 1)

    def test_merge_endpoint_requires_two_docx(self):
        for qs in ("files=base.docx", "files=base.docx&files=missing.eddx",
                   "files=r1.docx&files=r1.docx"):
            r = self.client.get("/api/merge_docx?" + qs)
            self.assertEqual(r.status_code, 400, qs)
            self.assertIn(".docx", r.json()["detail"])


if __name__ == "__main__":
    unittest.main()
