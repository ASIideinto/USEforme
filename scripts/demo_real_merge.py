"""Build and run a real-document end-to-end demo for the review workbench.

Source material (real Word files shipped under ``samples/real``):

* ``专业综合创新实验指导书.docx`` — the real 3.2 MB lab guide; it already
  carries three genuine comments by 炼光.
* ``专业综合创新实验指导书1.docx`` — the same guide reviewed in WPS; it
  carries five genuine comments by ``WPS_1776688026``.

Because those two real files have no tracked changes and no reply threads,
this script derives two further reviewer copies from the real guide (comment
markers stripped, text untouched) and writes *real* OOXML tracked changes
(``w:ins`` / ``w:del``), commented ranges and ``commentsExtended.xml`` reply
threads into them.  Four files land in ``uploads/``:

* ``联审00_底稿_专业综合创新实验指导书.docx`` — real base (炼光's 3 comments)
* ``联审01_审阅人A_WPS批注.docx``              — real WPS copy (5 comments)
* ``联审02_审阅人B_张老师.docx``               — tracked changes + 2 threads
* ``联审03_审阅人C_李工.docx``                 — tracked changes + threads that
  overlap / collide with B (overlap-delete, insert-in-delete, competing-insert)

Usage::

    python scripts/demo_real_merge.py            # (re)build the four uploads
    python scripts/demo_real_merge.py --verify   # build + dry-run analysis
"""
from __future__ import annotations

import argparse
import shutil
import sys
import xml.etree.ElementTree as ET
import zipfile
from copy import deepcopy
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from reviewhub import docx_merge as M  # noqa: E402

REAL = ROOT / "samples" / "real"
BASE_REAL = REAL / "专业综合创新实验指导书.docx"
WPS_REAL = REAL / "专业综合创新实验指导书1.docx"

NAME_BASE = "联审00_底稿_专业综合创新实验指导书.docx"
NAME_A = "联审01_审阅人A_WPS批注.docx"
NAME_B = "联审02_审阅人B_张老师.docx"
NAME_C = "联审03_审阅人C_李工.docx"

_q = M._q


# --------------------------------------------------------------------------- #
# Zip helpers
# --------------------------------------------------------------------------- #
def _read_entries(path: Path) -> tuple[list[str], dict[str, bytes]]:
    with zipfile.ZipFile(path) as z:
        order = list(z.namelist())
        entries = {n: (b"" if n.endswith("/") else z.read(n)) for n in order}
    return order, entries


def _write_entries(path: Path, order: list[str], entries: dict[str, bytes]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name in order:
            if name in entries:
                z.writestr(name, entries[name])
        for name in entries:
            if name not in order:
                z.writestr(name, entries[name])


# --------------------------------------------------------------------------- #
# Strip existing comment markers (keep every paragraph's visible text)
# --------------------------------------------------------------------------- #
def _strip_comment_markers(el: ET.Element) -> None:
    for child in list(el):
        tag = child.tag
        if tag in (_q("commentRangeStart"), _q("commentRangeEnd")):
            el.remove(child)
        elif tag == _q("r") and any(g.tag == _q("commentReference") for g in list(child)):
            el.remove(child)
        else:
            _strip_comment_markers(child)


def _strip_comments(entries: dict[str, bytes]) -> None:
    for name in list(entries):
        if not (name.startswith("word/") and name.endswith(".xml")):
            continue
        raw = entries[name]
        if b"comment" not in raw:
            continue
        text = raw.decode("utf-8")
        root = ET.fromstring(text)
        _strip_comment_markers(root)
        entries[name] = M._serialize_preserving_ns(root, text)


# --------------------------------------------------------------------------- #
# Reviewer copy builder
# --------------------------------------------------------------------------- #
def _span(text: str, sub: str) -> tuple[int, int]:
    i = text.find(sub)
    if i < 0:
        raise AssertionError(f"anchor text not found: {sub!r}")
    return i, i + len(sub)


def _new_paragraph(src_p: ET.Element, text: str, author: str, date: str, rev_id: int) -> ET.Element:
    """Build a ``w:p`` whose only content is a tracked insertion."""
    p = ET.Element(_q("p"), dict(src_p.attrib))
    ppr = src_p.find(_q("pPr"))
    ppr_copy = deepcopy(ppr) if ppr is not None else ET.Element(_q("pPr"))
    for tag in ("sectPr", "rPr"):
        el = ppr_copy.find(_q(tag))
        if el is not None:
            ppr_copy.remove(el)
    rpr = ET.SubElement(ppr_copy, _q("rPr"))
    ET.SubElement(rpr, _q("ins"), M._rev_attrs(author, date, rev_id))
    p.append(ppr_copy)
    p.append(M._make_ins(text, author, date, rev_id + 1))
    return p


def _build_reviewer(
    src: Path,
    dst: Path,
    author: str,
    edits: list[dict],
    comments: list[dict],
) -> None:
    order, entries = _read_entries(src)
    _strip_comments(entries)

    doc_text = entries["word/document.xml"].decode("utf-8")
    doc_root = ET.fromstring(doc_text)
    body = doc_root.find(_q("body"))
    if body is None:
        body = doc_root
    paras = list(M._iter_paragraphs(body))
    texts = [M._para_plain(p) for p in paras]

    # 1) comment anchors first (offsets refer to the untouched paragraph text)
    for c in comments:
        p = paras[c["para"]]
        txt = texts[c["para"]]
        s, e = _span(txt, c["anchor"])
        cid = c["id"]
        start_el = ET.Element(_q("commentRangeStart"), {_q("id"): str(cid)})
        end_el = ET.Element(_q("commentRangeEnd"), {_q("id"): str(cid)})
        ref_run = ET.Element(_q("r"))
        ET.SubElement(ref_run, _q("commentReference"), {_q("id"): str(cid)})
        M._insert_nodes(p, s, [start_el])
        M._insert_nodes(p, e, [end_el, ref_run])

    # 2) tracked changes (right-to-left so earlier offsets stay valid)
    rev_id = 100
    for ed in sorted(edits, key=lambda x: (x["para"], -x.get("pos", x.get("s", 0)))):
        p = paras[ed["para"]]
        txt = texts[ed["para"]]
        date = ed.get("date", "2026-12-18T09:00:00Z")
        a = ed.get("author", author)
        kind = ed["kind"]
        if kind == "del":
            s, e = ed.get("s"), ed.get("e")
            if s is None:
                s, e = _span(txt, ed["text"])
            assert M._wrap_span(p, s, e, "del", a, date, rev_id), f"del failed: {ed}"
            rev_id += 1
        elif kind == "ins":
            pos = ed.get("pos")
            if ed.get("end"):
                pos = len(txt)
            if pos is None:
                pos = txt.find(ed["before"])
                assert pos >= 0, f"before text not found: {ed}"
            M._insert_nodes(p, pos, [M._make_ins(ed["text"], a, date, rev_id)])
            rev_id += 1
        elif kind == "replace":
            s, e = _span(txt, ed["old"])
            assert M._wrap_span(p, s, e, "del", a, date, rev_id), f"replace del failed: {ed}"
            rev_id += 1
            M._insert_nodes(p, s, [M._make_ins(ed["text"], a, date, rev_id)])
            rev_id += 1
        elif kind == "delete_para":
            s, e = 0, len(txt)
            assert M._wrap_span(p, s, e, "del", a, date, rev_id), f"delete_para failed: {ed}"
            rev_id += 1
            M._mark_paragraph_deleted(p, a, date, rev_id)
            rev_id += 1
        elif kind == "new_para_after":
            new_p = _new_paragraph(paras[ed["para"]], ed["text"], a, date, rev_id)
            rev_id += 2
            body.insert(list(body).index(paras[ed["para"]]) + 1, new_p)
        else:
            raise ValueError(f"unknown edit kind: {kind}")

    entries["word/document.xml"] = M._serialize_preserving_ns(doc_root, doc_text)

    # 3) comments.xml (reuse the real document's root so all namespaces stay declared)
    c_text = entries["word/comments.xml"].decode("utf-8")
    c_root = ET.fromstring(c_text)
    for el in c_root.findall(_q("comment")):
        c_root.remove(el)
    for c in comments:
        meta = {
            "author": c["author"],
            "date": c.get("date", ""),
            "initials": c.get("initials", ""),
            "note": c["note"],
        }
        c_root.append(M._build_comment_element(c["id"], meta, c["paraId"]))
    entries["word/comments.xml"] = M._serialize_preserving_ns(c_root, c_text)

    # 4) commentsExtended.xml — reply threads via w15:paraIdParent / w15:done
    ex_text = entries["word/commentsExtended.xml"].decode("utf-8")
    ex_root = ET.fromstring(ex_text)
    for el in ex_root.findall(f"{{{M.W15}}}commentEx"):
        ex_root.remove(el)
    for c in comments:
        attrs = {
            f"{{{M.W15}}}paraId": c["paraId"],
            f"{{{M.W15}}}done": "1" if c.get("done") else "0",
        }
        if c.get("parent"):
            attrs[f"{{{M.W15}}}paraIdParent"] = c["parent"]
        ET.SubElement(ex_root, f"{{{M.W15}}}commentEx", attrs)
    entries["word/commentsExtended.xml"] = M._serialize_preserving_ns(ex_root, ex_text)

    _write_entries(dst, order, entries)


# --------------------------------------------------------------------------- #
# Demo script data
# --------------------------------------------------------------------------- #
DATE_B = "2026-12-18T09:00:00Z"
DATE_C = "2026-12-18T10:00:00Z"

EDITS_B = [
    {"para": 72, "kind": "del", "text": "顺时针调节电位器是增加检测距离", "date": DATE_B},
    {"para": 75, "kind": "replace", "old": "切忌着急", "text": "操作务必轻缓", "date": DATE_B},
    {"para": 94, "kind": "ins", "before": "完成用时最短", "text": "（每项限时 3 分钟）", "date": DATE_B},
    {"para": 98, "kind": "new_para_after", "text": "补充：每次实验结束后须清点并归还全部元件，并填写设备使用记录。", "date": DATE_B},
    {"para": 102, "kind": "del", "text": "实验目的、实验设备、实验内容、实验结果、实验总结", "date": DATE_B},
]

COMMENTS_B = [
    {
        "id": 0, "para": 102, "anchor": "实验报告撰写", "author": "王主任",
        "date": "2026-12-18T09:10:00Z", "paraId": "B1A00001", "parent": None, "done": False,
        "note": "报告撰写要求偏形式，建议弱化格式、强调数据记录与误差讨论。",
    },
    {
        "id": 1, "para": 102, "anchor": "等方面内容", "author": "张老师",
        "date": "2026-12-18T09:35:00Z", "paraId": "B1A00002", "parent": "B1A00001", "done": False,
        "note": "已按意见调整：删除重复的要素清单，补充考核要点。",
    },
    {
        "id": 2, "para": 94, "anchor": "比赛成绩评判规则", "author": "张老师",
        "date": "2026-12-18T09:40:00Z", "paraId": "B1A00003", "parent": None, "done": False,
        "note": "评分规则缺少量化标准，建议写明各项权重。",
    },
    {
        "id": 3, "para": 94, "anchor": "避障触碰最少", "author": "王主任",
        "date": "2026-12-18T09:55:00Z", "paraId": "B1A00004", "parent": "B1A00003", "done": True,
        "note": "同意，权重确定后请补充到考核方式一节。",
    },
]

EDITS_C = [
    {"para": 72, "kind": "del", "text": "调节电位器是增加检测距离，逆时针", "date": DATE_C},
    {"para": 94, "kind": "ins", "before": "完成用时最短", "text": "（按功能完成度分级计分）", "date": DATE_C},
    {"para": 99, "kind": "ins", "end": True, "text": "（建议以网盘链接形式提交）", "date": DATE_C},
    {"para": 102, "kind": "ins", "before": "实验结果", "text": "（含数据记录）", "date": DATE_C},
    {"para": 107, "kind": "delete_para", "date": DATE_C},
]

COMMENTS_C = [
    {
        "id": 0, "para": 108, "anchor": "各小组创新完成的程序", "author": "李工",
        "date": "2026-12-18T10:10:00Z", "paraId": "C1A00001", "parent": None, "done": False,
        "note": "视频文件体积较大，建议统一以网盘链接提交。",
    },
    {
        "id": 1, "para": 108, "anchor": "视频等相关资料", "author": "陈老师",
        "date": "2026-12-18T10:25:00Z", "paraId": "C1A00002", "parent": "C1A00001", "done": False,
        "note": "同意，链接有效期需覆盖整个学期。",
    },
    {
        "id": 2, "para": 64, "anchor": "巡线、避障功能作为考核项", "author": "李工",
        "date": "2026-12-18T10:32:00Z", "paraId": "C1A00003", "parent": None, "done": False,
        "note": "考核项建议单独成表，并注明评分人。",
    },
]


def build(uploads: Path) -> dict[str, Path]:
    uploads.mkdir(parents=True, exist_ok=True)
    out = {
        "base": uploads / NAME_BASE,
        "a": uploads / NAME_A,
        "b": uploads / NAME_B,
        "c": uploads / NAME_C,
    }
    shutil.copyfile(BASE_REAL, out["base"])
    shutil.copyfile(WPS_REAL, out["a"])
    _build_reviewer(BASE_REAL, out["b"], author="张老师", edits=EDITS_B, comments=COMMENTS_B)
    _build_reviewer(BASE_REAL, out["c"], author="李工", edits=EDITS_C, comments=COMMENTS_C)
    return out


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--uploads", default=str(ROOT / "uploads"))
    ap.add_argument("--verify", action="store_true", help="dry-run merge analysis after building")
    args = ap.parse_args()
    out = build(Path(args.uploads))
    for key, path in out.items():
        print(f"{key:>4}: {path} ({path.stat().st_size} bytes)")
    if args.verify:
        res = M.analyze_merge(out["base"], [out["a"], out["b"], out["c"]])
        print("totals:", {k: v for k, v in res["totals"].items() if k != "authors"}, "authors:", res["totals"]["authors"])
        for c in res["conflicts"]:
            print("conflict:", c["message"], "|", c["files"], "|", c["authors"])
        if res["skippedItems"]:
            print("skipped:", res["skippedItems"])
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
