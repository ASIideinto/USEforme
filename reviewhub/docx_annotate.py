"""Add a comment to a .docx from inside the workbench ("write back" a copy).

The workbench is otherwise read-only for Word files. This module lets a reviewer
select a phrase in the preview, type a note, and have it written as a real Word
comment (``w:commentRangeStart`` / ``w:commentRangeEnd`` / ``w:commentReference``
plus a ``w:comment`` entry in ``word/comments.xml``) into a *copy* of the
document, keeping the original file untouched:

* the paragraph is addressed by the same index the preview blocks use (the
  ``index`` field of ``reviewhub.docx_extract.load_docx()["blocks"]``);
* ``start`` / ``end`` are character offsets into the paragraph's plain text
  (tracked deletions are excluded, matching ``_para_plain`` / the preview);
* surrounding whitespace is trimmed and the final range is reported back;
* the ``comments`` part, its relationship and the ``[Content_Types].xml``
  override are created when the document had no comments yet;
* when the document already carries ``word/commentsExtended.xml`` a matching
  ``w15:commentEx`` entry (with a fresh ``w14:paraId``) is appended so Word's
  modern comment view shows the new note like any other.
"""
from __future__ import annotations

import re
import xml.etree.ElementTree as ET
import zipfile
from datetime import datetime
from pathlib import Path

from .docx_extract import _iterate_paragraphs
from .docx_merge import (
    COMMENTS_CT,
    COMMENTS_EX_CT,
    COMMENTS_EX_REL,
    COMMENTS_EX_SKELETON,
    COMMENTS_SKELETON,
    RELS_SKELETON,
    W15,
    _attr,
    _build_comment_element,
    _ensure_comments_rel,
    _ensure_content_type,
    _ensure_rel,
    _insert_nodes,
    _new_para_id,
    _para_plain,
    _q,
    _serialize_preserving_ns,
)

DEFAULT_AUTHOR = "审阅人"
MAX_NOTE_CHARS = 2000
MAX_AUTHOR_CHARS = 80

_COMMENTS_NAME = "word/comments.xml"
_COMMENTS_EX_NAME = "word/commentsExtended.xml"
_RELS_NAME = "word/_rels/document.xml.rels"
_CT_NAME = "[Content_Types].xml"


def _now_iso() -> str:
    """Local wall-clock time with an explicit UTC offset (xsd:dateTime).

    The extractor keeps the wall time of Word/WPS timestamps verbatim (WPS even
    appends ``Z`` to local times), so writing our local time with its real
    offset keeps the workbench display accurate while Word reads the correct
    instant.
    """
    return datetime.now().astimezone().isoformat(timespec="seconds")


def _used_comment_ids(doc_root: ET.Element, comments_root: ET.Element) -> set[int]:
    """Ids already referenced by markers in the body or by existing comments."""
    used: set[int] = set()
    markers = {_q("commentRangeStart"), _q("commentRangeEnd"), _q("commentReference")}
    for el in doc_root.iter():
        if el.tag in markers:
            raw = _attr(el, "id")
            if raw and raw.lstrip("-").isdigit():
                used.add(int(raw))
    for c in comments_root.findall(_q("comment")):
        raw = _attr(c, "id")
        if raw and raw.lstrip("-").isdigit():
            used.add(int(raw))
    return used


def add_docx_comment(
    src_path: Path,
    out_path: Path,
    paragraph_index: int,
    start: int,
    end: int,
    note: str,
    author: str = "",
    date: str | None = None,
) -> dict:
    """Write a copy of *src_path* to *out_path* with one new comment added.

    *paragraph_index* addresses a body paragraph in document order (same order
    as the preview blocks), and ``[start, end)`` is a character range in that
    paragraph's plain text. Returns a summary dict (``commentId``, trimmed
    ``start``/``end``, ``anchorText``, ``author``, ``date``, ``note``,
    ``commentCount``, ``createdPart``, ``extended``, ``paraId``). Raises
    ``ValueError`` for invalid input or a malformed package.
    """
    src_path = Path(src_path)
    out_path = Path(out_path)
    if src_path.suffix.lower() != ".docx":
        raise ValueError(f"仅支持 .docx 文件: {src_path.name}")

    note = (note or "").strip()
    if not note:
        raise ValueError("批注内容不能为空")
    if len(note) > MAX_NOTE_CHARS:
        raise ValueError(f"批注内容过长（最多 {MAX_NOTE_CHARS} 字）")
    author = (author or "").strip()[:MAX_AUTHOR_CHARS] or DEFAULT_AUTHOR
    date = (date or "").strip() or _now_iso()

    try:
        paragraph_index = int(paragraph_index)
        start = int(start)
        end = int(end)
    except (TypeError, ValueError) as exc:
        raise ValueError("段落序号或选区偏移必须是整数") from exc

    try:
        with zipfile.ZipFile(src_path) as z:
            order = list(z.namelist())
            entries = {n: (b"" if n.endswith("/") else z.read(n)) for n in order}
    except zipfile.BadZipFile as exc:
        raise ValueError(f"不是有效的 Word 文档: {src_path.name}") from exc
    if "word/document.xml" not in entries:
        raise ValueError(f"不是有效的 Word 文档（缺少 word/document.xml）: {src_path.name}")

    try:
        doc_text = entries["word/document.xml"].decode("utf-8")
        doc_root = ET.fromstring(doc_text)
    except (UnicodeDecodeError, ET.ParseError) as exc:
        raise ValueError("文档正文 XML 无法解析") from exc
    body = doc_root.find(_q("body"))
    if body is None:
        body = doc_root

    paras = list(_iterate_paragraphs(body))
    if paragraph_index < 0 or paragraph_index >= len(paras):
        raise ValueError(f"段落序号超出范围（共 {len(paras)} 段）")
    p = paras[paragraph_index]
    plain = _para_plain(p)
    if end > len(plain) or start < 0:
        raise ValueError(f"选区超出段落文字范围（该段共 {len(plain)} 字）")
    if end <= start:
        raise ValueError("请先在预览中选中要批注的文字")
    # Trim surrounding whitespace so the anchor matches the visible phrase.
    while start < end and plain[start].isspace():
        start += 1
    while end > start and plain[end - 1].isspace():
        end -= 1
    if end <= start:
        raise ValueError("选区仅包含空白字符，请选择有内容的文字")
    anchor_text = plain[start:end]

    # --- comments.xml -------------------------------------------------------
    comments_text: str | None = None
    created_part = False
    if _COMMENTS_NAME in entries and entries[_COMMENTS_NAME].strip():
        try:
            comments_text = entries[_COMMENTS_NAME].decode("utf-8")
            comments_root = ET.fromstring(comments_text)
        except (UnicodeDecodeError, ET.ParseError) as exc:
            raise ValueError("文档已有的批注部件损坏，无法写入") from exc
    else:
        comments_root = ET.fromstring(COMMENTS_SKELETON)
        created_part = True

    # --- optional commentsExtended.xml --------------------------------------
    ex_text: str | None = None
    ex_root: ET.Element | None = None
    if _COMMENTS_EX_NAME in entries and entries[_COMMENTS_EX_NAME].strip():
        try:
            ex_text = entries[_COMMENTS_EX_NAME].decode("utf-8")
            ex_root = ET.fromstring(ex_text)
        except (UnicodeDecodeError, ET.ParseError):
            ex_root = None
            ex_text = None

    used_ids = _used_comment_ids(doc_root, comments_root)
    cid = max(used_ids, default=-1) + 1

    para_id: str | None = None
    if ex_root is not None:
        used_para: set[str] = set()
        for txt in (comments_text or "", ex_text or ""):
            used_para.update(m.upper() for m in re.findall(r'paraId="([0-9A-Fa-f]{8})"', txt))
        seed = f"{src_path.name}|{author}|{note}|{cid}|{paragraph_index}"
        para_id = _new_para_id(seed, used_para)

    # --- anchor markers in the paragraph ------------------------------------
    start_el = ET.Element(_q("commentRangeStart"), {_q("id"): str(cid)})
    end_el = ET.Element(_q("commentRangeEnd"), {_q("id"): str(cid)})
    ref_run = ET.Element(_q("r"))
    ET.SubElement(ref_run, _q("commentReference"), {_q("id"): str(cid)})
    _insert_nodes(p, start, [start_el])
    _insert_nodes(p, end, [end_el, ref_run])

    comments_root.append(
        _build_comment_element(
            cid,
            {"author": author, "initials": "", "note": note, "date": date},
            para_id,
        )
    )
    if ex_root is not None and para_id:
        ET.SubElement(
            ex_root,
            f"{{{W15}}}commentEx",
            {f"{{{W15}}}paraId": para_id, f"{{{W15}}}done": "0"},
        )
    comment_count = len(comments_root.findall(_q("comment")))

    # --- serialize changed parts and wire relationships / content types -----
    entries["word/document.xml"] = _serialize_preserving_ns(doc_root, doc_text)
    entries[_COMMENTS_NAME] = _serialize_preserving_ns(
        comments_root, comments_text or COMMENTS_SKELETON
    )
    if ex_root is not None and ex_text is not None:
        entries[_COMMENTS_EX_NAME] = _serialize_preserving_ns(ex_root, ex_text)

    rels_text = entries.get(_RELS_NAME, RELS_SKELETON.encode("utf-8")).decode("utf-8")
    rels_text = _ensure_comments_rel(rels_text)
    if ex_root is not None:
        rels_text = _ensure_rel(rels_text, COMMENTS_EX_REL, "commentsExtended.xml")
    entries[_RELS_NAME] = rels_text.encode("utf-8")

    if _CT_NAME in entries:
        ct_xml = entries[_CT_NAME].decode("utf-8")
        ct_xml = _ensure_content_type(ct_xml, "/word/comments.xml", COMMENTS_CT)
        if ex_root is not None:
            ct_xml = _ensure_content_type(ct_xml, "/word/commentsExtended.xml", COMMENTS_EX_CT)
        entries[_CT_NAME] = ct_xml.encode("utf-8")

    out_path.parent.mkdir(parents=True, exist_ok=True)
    tmp_path = out_path.with_suffix(out_path.suffix + ".tmp")
    original = set(order)
    with zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
        for name in order:
            zout.writestr(name, entries[name])
        for name in entries:
            if name not in original:
                zout.writestr(name, entries[name])
    tmp_path.replace(out_path)

    return {
        "source": src_path.name,
        "output": out_path.name,
        "commentId": cid,
        "paragraph": paragraph_index,
        "start": start,
        "end": end,
        "anchorText": anchor_text,
        "author": author,
        "date": date,
        "note": note,
        "commentCount": comment_count,
        "createdPart": created_part,
        "extended": ex_root is not None,
        "paraId": para_id,
    }
