"""Merge comments from several annotated copies of one .docx into a single .docx.

Typical workflow: three reviewers each annotate their own copy of the same Word
document. This module picks one copy as the *base* (layout, styles, images and
existing tracked changes are kept untouched) and copies every comment from the
other copies into it. Each incoming comment is re-anchored onto the matching
paragraph / phrase of the base document:

1. match the source paragraph against the base paragraphs (exact text first,
   then fuzzy similarity, then a fallback lookup by the commented phrase);
2. locate the commented phrase inside the matched base paragraph (exact search,
   whitespace-insensitive search, and finally the whole paragraph);
3. split the surrounding runs if needed and insert ``w:commentRangeStart`` /
   ``w:commentRangeEnd`` / ``w:commentReference`` with a fresh comment id;
4. append the comment body (author / date / initials / text) to
   ``word/comments.xml`` (creating the part, its relationship and content-type
   override when the base had no comments yet). When the base carries a
   ``word/commentsExtended.xml`` (Word 2013+/WPS), a matching ``w15:commentEx``
   entry with a generated ``w14:paraId`` is added as well.

Comments whose paragraph cannot be found in the base are skipped and reported
in the returned stats. Only comments are merged; other reviewers' tracked
changes (insertions / deletions) are not merged into the base.
"""
from __future__ import annotations

import difflib
import hashlib
import re
import xml.etree.ElementTree as ET
import zipfile
from copy import deepcopy
from pathlib import Path

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W14 = "http://schemas.microsoft.com/office/word/2010/wordml"
W15 = "http://schemas.microsoft.com/office/word/2012/wordml"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"

COMMENTS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"
COMMENTS_CT = "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"
COMMENTS_EX_CT = (
    "application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml"
)

COMMENTS_SKELETON = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    f'<w:comments xmlns:w="{W}"></w:comments>'
)
RELS_SKELETON = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    "</Relationships>"
)

# fuzzy paragraph matching: minimum difflib ratio, and how much longer/shorter
# a candidate paragraph may be before it is ignored for speed.
PARA_MATCH_THRESHOLD = 0.75
_XMLNS_ATTR_RE = re.compile(r'xmlns(?::([A-Za-z_][\w.-]*))?\s*=\s*"([^"]*)"')


# --------------------------------------------------------------------------- #
# Namespace-preserving XML (de)serialization
# --------------------------------------------------------------------------- #
def _root_decls(text: str) -> list[tuple[str, str]]:
    """Return ``(prefix, uri)`` namespace declarations on the root start tag."""
    m = re.search(r"<(?![?!])[^>]+>", text)
    if not m:
        return []
    out: list[tuple[str, str]] = []
    for prefix, uri in _XMLNS_ATTR_RE.findall(m.group(0)):
        out.append((prefix or "", uri))
    return out


def _register_decls(decls: list[tuple[str, str]]) -> None:
    for prefix, uri in decls:
        if prefix == "xml":
            continue
        try:
            ET.register_namespace(prefix, uri)
        except ValueError:
            pass


def _all_decls(text: str) -> list[tuple[str, str]]:
    """All ``xmlns`` declarations in *text* (root declarations come first)."""
    return [(prefix or "", uri) for prefix, uri in _XMLNS_ATTR_RE.findall(text)]


def _serialize_preserving_ns(root: ET.Element, original_text: str) -> bytes:
    """Serialize *root* keeping the original namespace prefixes/declarations.

    ElementTree would otherwise rename prefixes to ``ns0``/``ns1`` (breaking
    attributes such as ``mc:Ignorable="w14 w15"``) and drop declarations that
    are only referenced by attribute values, so both are restored here.
    """
    decls = _root_decls(original_text)
    # Register every prefix used anywhere in the part (e.g. drawing prefixes
    # declared on inner elements), with root declarations winning conflicts.
    _register_decls(list(reversed(_all_decls(original_text))))
    text = ET.tostring(root, encoding="unicode")
    m = re.search(r"<(?![?!])[^>]+>", text)
    if m:
        tag = m.group(0)
        present = {p for p, _ in _root_decls(tag)}
        extra = "".join(
            f' xmlns:{p}="{u}"' if p else f' xmlns="{u}"'
            for p, u in decls
            if p not in present
        )
        if extra:
            if tag.endswith("/>"):
                new_tag = tag[:-2] + extra + "/>"
            else:
                new_tag = tag[:-1] + extra + ">"
            text = text[: m.start()] + new_tag + text[m.end():]
    header = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
    return (header + text).encode("utf-8")


# --------------------------------------------------------------------------- #
# XML helpers for WordprocessingML
# --------------------------------------------------------------------------- #
def _q(tag: str) -> str:
    return f"{{{W}}}{tag}"


def _attr(el: ET.Element, name: str) -> str | None:
    return el.get(_q(name))


def _iter_paragraphs(container: ET.Element):
    """Yield paragraphs in document order, descending into tables/SDTs/ins."""
    for child in list(container):
        tag = child.tag
        if tag == _q("p"):
            yield child
        elif tag == _q("tbl"):
            for tr in child.findall(_q("tr")):
                for tc in tr.findall(_q("tc")):
                    yield from _iter_paragraphs(tc)
        elif tag == _q("sdt"):
            content = child.find(_q("sdtContent"))
            if content is not None:
                yield from _iter_paragraphs(content)
        elif tag in (_q("ins"), _q("del"), _q("moveTo"), _q("moveFrom")):
            yield from _iter_paragraphs(child)


def _iter_runs(el: ET.Element, deleted: bool = False):
    """Yield ``(run, parent, deleted)`` for runs inside a paragraph, in order."""
    for child in list(el):
        tag = child.tag
        if tag in (_q("del"), _q("moveFrom")):
            yield from _iter_runs(child, True)
        elif tag == _q("r"):
            yield child, el, deleted
        elif tag == _q("pPr"):
            continue
        else:
            yield from _iter_runs(child, deleted)


def _run_segments(run: ET.Element):
    """Yield ``(child, text)`` for each text-bearing content child of a run."""
    for ch in list(run):
        tag = ch.tag
        if tag == _q("t"):
            txt = ch.text or ""
            if txt:
                yield ch, txt
        elif tag == _q("tab"):
            yield ch, "\t"
        elif tag in (_q("br"), _q("cr")):
            yield ch, "\n"
        elif tag == _q("noBreakHyphen"):
            yield ch, "-"
        elif tag == _q("delText"):
            # deleted text: only inside w:del which is skipped by _iter_runs
            continue


def _para_segments(p: ET.Element) -> list[dict]:
    """Plain-text segments of a paragraph (deleted runs excluded)."""
    segs: list[dict] = []
    pos = 0
    for run, parent, deleted in _iter_runs(p):
        if deleted:
            continue
        for child, txt in _run_segments(run):
            segs.append({
                "run": run,
                "parent": parent,
                "child": child,
                "text": txt,
                "start": pos,
                "end": pos + len(txt),
            })
            pos += len(txt)
    return segs


def _para_plain(p: ET.Element) -> str:
    return "".join(s["text"] for s in _para_segments(p))


def _insert_nodes(p: ET.Element, offset: int, nodes: list[ET.Element]) -> None:
    """Insert *nodes* (in order) at plain-text *offset* inside paragraph *p*.

    Splits a run (and its ``w:t`` text) when the offset falls in the middle of
    it, so the inserted comment range markers wrap exactly the target phrase.
    """
    segs = _para_segments(p)
    plain_len = segs[-1]["end"] if segs else 0
    if not segs or offset >= plain_len:
        if segs:
            run, parent = segs[-1]["run"], segs[-1]["parent"]
            idx = list(parent).index(run) + 1
            for k, node in enumerate(nodes):
                parent.insert(idx + k, node)
        else:
            idx = 1 if len(p) and p[0].tag == _q("pPr") else 0
            for k, node in enumerate(nodes):
                p.insert(idx + k, node)
        return
    offset = max(offset, 0)
    seg = next((s for s in segs if s["start"] <= offset < s["end"]), None)
    if seg is None:
        seg = segs[-1]
        cut = len(seg["text"])
    else:
        cut = offset - seg["start"]

    run, parent = seg["run"], seg["parent"]
    rpr = run.find(_q("rPr"))
    content = [c for c in list(run) if c is not rpr]
    ci = content.index(seg["child"])
    left = content[:ci]
    right = content[ci:]
    if cut > 0:
        child = seg["child"]
        txt = child.text or ""
        le = deepcopy(child)
        le.text = txt[:cut]
        le.set(XML_SPACE, "preserve")
        re_el = deepcopy(child)
        re_el.text = txt[cut:]
        re_el.set(XML_SPACE, "preserve")
        left = left + [le]
        right = [re_el] + right[1:]

    base_idx = list(parent).index(run)
    parent.remove(run)
    new_nodes: list[ET.Element] = []
    if left:
        lr = ET.Element(run.tag, dict(run.attrib))
        if rpr is not None:
            lr.append(deepcopy(rpr))
        for c in left:
            lr.append(deepcopy(c))
        new_nodes.append(lr)
    new_nodes.extend(nodes)
    if right:
        rr = ET.Element(run.tag, dict(run.attrib))
        if rpr is not None:
            rr.append(deepcopy(rpr))
        for c in right:
            rr.append(deepcopy(c))
        new_nodes.append(rr)
    for k, node in enumerate(new_nodes):
        parent.insert(base_idx + k, node)


# --------------------------------------------------------------------------- #
# Reading comments / anchors from a .docx
# --------------------------------------------------------------------------- #
def _read_comments_meta(xml_bytes: bytes) -> dict[str, dict]:
    root = ET.fromstring(xml_bytes)
    out: dict[str, dict] = {}
    for c in root.findall(_q("comment")):
        cid = _attr(c, "id")
        if cid is None:
            continue
        paras: list[str] = []
        for p in c.findall(_q("p")):
            parts: list[str] = []
            for t in p.iter(_q("t")):
                parts.append(t.text or "")
            paras.append("".join(parts))
        out[cid] = {
            "author": _attr(c, "author") or "",
            "date": _attr(c, "date") or "",
            "initials": _attr(c, "initials") or "",
            "note": "\n".join(paras).strip(),
        }
    return out


def _walk_events(el: ET.Element, deleted: bool = False):
    """Yield visible-text events inside a paragraph, in document order.

    * ``("text", str, deleted)``
    * ``("start", comment_id, deleted)``
    * ``("end", comment_id, deleted)``
    """
    for child in list(el):
        tag = child.tag
        if tag in (_q("del"), _q("moveFrom")):
            yield from _walk_events(child, True)
        elif tag == _q("commentRangeStart"):
            yield ("start", _attr(child, "id"), deleted)
        elif tag == _q("commentRangeEnd"):
            yield ("end", _attr(child, "id"), deleted)
        elif tag == _q("r"):
            run, _parent, run_deleted = child, el, deleted
            txt = "".join(t for _ch, t in _run_segments(child))
            if txt:
                yield ("text", txt, run_deleted)
        elif tag == _q("pPr"):
            continue
        else:
            yield from _walk_events(child, deleted)


def _collect_source_comments(path: Path) -> list[dict]:
    """Extract comments + their anchor position from one .docx."""
    with zipfile.ZipFile(path) as z:
        names = set(z.namelist())
        if "word/document.xml" not in names or "word/comments.xml" not in names:
            return []
        meta = _read_comments_meta(z.read("word/comments.xml"))
        root = ET.fromstring(z.read("word/document.xml"))
    body = root.find(_q("body"))
    if body is None:
        body = root
    paras = list(_iter_paragraphs(body))

    anchors: dict[str, dict] = {}
    for idx, p in enumerate(paras):
        parts: list[str] = []
        pos = 0
        starts: dict[str, int] = {}
        ends: dict[str, int] = {}
        for ev in _walk_events(p):
            if ev[0] == "text":
                if not ev[2]:
                    parts.append(ev[1])
                    pos += len(ev[1])
            elif ev[0] == "start" and not ev[2]:
                cid = ev[1]
                if cid is not None:
                    starts.setdefault(cid, pos)
            elif ev[0] == "end" and not ev[2]:
                cid = ev[1]
                if cid is not None:
                    ends.setdefault(cid, pos)
        plain = "".join(parts)
        for cid, s in starts.items():
            e = ends.get(cid, len(plain))
            if e < s:
                e = len(plain)
            anchors.setdefault(cid, {"para_index": idx, "para_text": plain, "start": s, "end": e})

    out: list[dict] = []
    for cid, m in meta.items():
        a = anchors.get(cid)
        if a is None:
            continue
        plain = a["para_text"]
        out.append({
            "cid": cid,
            "author": m["author"],
            "date": m["date"],
            "initials": m["initials"],
            "note": m["note"],
            "para_index": a["para_index"],
            "para_text": plain,
            "start": a["start"],
            "end": a["end"],
            "anchor_text": plain[a["start"]:a["end"]].strip(),
            "para_count": len(paras),
        })
    return out


# --------------------------------------------------------------------------- #
# Matching comments onto the base document
# --------------------------------------------------------------------------- #
def _best_para_for_comment(c: dict, base_texts: list[str]) -> tuple[int | None, float]:
    """Return ``(paragraph_index, ratio)`` of the best matching base paragraph."""
    n = len(base_texts)
    if n == 0:
        return None, 0.0
    src_text = c["para_text"].strip()
    denom = max(c["para_count"] - 1, 1)
    expected = int(round((c["para_index"] / denom) * (n - 1))) if n > 1 else 0

    if src_text:
        exact = [i for i, t in enumerate(base_texts) if t.strip() == src_text]
        if exact:
            return min(exact, key=lambda i: abs(i - expected)), 1.0
        best_i, best_r = None, 0.0
        sm = difflib.SequenceMatcher(None, autojunk=False)
        sm.set_seq2(src_text)
        for i, t in enumerate(base_texts):
            ts = t.strip()
            if not ts:
                continue
            if len(ts) > len(src_text) * 3 + 30 or len(src_text) > len(ts) * 3 + 30:
                continue
            sm.set_seq1(ts)
            if sm.quick_ratio() < PARA_MATCH_THRESHOLD:
                continue
            r = sm.ratio()
            if r > best_r + 1e-9 or (
                abs(r - best_r) <= 1e-9
                and best_i is not None
                and abs(i - expected) < abs(best_i - expected)
            ):
                best_i, best_r = i, r
        if best_i is not None and best_r >= PARA_MATCH_THRESHOLD:
            return best_i, best_r

    # fallback: look for the commented phrase itself across the base document
    anchor = c["anchor_text"]
    if len(anchor) >= 2:
        best_i, best_score = None, -1e9
        for i, t in enumerate(base_texts):
            if anchor not in t:
                continue
            ratio = difflib.SequenceMatcher(
                None, t.strip(), src_text or anchor, autojunk=False
            ).ratio()
            score = ratio - 0.001 * abs(i - expected)
            if best_i is None or score > best_score:
                best_i, best_score = i, score
        if best_i is not None:
            return best_i, 0.0
    return None, 0.0


def _locate_anchor_in_para(c: dict, base_plain: str) -> tuple[int, int, bool] | None:
    """Locate the commented phrase in *base_plain*.

    Returns ``(start, end, approximate)`` or ``None`` when the paragraph has no
    place to attach a comment (blank paragraph).
    """
    if not base_plain.strip():
        return None
    anchor = c["anchor_text"]
    if not anchor:
        return 0, len(base_plain), True
    occurrences: list[int] = []
    start = 0
    while True:
        i = base_plain.find(anchor, start)
        if i == -1:
            break
        occurrences.append(i)
        start = i + 1
    if occurrences:
        src_len = max(len(c["para_text"]), 1)
        target = (c["start"] / src_len) * len(base_plain)
        best = min(occurrences, key=lambda i: abs(i - target))
        return best, best + len(anchor), False
    # whitespace-insensitive search (Word split the phrase across runs / spaces)
    compact = [(i, ch) for i, ch in enumerate(base_plain) if not ch.isspace()]
    compact_text = "".join(ch for _i, ch in compact)
    compact_anchor = re.sub(r"\s+", "", anchor)
    if compact_anchor and compact_anchor in compact_text:
        idx = compact_text.find(compact_anchor)
        s = compact[idx][0]
        e = compact[idx + len(compact_anchor) - 1][0] + 1
        return s, e, False
    # text inside the phrase changed: anchor to the whole matched paragraph
    return 0, len(base_plain), True


# --------------------------------------------------------------------------- #
# Building comment XML / package parts
# --------------------------------------------------------------------------- #
def _initials_for(author: str) -> str:
    a = (author or "").strip()
    if not a:
        return ""
    return a[:2] if len(a) > 1 else a


def _build_comment_element(cid: int, c: dict, para_id: str | None = None) -> ET.Element:
    attrs = {
        _q("id"): str(cid),
        _q("author"): c["author"] or "未署名",
        _q("initials"): c["initials"] or _initials_for(c["author"]),
    }
    if c.get("date"):
        attrs[_q("date")] = c["date"]
    el = ET.Element(_q("comment"), attrs)
    lines = (c.get("note") or "").split("\n")
    for i, line in enumerate(lines):
        p = ET.SubElement(el, _q("p"))
        if para_id and i == len(lines) - 1:
            p.set(f"{{{W14}}}paraId", para_id)
        r = ET.SubElement(p, _q("r"))
        t = ET.SubElement(r, _q("t"))
        t.text = line
        t.set(XML_SPACE, "preserve")
    return el


def _new_para_id(seed: str, used: set[str]) -> str:
    for i in range(1000):
        h = hashlib.md5(f"{seed}#{i}".encode("utf-8")).hexdigest()[:8].upper()
        val = int(h, 16) & 0x7FFFFFFF
        pid = f"{val:08X}"
        if val and pid not in used:
            used.add(pid)
            return pid
    raise RuntimeError("无法生成唯一的段落 ID")


def _ensure_comments_rel(rels_xml: str) -> str:
    if "relationships/comments" in rels_xml and 'Target="comments.xml"' in rels_xml:
        return rels_xml
    ids = [int(m) for m in re.findall(r'Id="rId(\d+)"', rels_xml)]
    new_id = f"rId{max(ids, default=0) + 1}"
    entry = f'<Relationship Id="{new_id}" Type="{COMMENTS_REL}" Target="comments.xml"/>'
    if rels_xml.rstrip().endswith("/>"):
        idx = rels_xml.rfind("/>")
        return (
            rels_xml[:idx]
            + ">"
            + entry
            + "</Relationships>"
            + rels_xml[rels_xml.rfind("/>") + 2:]
        )
    idx = rels_xml.rfind("</Relationships>")
    if idx == -1:
        return rels_xml
    return rels_xml[:idx] + entry + rels_xml[idx:]


def _ensure_content_type(ct_xml: str, part: str, content_type: str) -> str:
    if f'PartName="{part}"' in ct_xml:
        return ct_xml
    entry = f'<Override PartName="{part}" ContentType="{content_type}"/>'
    idx = ct_xml.rfind("</Types>")
    if idx == -1:
        return ct_xml
    return ct_xml[:idx] + entry + ct_xml[idx:]


# --------------------------------------------------------------------------- #
# Public API
# --------------------------------------------------------------------------- #
def merge_docx_comments(
    base_path: Path,
    source_paths: list[Path],
    out_path: Path,
) -> dict:
    """Merge comments from *source_paths* into a copy of *base_path*.

    Returns a stats dict with ``base``, ``output``, ``existing`` (comments the
    base already had), ``merged``, ``approximate``, ``skipped`` (list of dicts),
    ``perFile`` (file name -> merged count) and ``authors``.
    """
    base_path = Path(base_path)
    out_path = Path(out_path)
    with zipfile.ZipFile(base_path) as z:
        order = list(z.namelist())
        entries = {n: (b"" if n.endswith("/") else z.read(n)) for n in order}
    if "word/document.xml" not in entries:
        raise ValueError(f"不是有效的 Word 文档（缺少 word/document.xml）: {base_path.name}")

    stats: dict = {
        "base": base_path.name,
        "output": out_path.name,
        "existing": 0,
        "merged": 0,
        "approximate": 0,
        "skipped": [],
        "perFile": {},
        "authors": [],
    }

    doc_text = entries["word/document.xml"].decode("utf-8")
    doc_root = ET.fromstring(doc_text)
    body = doc_root.find(_q("body"))
    base_paras = list(_iter_paragraphs(body if body is not None else doc_root))
    base_texts = [_para_plain(p) for p in base_paras]

    comments_text: str | None = None
    if "word/comments.xml" in entries and entries["word/comments.xml"].strip():
        comments_text = entries["word/comments.xml"].decode("utf-8")
        comments_root = ET.fromstring(comments_text)
        stats["existing"] = len(comments_root.findall(_q("comment")))
    else:
        comments_root = ET.fromstring(COMMENTS_SKELETON)

    ex_root: ET.Element | None = None
    ex_text: str | None = None
    if "word/commentsExtended.xml" in entries:
        try:
            ex_text = entries["word/commentsExtended.xml"].decode("utf-8")
            ex_root = ET.fromstring(ex_text)
        except (UnicodeDecodeError, ET.ParseError):
            ex_root = None

    existing_ids: list[int] = []
    for c in comments_root.findall(_q("comment")):
        raw = _attr(c, "id")
        if raw and raw.lstrip("-").isdigit():
            existing_ids.append(int(raw))
    next_id = max(existing_ids, default=-1) + 1

    used_para_ids: set[str] = set()
    for txt in (comments_text or "", ex_text or ""):
        used_para_ids.update(m.upper() for m in re.findall(r'paraId="([0-9A-Fa-f]{8})"', txt))

    for src in source_paths:
        src = Path(src)
        merged_here = 0
        try:
            comments = _collect_source_comments(src)
        except (OSError, zipfile.BadZipFile, KeyError, ET.ParseError) as exc:
            stats["skipped"].append({
                "file": src.name, "author": "", "note": "",
                "reason": f"无法读取文件: {exc}",
            })
            stats["perFile"][src.name] = 0
            continue

        for c in comments:
            pi, _ratio = _best_para_for_comment(c, base_texts)
            if pi is None:
                stats["skipped"].append({
                    "file": src.name, "author": c["author"], "note": c["note"][:80],
                    "reason": "底稿中未找到对应段落",
                })
                continue
            located = _locate_anchor_in_para(c, base_texts[pi])
            if located is None:
                stats["skipped"].append({
                    "file": src.name, "author": c["author"], "note": c["note"][:80],
                    "reason": "目标段落为空，无法定位",
                })
                continue
            s, e, approx = located
            cid = next_id
            next_id += 1

            start_el = ET.Element(_q("commentRangeStart"), {_q("id"): str(cid)})
            end_el = ET.Element(_q("commentRangeEnd"), {_q("id"): str(cid)})
            ref_run = ET.Element(_q("r"))
            ET.SubElement(ref_run, _q("commentReference"), {_q("id"): str(cid)})
            p = base_paras[pi]
            _insert_nodes(p, s, [start_el])
            _insert_nodes(p, e, [end_el, ref_run])

            para_id: str | None = None
            if ex_root is not None:
                seed = f"{src.name}|{c['author']}|{c['note']}|{c['cid']}|{pi}"
                para_id = _new_para_id(seed, used_para_ids)
            comments_root.append(_build_comment_element(cid, c, para_id))
            if ex_root is not None and para_id:
                ET.SubElement(
                    ex_root,
                    f"{{{W15}}}commentEx",
                    {f"{{{W15}}}paraId": para_id, f"{{{W15}}}done": "0"},
                )

            stats["merged"] += 1
            merged_here += 1
            if approx:
                stats["approximate"] += 1
            if c["author"] and c["author"] not in stats["authors"]:
                stats["authors"].append(c["author"])
        stats["perFile"][src.name] = merged_here

    entries["word/document.xml"] = _serialize_preserving_ns(doc_root, doc_text)
    entries["word/comments.xml"] = _serialize_preserving_ns(
        comments_root, comments_text or COMMENTS_SKELETON
    )

    rels_name = "word/_rels/document.xml.rels"
    rels_text = entries.get(rels_name, RELS_SKELETON.encode("utf-8")).decode("utf-8")
    entries[rels_name] = _ensure_comments_rel(rels_text).encode("utf-8")

    ct_name = "[Content_Types].xml"
    if ct_name in entries:
        ct_xml = entries[ct_name].decode("utf-8")
        ct_xml = _ensure_content_type(ct_xml, "/word/comments.xml", COMMENTS_CT)
        if ex_root is not None:
            ct_xml = _ensure_content_type(ct_xml, "/word/commentsExtended.xml", COMMENTS_EX_CT)
        entries[ct_name] = ct_xml.encode("utf-8")

    if ex_root is not None and ex_text is not None:
        entries["word/commentsExtended.xml"] = _serialize_preserving_ns(ex_root, ex_text)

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
    return stats


def summarize_merge(stats: dict) -> dict:
    """Compact JSON-safe summary (for the ``X-Merge-Summary`` header)."""
    return {
        "base": stats.get("base", ""),
        "output": stats.get("output", ""),
        "existing": stats.get("existing", 0),
        "merged": stats.get("merged", 0),
        "approximate": stats.get("approximate", 0),
        "skipped": len(stats.get("skipped", [])),
        "perFile": stats.get("perFile", {}),
        "authors": stats.get("authors", []),
    }
