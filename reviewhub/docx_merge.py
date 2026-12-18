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
in the returned stats. Tracked changes (``w:ins`` / ``w:del``) made by the
other reviewers are merged as well:

* in-paragraph insertions / deletions are re-located in the matching base
  paragraph (using the source's pre-revision text as the alignment key), then
  written as ``w:ins`` / ``w:del`` (deleted runs get ``w:delText``) carrying
  the original author/date;
* paragraphs that exist only as pure tracked insertions are appended after
  (or before) the neighbouring base paragraph as a new ``<w:p>`` whose runs
  sit inside ``w:ins``;
* paragraphs deleted as a whole also get the paragraph mark deleted
  (``w:pPr/w:rPr/w:del``) when the source deleted the paragraph mark.

Move revisions, formatting (``rPrChange``) and table-level revisions are not
merged. Comments anchored in headers, footers, footnotes and endnotes are
merged as well: they are re-located inside the matching paragraph of the
same part kind in the base (body comments go to the body, header comments to
a matching base header, ...); comments whose part/paragraph is missing in the
base are skipped and reported.

``analyze_merge()`` runs the same matching logic without writing anything: it
reports the anticipated counts, the skipped items and **revision conflicts**
(two reviewers deleting overlapping text, inserting inside another reviewer's
deletion, or inserting different text at the same position). The merge itself
attaches these conflicts to its stats / summary.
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
COMMENTS_EX_REL = "http://schemas.microsoft.com/office/2011/relationships/commentsExtended"
COMMENTS_CT = "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"
COMMENTS_EX_CT = (
    "application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml"
)

COMMENTS_SKELETON = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    f'<w:comments xmlns:w="{W}"></w:comments>'
)
COMMENTS_EX_SKELETON = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    f'<w15:commentsEx xmlns:w15="{W15}"></w15:commentsEx>'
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
        elif tag == _q("pPr"):
            continue
        else:
            # footnote / endnote / other wrapper elements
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
        para_ids: list[str] = []
        for p in c.findall(_q("p")):
            parts: list[str] = []
            for t in p.iter(_q("t")):
                parts.append(t.text or "")
            paras.append("".join(parts))
            pid = p.get(f"{{{W14}}}paraId")
            if pid:
                para_ids.append(pid.upper())
        out[cid] = {
            "author": _attr(c, "author") or "",
            "date": _attr(c, "date") or "",
            "initials": _attr(c, "initials") or "",
            "note": "\n".join(paras).strip(),
            "paraId": para_ids[-1] if para_ids else "",
            "paraIds": para_ids,
        }
    return out


def _read_comments_ext(xml_bytes: bytes, meta: dict[str, dict]) -> dict[str, dict]:
    """Map comment id -> ``{parent, done}`` from ``word/commentsExtended.xml``."""
    try:
        root = ET.fromstring(xml_bytes)
    except ET.ParseError:
        return {}
    para_to_cid: dict[str, str] = {}
    for cid, m in meta.items():
        for pid in m.get("paraIds") or ([m["paraId"]] if m.get("paraId") else []):
            para_to_cid[pid.upper()] = cid
    ex: dict[str, tuple[str | None, bool]] = {}
    for el in root.findall(f"{{{W15}}}commentEx"):
        pid = (el.get(f"{{{W15}}}paraId") or "").upper()
        if not pid:
            continue
        parent = (el.get(f"{{{W15}}}paraIdParent") or "").upper() or None
        done = (el.get(f"{{{W15}}}done") or "").strip().lower() in ("1", "true", "on")
        ex[pid] = (parent, done)
    out: dict[str, dict] = {}
    for cid, m in meta.items():
        for pid in m.get("paraIds") or ([m["paraId"]] if m.get("paraId") else []):
            if pid.upper() in ex:
                parent_pid, done = ex[pid.upper()]
                parent_cid = para_to_cid.get(parent_pid) if parent_pid else None
                if parent_cid == cid:
                    parent_cid = None
                out[cid] = {"parent": parent_cid, "done": done}
                break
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


_COMMENT_PART_RE = re.compile(r"^word/(?:header|footer)\d*\.xml$")
_NOTE_PARTS = ("word/footnotes.xml", "word/endnotes.xml")


def _is_comment_part(name: str) -> bool:
    """True for parts whose paragraphs may carry comment anchors."""
    return name == "word/document.xml" or name in _NOTE_PARTS or bool(
        _COMMENT_PART_RE.match(name)
    )


def _part_kind(name: str) -> str:
    if name.startswith("word/header"):
        return "header"
    if name.startswith("word/footer"):
        return "footer"
    if name == "word/footnotes.xml":
        return "footnotes"
    if name == "word/endnotes.xml":
        return "endnotes"
    return "document"


def _collect_part_anchors(paras: list[ET.Element]) -> dict[str, dict]:
    """Return ``{comment_id: {para_index, para_text, start, end}}`` for *paras*."""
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
    return anchors


def _collect_source_comments(path: Path) -> list[dict]:
    """Extract comments + their anchor position from one .docx.

    Scans the body and, when present, header/footer/footnote/endnote parts.
    Each returned dict carries ``part`` (zip part name) in addition to the
    paragraph / anchor coordinates.
    """
    with zipfile.ZipFile(path) as z:
        names = set(z.namelist())
        if "word/document.xml" not in names or "word/comments.xml" not in names:
            return []
        meta = _read_comments_meta(z.read("word/comments.xml"))
        has_ext = "word/commentsExtended.xml" in names
        ext = _read_comments_ext(z.read("word/commentsExtended.xml"), meta) if has_ext else {}
        parsed_parts: list[tuple[str, list[ET.Element], dict[str, dict]]] = []
        for part in sorted(n for n in names if _is_comment_part(n)):
            raw = z.read(part)
            if part != "word/document.xml" and b"comment" not in raw:
                continue
            try:
                root = ET.fromstring(raw)
            except ET.ParseError:
                continue
            if part == "word/document.xml":
                body = root.find(_q("body"))
                container = body if body is not None else root
            else:
                container = root
            paras = list(_iter_paragraphs(container))
            parsed_parts.append((part, paras, _collect_part_anchors(paras)))

    out: list[dict] = []
    seen: set[str] = set()
    for part, paras, anchors in parsed_parts:
        for cid, m in meta.items():
            if cid in seen:
                continue
            a = anchors.get(cid)
            if a is None:
                continue
            seen.add(cid)
            plain = a["para_text"]
            ex_info = ext.get(cid, {})
            out.append({
                "cid": cid,
                "author": m["author"],
                "date": m["date"],
                "initials": m["initials"],
                "note": m["note"],
                "part": part,
                "para_index": a["para_index"],
                "para_text": plain,
                "start": a["start"],
                "end": a["end"],
                "anchor_text": plain[a["start"]:a["end"]].strip(),
                "para_count": len(paras),
                "para_id": m.get("paraId", ""),
                "parent_cid": ex_info.get("parent"),
                "done": ex_info.get("done"),
                "has_ext": has_ext,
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
# Comment targets in the base document (body + header/footer/footnote parts)
# --------------------------------------------------------------------------- #
def _load_base_extra_parts(entries: dict[str, bytes]) -> dict[str, dict]:
    """Parse header/footer/footnote/endnote parts of the base for comment anchors."""
    parts: dict[str, dict] = {}
    for name in entries:
        if not _is_comment_part(name) or name == "word/document.xml":
            continue
        try:
            text = entries[name].decode("utf-8")
            root = ET.fromstring(text)
        except (UnicodeDecodeError, ET.ParseError):
            continue
        paras = list(_iter_paragraphs(root))
        parts[name] = {
            "root": root,
            "text": text,
            "paras": paras,
            "texts": [_para_plain(p) for p in paras],
            "dirty": False,
        }
    return parts


def _resolve_comment_target(
    c: dict,
    base_paras: list[ET.Element],
    base_texts: list[str],
    extra_parts: dict[str, dict],
) -> tuple[dict | None, str]:
    """Find the base paragraph a source comment should anchor to.

    Returns ``(target, reason)`` where *target* (when found) is a dict with
    ``owner`` (``"document"`` / ``"part"``), ``para`` (the base ``w:p``),
    ``text`` (its plain text), ``pi`` (paragraph index) and, for extra parts,
    ``part`` / ``pd``.  Comments anchored in a header/footer/footnote only
    match base paragraphs in the same kind of part.
    """
    part = c.get("part") or "word/document.xml"
    if part == "word/document.xml":
        pi, _ratio = _best_para_for_comment(c, base_texts)
        if pi is None:
            return None, "底稿中未找到对应段落"
        return {
            "owner": "document", "para": base_paras[pi],
            "text": base_texts[pi], "pi": pi,
        }, ""

    kind = _part_kind(part)
    best = None
    for name, pd in extra_parts.items():
        if _part_kind(name) != kind:
            continue
        probe = dict(c)
        probe["para_count"] = max(len(pd["texts"]), 1)
        pi, ratio = _best_para_for_comment(probe, pd["texts"])
        if pi is None:
            continue
        score = (ratio, 1 if name == part else 0)
        if best is None or score > best[0]:
            best = (score, name, pd, pi)
    if best is None:
        label = {"header": "页眉", "footer": "页脚", "footnotes": "脚注", "endnotes": "尾注"}.get(
            kind, "页眉/页脚/脚注"
        )
        if not any(_part_kind(n) == kind for n in extra_parts):
            return None, f"底稿中没有{label}部件，无法定位该批注"
        return None, f"底稿的{label}中未找到对应段落"
    _score, name, pd, pi = best
    return {
        "owner": "part", "part": name, "para": pd["paras"][pi],
        "text": pd["texts"][pi], "pi": pi, "pd": pd,
    }, ""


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


def _ensure_rel(rels_xml: str, rel_type: str, target: str) -> str:
    """Ensure a relationship to *target* of *rel_type* exists in *rels_xml*."""
    if f'Target="{target}"' in rels_xml:
        return rels_xml
    ids = [int(m) for m in re.findall(r'Id="rId(\d+)"', rels_xml)]
    new_id = f"rId{max(ids, default=0) + 1}"
    entry = f'<Relationship Id="{new_id}" Type="{rel_type}" Target="{target}"/>'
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
# Tracked changes (w:ins / w:del)
# --------------------------------------------------------------------------- #
_REV_KIND = {"ins": "ins", "moveTo": "ins", "del": "del", "moveFrom": "del"}
_AUX_TAGS = {
    _q(t)
    for t in (
        "commentRangeStart",
        "commentRangeEnd",
        "commentReference",
        "bookmarkStart",
        "bookmarkEnd",
        "proofErr",
        "lastRenderedPageBreak",
    )
}


def _find_parent(root: ET.Element, target: ET.Element) -> ET.Element | None:
    for parent in root.iter():
        for child in list(parent):
            if child is target:
                return parent
    return None


def _find_all(hay: str, needle: str) -> list[int]:
    out: list[int] = []
    if not needle:
        return out
    start = 0
    while True:
        i = hay.find(needle, start)
        if i == -1:
            break
        out.append(i)
        start = i + 1
    return out


def _para_tokens(p: ET.Element) -> tuple[list[dict], dict | None]:
    """Return ``(tokens, paragraph_mark_revision)`` for paragraph *p*.

    Tokens are ``{"kind": "normal"|"ins"|"del", "text", "author", "date"}`` in
    document order; adjacent tokens with the same kind/author/date are merged.
    """
    tokens: list[dict] = []
    mark: dict | None = None
    ppr = p.find(_q("pPr"))
    if ppr is not None:
        rpr = ppr.find(_q("rPr"))
        if rpr is not None:
            for local in ("ins", "del", "moveFrom", "moveTo"):
                el = rpr.find(_q(local))
                if el is not None:
                    mark = {
                        "type": _REV_KIND[local],
                        "author": _attr(el, "author") or "",
                        "date": _attr(el, "date") or "",
                    }
                    break

    def run_text(r: ET.Element) -> str:
        parts: list[str] = []
        for ch in list(r):
            tag = ch.tag
            if tag in (_q("t"), _q("delText")):
                parts.append(ch.text or "")
            elif tag == _q("tab"):
                parts.append("\t")
            elif tag in (_q("br"), _q("cr")):
                parts.append("\n")
            elif tag == _q("noBreakHyphen"):
                parts.append("-")
        return "".join(parts)

    def walk(el: ET.Element, ctx: dict | None) -> None:
        for child in list(el):
            tag = child.tag
            if tag == _q("pPr"):
                continue
            local = tag.rsplit("}", 1)[-1]
            if local in _REV_KIND:
                walk(child, {
                    "kind": _REV_KIND[local],
                    "author": _attr(child, "author") or "",
                    "date": _attr(child, "date") or "",
                })
            elif tag == _q("r"):
                txt = run_text(child)
                if not txt:
                    continue
                kind = ctx["kind"] if ctx else "normal"
                author = ctx["author"] if ctx else ""
                date = ctx["date"] if ctx else ""
                prev = tokens[-1] if tokens else None
                if (
                    prev is not None
                    and prev["kind"] == kind
                    and prev["author"] == author
                    and prev["date"] == date
                ):
                    prev["text"] += txt
                else:
                    tokens.append({
                        "kind": kind, "text": txt, "author": author, "date": date,
                    })
            elif tag in (_q("commentRangeStart"), _q("commentRangeEnd")):
                continue
            else:
                walk(child, ctx)

    walk(p, None)
    return tokens, mark


def _collect_source_revisions(path: Path) -> tuple[list[dict], int]:
    """Collect paragraphs that carry tracked insertions/deletions.

    Each entry has ``index`` / ``count`` (paragraph position), ``tokens``,
    ``pre_text`` (normal + deleted text), ``post_text`` (normal + inserted
    text), ``para_mark`` (revision on the paragraph mark, if any), ``src_p``
    (source paragraph element) and, for pure-insertion paragraphs, the
    neighbouring paragraph texts ``prev_text`` / ``next_text``.
    """
    with zipfile.ZipFile(path) as z:
        if "word/document.xml" not in z.namelist():
            return [], 0
        root = ET.fromstring(z.read("word/document.xml"))
    body = root.find(_q("body"))
    if body is None:
        body = root
    paras = list(_iter_paragraphs(body))
    n = len(paras)
    parsed = [_para_tokens(p) for p in paras]
    posts = [
        "".join(t["text"] for t in toks if t["kind"] in ("normal", "ins"))
        for toks, _mark in parsed
    ]
    out: list[dict] = []
    for idx, (tokens, mark) in enumerate(parsed):
        if not any(t["kind"] in ("ins", "del") for t in tokens):
            continue
        pre = "".join(t["text"] for t in tokens if t["kind"] in ("normal", "del"))
        post = posts[idx]
        entry = {
            "index": idx,
            "count": n,
            "tokens": tokens,
            "para_mark": mark,
            "pre_text": pre,
            "post_text": post,
            "src_p": paras[idx],
            "prev_text": "",
            "next_text": "",
        }
        if not pre.strip() and post.strip():
            for j in range(idx - 1, -1, -1):
                if posts[j].strip():
                    entry["prev_text"] = posts[j]
                    break
            for j in range(idx + 1, n):
                if posts[j].strip():
                    entry["next_text"] = posts[j]
                    break
        out.append(entry)
    return out, n


def _map_point(opcodes, p: int, total: int, right: bool = False) -> int:
    """Map an offset in the source pre-revision text onto the base text."""
    for tag, i1, i2, j1, j2 in opcodes:
        if tag == "equal":
            if i1 <= p <= i2:
                return j1 + (p - i1)
        elif tag == "replace":
            if i1 <= p <= i2:
                if i2 == i1:
                    return j1
                return j1 + int(round((p - i1) * (j2 - j1) / (i2 - i1)))
        elif tag == "delete":
            if i1 <= p <= i2:
                return j1
        elif tag == "insert":
            if p == i1:
                return j2 if right else j1
    return total


def _plan_rev_ops(entry: dict, base_plain: str) -> tuple[list[dict], list[dict]]:
    """Plan base-text operations for one source paragraph.

    Returns ``(ops, skipped)`` where ops are ``{"type": "ins"|"del", "base",
    "end"?, "text", "author", "date", "seq"}`` in base-text coordinates.
    """
    pre = entry["pre_text"]
    opcodes = (
        None
        if pre == base_plain
        else difflib.SequenceMatcher(None, pre, base_plain, autojunk=False).get_opcodes()
    )

    def mappoint(x: int) -> int:
        if opcodes is None:
            return min(max(x, 0), len(base_plain))
        return _map_point(opcodes, x, len(base_plain))

    ops: list[dict] = []
    skipped: list[dict] = []
    pre_pos = 0
    seq = 0
    for tok in entry["tokens"]:
        kind = tok["kind"]
        text = tok["text"]
        if kind == "normal":
            pre_pos += len(text)
        elif kind == "del":
            s, e = pre_pos, pre_pos + len(text)
            pre_pos = e
            bs, be = mappoint(s), mappoint(e)
            if not (be > bs and base_plain[bs:be] == text):
                span = (0, len(base_plain)) if text.strip() and text.strip() == base_plain.strip() else None
                if span is None:
                    occs = _find_all(base_plain, text)
                    if occs:
                        best = min(occs, key=lambda i: abs(i - bs))
                        span = (best, best + len(text))
                if span is None:
                    skipped.append({
                        "author": tok["author"], "text": text,
                        "reason": "底稿中未找到被删除的文字",
                    })
                    continue
                bs, be = span
            ops.append({
                "type": "del", "base": bs, "end": be, "text": text,
                "author": tok["author"], "date": tok["date"], "seq": seq,
            })
            seq += 1
        elif kind == "ins":
            ops.append({
                "type": "ins", "base": mappoint(pre_pos), "text": text,
                "author": tok["author"], "date": tok["date"], "seq": seq,
            })
            seq += 1
    return ops, skipped


def _rev_attrs(author: str, date: str, rev_id: int) -> dict:
    attrs = {_q("id"): str(rev_id), _q("author"): author or "未署名"}
    if date:
        attrs[_q("date")] = date
    return attrs


def _make_ins(text: str, author: str, date: str, rev_id: int) -> ET.Element:
    ins = ET.Element(_q("ins"), _rev_attrs(author, date, rev_id))
    r = ET.SubElement(ins, _q("r"))
    t = ET.SubElement(r, _q("t"))
    t.text = text
    t.set(XML_SPACE, "preserve")
    return ins


def _convert_del_text(run: ET.Element) -> None:
    for i, ch in enumerate(list(run)):
        if ch.tag == _q("t"):
            new = ET.Element(_q("delText"), dict(ch.attrib))
            new.text = ch.text
            run.remove(ch)
            run.insert(i, new)


def _wrap_span(
    p: ET.Element, s: int, e: int, tag: str, author: str, date: str, rev_id: int
) -> bool:
    """Wrap base paragraph text ``[s, e)`` in a ``w:ins`` / ``w:del`` element."""
    if e <= s:
        return False
    start_s = ET.Element("__span_start__")
    end_s = ET.Element("__span_end__")
    _insert_nodes(p, s, [start_s])
    _insert_nodes(p, e, [end_s])
    ps = _find_parent(p, start_s)
    pe = _find_parent(p, end_s)
    if ps is not p or pe is not p:
        for par, el in ((ps, start_s), (pe, end_s)):
            if par is not None and el in list(par):
                par.remove(el)
        return False
    kids = list(p)
    is_, ie = kids.index(start_s), kids.index(end_s)
    runs = [c for c in kids[is_ + 1:ie] if c.tag == _q("r")]
    if not runs:
        p.remove(start_s)
        p.remove(end_s)
        return False
    if tag == "del":
        for r in runs:
            _convert_del_text(r)
    wrapper = ET.Element(_q(tag), _rev_attrs(author, date, rev_id))
    idx = list(p).index(start_s)
    p.remove(start_s)
    p.insert(idx, wrapper)
    for r in runs:
        p.remove(r)
        wrapper.append(r)
    p.remove(end_s)
    return True


def _bump_rev_author(stats: dict, name: str) -> None:
    if name and name not in stats["revAuthors"]:
        stats["revAuthors"].append(name)


def _apply_rev_ops(
    p: ET.Element,
    ops: list[dict],
    base_plain: str,
    approx: bool,
    alloc_id,
    file_name: str,
    stats: dict,
) -> int:
    """Apply planned ops to *p*; returns the number of applied revisions."""
    wraps: list[dict] = []
    inserts: list[dict] = []
    for op in ops:
        if op["type"] == "del":
            wraps.append({"kind": "del", "s": op["base"], "e": op["end"], "op": op})
            continue
        text = op["text"]
        b = op["base"]
        if approx and b + len(text) <= len(base_plain) and base_plain.startswith(text, b):
            # base already contains this text (approximate match): mark it
            wraps.append({"kind": "ins", "s": b, "e": b + len(text), "op": op})
        else:
            inserts.append(op)

    applied = 0
    removed: list[tuple[int, int]] = []
    for w in sorted(wraps, key=lambda w: (w["s"], w["e"]), reverse=True):
        op = w["op"]
        tag = w["kind"]
        if _wrap_span(p, w["s"], w["e"], tag, op["author"], op["date"], alloc_id()):
            if tag == "del":
                removed.append((w["s"], w["e"]))
                stats["revDeleted"] += 1
            else:
                stats["revInserted"] += 1
            stats["revMerged"] += 1
            applied += 1
            _bump_rev_author(stats, op["author"])
        else:
            stats["revSkipped"].append({
                "file": file_name, "author": op["author"], "text": op["text"][:60],
                "reason": "无法在底稿该段中标记修订",
            })

    def shifted(pos: int) -> int:
        for s, e in removed:
            if e <= pos:
                pos -= e - s
            elif s < pos < e:
                pos = s
        return pos

    groups: dict[int, list[dict]] = {}
    for op in inserts:
        groups.setdefault(shifted(op["base"]), []).append(op)
    for pos in sorted(groups, reverse=True):
        here = sorted(groups[pos], key=lambda o: o.get("seq", 0))
        nodes = []
        for op in here:
            nodes.append(_make_ins(op["text"], op["author"], op["date"], alloc_id()))
            stats["revInserted"] += 1
            _bump_rev_author(stats, op["author"])
        _insert_nodes(p, pos, nodes)
        stats["revMerged"] += len(nodes)
        applied += len(nodes)
    return applied


def _strip_auxiliary(el: ET.Element) -> None:
    for child in list(el):
        if child.tag in _AUX_TAGS:
            el.remove(child)
        else:
            _strip_auxiliary(child)


def _run_has_content(r: ET.Element) -> bool:
    for ch in list(r):
        if ch.tag in (_q("t"), _q("delText")):
            if ch.text:
                return True
        elif ch.tag in (_q("tab"), _q("br"), _q("cr"), _q("noBreakHyphen")):
            return True
    return False


def _build_inserted_paragraph(entry: dict, alloc_id) -> ET.Element | None:
    """Build a new ``w:p`` from a source paragraph made only of insertions."""
    src_p = entry.get("src_p")
    if src_p is None:
        return None
    ins_tokens = [t for t in entry["tokens"] if t["kind"] == "ins" and t["text"].strip()]
    default_author = (ins_tokens[0]["author"] if ins_tokens else "") or ""
    default_date = ins_tokens[0]["date"] if ins_tokens else ""

    new_p = ET.Element(_q("p"), dict(src_p.attrib))
    ppr = src_p.find(_q("pPr"))
    if ppr is not None:
        ppr_copy = deepcopy(ppr)
        rpr = ppr_copy.find(_q("rPr"))
        if rpr is not None:
            ppr_copy.remove(rpr)
        sect = ppr_copy.find(_q("sectPr"))
        if sect is not None:
            ppr_copy.remove(sect)
        new_p.append(ppr_copy)

    pending: list[tuple[ET.Element, str, str]] = []

    def flush() -> None:
        i = 0
        while i < len(pending):
            author, date = pending[i][1], pending[i][2]
            j = i
            while j < len(pending) and pending[j][1] == author and pending[j][2] == date:
                j += 1
            ins = ET.Element(_q("ins"), _rev_attrs(author, date, alloc_id()))
            for el, _a, _d in pending[i:j]:
                ins.append(el)
            new_p.append(ins)
            i = j
        pending.clear()

    for child in list(src_p):
        if child.tag == _q("pPr"):
            continue
        local = child.tag.rsplit("}", 1)[-1]
        if local in ("ins", "moveTo"):
            author = _attr(child, "author") or default_author
            date = _attr(child, "date") or default_date
            for sub in list(child):
                cp = deepcopy(sub)
                _strip_auxiliary(cp)
                if cp.tag == _q("r") and not _run_has_content(cp):
                    continue
                pending.append((cp, author, date))
        elif local in ("del", "moveFrom"):
            continue
        elif child.tag in _AUX_TAGS:
            continue
        else:
            cp = deepcopy(child)
            _strip_auxiliary(cp)
            pending.append((cp, default_author, default_date))
    flush()
    return new_p


def _mark_paragraph_deleted(
    p: ET.Element, author: str, date: str, rev_id: int
) -> None:
    """Add ``w:pPr/w:rPr/w:del`` so the paragraph mark itself is deleted."""
    ppr = p.find(_q("pPr"))
    if ppr is None:
        ppr = ET.Element(_q("pPr"))
        p.insert(0, ppr)
    rpr = ppr.find(_q("rPr"))
    if rpr is None:
        rpr = ET.Element(_q("rPr"))
        anchor = ppr.find(_q("sectPr"))
        if anchor is None:
            anchor = ppr.find(_q("pPrChange"))
        if anchor is None:
            ppr.append(rpr)
        else:
            ppr.insert(list(ppr).index(anchor), rpr)
    rpr.append(ET.Element(_q("del"), _rev_attrs(author, date, rev_id)))


def _insert_paragraph(
    body: ET.Element,
    after_el: ET.Element | None,
    before_el: ET.Element | None,
    new_p: ET.Element,
    parent_map: dict[int, ET.Element],
) -> ET.Element:
    """Insert *new_p* after *after_el* or before *before_el* (or at body end)."""
    if after_el is not None:
        parent = parent_map.get(id(after_el), body)
        idx = list(parent).index(after_el)
        parent.insert(idx + 1, new_p)
        return parent
    if before_el is not None:
        parent = parent_map.get(id(before_el), body)
        idx = list(parent).index(before_el)
        parent.insert(idx, new_p)
        return parent
    idx = len(body)
    for i, ch in enumerate(list(body)):
        if ch.tag == _q("sectPr"):
            idx = i
            break
    body.insert(idx, new_p)
    return body


def _match_entry(
    entry: dict, base_texts: list[str]
) -> tuple[int | None, bool, bool]:
    """Match a revision paragraph onto base paragraphs.

    Returns ``(base_para_index, matched_via_post_text, approximate)``.
    """
    pre = entry["pre_text"].strip()

    def probe(text: str) -> tuple[int | None, float]:
        c = {
            "para_text": text, "para_index": entry["index"],
            "para_count": entry["count"], "anchor_text": "",
            "start": 0, "end": 0,
        }
        return _best_para_for_comment(c, base_texts)

    if pre:
        pi, _r = probe(pre)
        if pi is not None:
            approximate = base_texts[pi].strip() != pre
            return pi, False, approximate
    post = entry["post_text"].strip()
    if post:
        pi, _r = probe(post)
        if pi is not None:
            return pi, True, True
    return None, False, False


def _merge_source_revisions(
    entries: list[dict],
    base_paras: list[ET.Element],
    base_texts: list[str],
    body: ET.Element,
    parent_map: dict[int, ET.Element],
    file_name: str,
    alloc_id,
    stats: dict,
) -> None:
    """Merge tracked revisions from one source document into the base."""
    if not entries:
        return
    plans = [(entry, *_match_entry(entry, base_texts)) for entry in entries]
    last_anchor: ET.Element | None = None

    for k, (entry, pi, via_post, approx) in enumerate(plans):
        tokens = entry["tokens"]
        content = [t for t in tokens if t["text"].strip()]
        only_ins = bool(content) and all(t["kind"] == "ins" for t in content)
        only_del = bool(content) and all(t["kind"] == "del" for t in content)

        if pi is None:
            if only_ins and entry["post_text"].strip():
                new_p = _build_inserted_paragraph(entry, alloc_id)
                if new_p is None:
                    continue
                after_el = last_anchor
                before_el = None
                if after_el is None and entry.get("prev_text"):
                    api, _vp, _ap = _match_entry(
                        {"pre_text": entry["prev_text"], "post_text": "",
                         "index": entry["index"], "count": entry["count"]},
                        base_texts,
                    )
                    if api is not None:
                        after_el = base_paras[api]
                if after_el is None and entry.get("next_text"):
                    api, _vp, _ap = _match_entry(
                        {"pre_text": entry["next_text"], "post_text": "",
                         "index": entry["index"], "count": entry["count"]},
                        base_texts,
                    )
                    if api is not None:
                        before_el = base_paras[api]
                if after_el is None and before_el is None:
                    for entry2, pi2, *_ in plans[k + 1:]:
                        if pi2 is not None:
                            before_el = base_paras[pi2]
                            break
                parent = _insert_paragraph(body, after_el, before_el, new_p, parent_map)
                parent_map[id(new_p)] = parent
                last_anchor = new_p
                base_paras.append(new_p)
                base_texts.append(_para_plain(new_p))
                stats["revMerged"] += 1
                stats["revInserted"] += 1
                _bump_rev_author(
                    stats,
                    next((t["author"] for t in content if t["kind"] == "ins"), ""),
                )
            else:
                stats["revSkipped"].append({
                    "file": file_name,
                    "author": content[0]["author"] if content else "",
                    "text": entry["post_text"][:60] or entry["pre_text"][:60],
                    "reason": "底稿中未找到对应段落",
                })
            continue

        p = base_paras[pi]
        base_plain = base_texts[pi]
        ops, op_skips = _plan_rev_ops(entry, base_plain)
        for sk in op_skips:
            stats["revSkipped"].append({
                "file": file_name, "author": sk["author"], "text": sk["text"][:60],
                "reason": sk["reason"],
            })
        applied = _apply_rev_ops(
            p, ops, base_plain, approx, alloc_id, file_name, stats
        )
        mark = entry.get("para_mark")
        if (
            applied
            and only_del
            and mark
            and mark.get("type") == "del"
            and not _para_plain(p).strip()
        ):
            _mark_paragraph_deleted(
                p, mark.get("author") or "", mark.get("date") or "", alloc_id()
            )
        base_texts[pi] = _para_plain(p)
        last_anchor = p


# --------------------------------------------------------------------------- #
# Dry-run analysis: anticipated counts, skipped items and revision conflicts
# --------------------------------------------------------------------------- #
CONFLICT_LABELS = {
    "overlap-delete": "两位审阅人删除了重叠的文字",
    "insert-in-delete": "一位审阅人在另一位删除的文字范围内插入了内容",
    "competing-insert": "两位审阅人在同一位置插入了内容",
}


def _plan_source_revisions(
    rev_entries: list[dict], base_texts: list[str], file_name: str
) -> tuple[list[dict], list[dict], list[dict], list[dict]]:
    """Plan a source's tracked changes against the pristine base (no mutation).

    Returns ``(planned_ops, inserted_paragraphs, skipped, approximate)``.
    """
    planned: list[dict] = []
    inserted: list[dict] = []
    skipped: list[dict] = []
    approximate: list[dict] = []
    for entry in rev_entries:
        content = [t for t in entry["tokens"] if t["text"].strip()]
        only_ins = bool(content) and all(t["kind"] == "ins" for t in content)
        pi, via_post, approx = _match_entry(entry, base_texts)
        if pi is None:
            if only_ins and entry["post_text"].strip():
                inserted.append(entry)
            else:
                skipped.append({
                    "file": file_name,
                    "author": content[0]["author"] if content else "",
                    "text": entry["post_text"][:60] or entry["pre_text"][:60],
                    "kind": "revision",
                    "reason": "底稿中未找到对应段落",
                })
            continue
        if approx or via_post:
            approximate.append({
                "file": file_name,
                "kind": "revision",
                "paragraph": pi,
                "snippet": (base_texts[pi] or "")[:80],
                "reason": (
                    "底稿中未找到修订前原文，按修订后文本近似匹配"
                    if via_post
                    else "该段与底稿文字不完全一致，修订将按近似位置并入"
                ),
            })
        ops, op_skips = _plan_rev_ops(entry, base_texts[pi])
        for op in ops:
            planned.append({**op, "para": pi, "file": file_name})
        for sk in op_skips:
            skipped.append({
                "file": file_name,
                "author": sk.get("author", ""),
                "text": sk.get("text", "")[:60],
                "kind": "revision",
                "reason": sk.get("reason", "无法并入该修订"),
            })
    return planned, inserted, skipped, approximate


def _conflict_kinds(a: dict, b: dict) -> list[str]:
    """Return the conflict types between two planned ops (same base paragraph)."""
    kinds: list[str] = []
    ta, tb = a["type"], b["type"]
    if ta == "del" and tb == "del":
        if max(a["base"], b["base"]) < min(a["end"], b["end"]):
            kinds.append("overlap-delete")
    elif ta == "ins" and tb == "ins":
        if a["base"] == b["base"]:
            kinds.append("competing-insert")
    else:
        d, ins = (a, b) if ta == "del" else (b, a)
        if d["base"] <= ins["base"] < d["end"]:
            kinds.append("insert-in-delete")
    return kinds


def _detect_conflicts(planned: list[dict], base_texts: list[str]) -> list[dict]:
    """Group overlapping / competing revisions from different source files."""
    by_para: dict[int, list[dict]] = {}
    for op in planned:
        by_para.setdefault(op["para"], []).append(op)

    conflicts: list[dict] = []
    for pi in sorted(by_para):
        ops = by_para[pi]
        groups: dict[tuple[str, str], dict] = {}
        for i in range(len(ops)):
            for j in range(i + 1, len(ops)):
                a, b = ops[i], ops[j]
                if a["file"] == b["file"]:
                    continue
                kinds = _conflict_kinds(a, b)
                if not kinds:
                    continue
                fa, fb = sorted((a["file"], b["file"]))
                entry = groups.get((fa, fb))
                if entry is None:
                    entry = {
                        "paragraph": pi,
                        "snippet": (base_texts[pi] or "")[:80],
                        "files": [fa, fb],
                        "types": [],
                        "authors": [],
                        "edits": [],
                    }
                    groups[(fa, fb)] = entry
                for kind in kinds:
                    if kind not in entry["types"]:
                        entry["types"].append(kind)
                for op in (a, b):
                    ed = {
                        "file": op["file"],
                        "author": op.get("author") or "未署名",
                        "action": "insert" if op["type"] == "ins" else "delete",
                        "text": op.get("text", "")[:60],
                    }
                    if ed not in entry["edits"]:
                        entry["edits"].append(ed)
                    if ed["author"] not in entry["authors"]:
                        entry["authors"].append(ed["author"])
        for entry in groups.values():
            entry["types"].sort()
            entry["message"] = "；".join(
                CONFLICT_LABELS.get(t, t) for t in entry["types"]
            )
            conflicts.append(entry)
    return conflicts


def analyze_merge(base_path: Path, source_paths: list[Path]) -> dict:
    """Dry-run the merge: report anticipated counts, skips and conflicts.

    Nothing is written. ``conflicts`` lists pairs of source files whose tracked
    changes overlap in the base paragraph (deleting overlapping text, inserting
    inside another reviewer's deletion, or inserting at the same position);
    ``warnings`` lists approximate paragraph matches; ``skippedItems`` lists
    comments / revisions that cannot be anchored in the base.
    """
    base_path = Path(base_path)
    with zipfile.ZipFile(base_path) as z:
        entries = {
            n: (b"" if n.endswith("/") else z.read(n)) for n in z.namelist()
        }
    if "word/document.xml" not in entries:
        raise ValueError(f"不是有效的 Word 文档（缺少 word/document.xml）: {base_path.name}")
    doc_root = ET.fromstring(entries["word/document.xml"])
    body = doc_root.find(_q("body"))
    if body is None:
        body = doc_root
    base_paras = list(_iter_paragraphs(body))
    base_texts = [_para_plain(p) for p in base_paras]
    extra_parts = _load_base_extra_parts(entries)

    all_planned: list[dict] = []
    warnings: list[dict] = []
    skipped_items: list[dict] = []
    sources_out: list[dict] = []
    authors: list[str] = []
    totals = {
        "comments": 0, "revisions": 0, "insertedParagraphs": 0,
        "approximate": 0, "skipped": 0, "authors": [],
    }

    for src in source_paths:
        src = Path(src)
        info = {
            "file": src.name, "comments": 0, "revisions": 0,
            "approximate": 0, "skipped": 0, "authors": [],
        }
        try:
            rev_entries, _rev_total = _collect_source_revisions(src)
            comments = _collect_source_comments(src)
        except (OSError, zipfile.BadZipFile, KeyError, ET.ParseError) as exc:
            info["error"] = f"无法读取文件: {exc}"
            sources_out.append(info)
            continue

        planned, inserted, rev_skips, rev_approx = _plan_source_revisions(
            rev_entries, base_texts, src.name
        )
        all_planned.extend(planned)
        info["revisions"] = len(planned) + len(inserted)
        totals["insertedParagraphs"] += len(inserted)
        info["skipped"] += len(rev_skips)
        skipped_items.extend(rev_skips)
        warnings.extend(rev_approx)

        c_approx = 0
        for c in comments:
            target, reason = _resolve_comment_target(c, base_paras, base_texts, extra_parts)
            if target is None:
                info["skipped"] += 1
                skipped_items.append({
                    "file": src.name, "kind": "comment", "author": c["author"],
                    "text": c["note"][:60], "reason": reason,
                })
                continue
            located = _locate_anchor_in_para(c, target["text"])
            if located is None:
                info["skipped"] += 1
                skipped_items.append({
                    "file": src.name, "kind": "comment", "author": c["author"],
                    "text": c["note"][:60], "reason": "目标段落为空，无法定位",
                })
                continue
            info["comments"] += 1
            if located[2]:
                c_approx += 1

        info["approximate"] = len(rev_approx) + c_approx
        info["authors"] = sorted(
            {c["author"] for c in comments if c.get("author")}
            | {op.get("author") for op in planned if op.get("author")}
        )
        for a in info["authors"]:
            if a not in authors:
                authors.append(a)
        for key in ("comments", "revisions", "approximate", "skipped"):
            totals[key] += info[key]
        sources_out.append(info)

    totals["authors"] = authors
    conflicts = _detect_conflicts(all_planned, base_texts)
    return {
        "base": base_path.name,
        "sources": sources_out,
        "totals": totals,
        "conflicts": conflicts,
        "warnings": warnings[:50],
        "warningCount": len(warnings),
        "skippedItems": skipped_items[:50],
        "skippedTotal": len(skipped_items),
    }


# --------------------------------------------------------------------------- #
# Public API
# --------------------------------------------------------------------------- #
def merge_docx_comments(
    base_path: Path,
    source_paths: list[Path],
    out_path: Path,
) -> dict:
    """Merge comments and tracked revisions from *source_paths* into a copy of *base_path*.

    Returns a stats dict with ``base``, ``output``, ``existing`` (comments the
    base already had), ``merged``, ``approximate``, ``skipped`` (list of dicts),
    ``perFile`` (file name -> merged comment count) and ``authors``; tracked
    changes are reported via ``revMerged``, ``revInserted``, ``revDeleted``,
    ``revSkipped`` (list of dicts) and ``revAuthors``; revision conflicts
    between reviewers are reported via ``conflicts`` (list of dicts).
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
        "revMerged": 0,
        "revInserted": 0,
        "revDeleted": 0,
        "revSkipped": [],
        "revAuthors": [],
        "conflicts": [],
        "threadLinked": 0,
    }

    doc_text = entries["word/document.xml"].decode("utf-8")
    doc_root = ET.fromstring(doc_text)
    body = doc_root.find(_q("body"))
    if body is None:
        body = doc_root
    base_paras = list(_iter_paragraphs(body))
    base_texts = [_para_plain(p) for p in base_paras]
    extra_parts = _load_base_extra_parts(entries)
    try:
        stats["conflicts"] = analyze_merge(base_path, source_paths).get("conflicts", [])
    except (OSError, ValueError, KeyError, ET.ParseError, zipfile.BadZipFile):
        stats["conflicts"] = []
    parent_map: dict[int, ET.Element] = {
        id(ch): parent for parent in body.iter() for ch in list(parent)
    }
    rev_ids = []
    for el in doc_root.iter():
        raw = el.get(_q("id"))
        if raw and raw.isdigit():
            rev_ids.append(int(raw))
    rev_seed = [max(rev_ids, default=0)]

    def alloc_rev_id() -> int:
        rev_seed[0] += 1
        return rev_seed[0]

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
            rev_entries, _rev_total = _collect_source_revisions(src)
        except (OSError, zipfile.BadZipFile, KeyError, ET.ParseError) as exc:
            stats["skipped"].append({
                "file": src.name, "author": "", "note": "",
                "reason": f"无法读取文件: {exc}",
            })
            stats["perFile"][src.name] = 0
            continue
        if rev_entries:
            _merge_source_revisions(
                rev_entries, base_paras, base_texts, body, parent_map,
                src.name, alloc_rev_id, stats,
            )
        try:
            comments = _collect_source_comments(src)
        except (OSError, zipfile.BadZipFile, KeyError, ET.ParseError) as exc:
            stats["skipped"].append({
                "file": src.name, "author": "", "note": "",
                "reason": f"无法读取文件: {exc}",
            })
            stats["perFile"][src.name] = 0
            continue

        # Merge parents before replies so a reply can point at its new parent paraId.
        src_by_cid = {c["cid"]: c for c in comments}

        def _thread_depth(c: dict) -> int:
            d, cur, seen = 0, c, set()
            while cur.get("parent_cid") and cur["parent_cid"] in src_by_cid and cur["cid"] not in seen:
                seen.add(cur["cid"])
                cur = src_by_cid[cur["parent_cid"]]
                d += 1
            return d

        src_map: dict[str, tuple[int, str | None]] = {}
        for c in sorted(comments, key=_thread_depth):
            target, reason = _resolve_comment_target(c, base_paras, base_texts, extra_parts)
            if target is None:
                stats["skipped"].append({
                    "file": src.name, "author": c["author"], "note": c["note"][:80],
                    "reason": reason,
                })
                continue
            located = _locate_anchor_in_para(c, target["text"])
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
            p = target["para"]
            _insert_nodes(p, s, [start_el])
            _insert_nodes(p, e, [end_el, ref_run])
            if target["owner"] == "part":
                target["pd"]["dirty"] = True
                target["pd"]["texts"][target["pi"]] = _para_plain(p)

            para_id: str | None = None
            if ex_root is None and (c.get("has_ext") or c.get("parent_cid")):
                # The base had no commentsExtended.xml but this source carries
                # reply metadata: create the part so threads survive the merge.
                ex_text = COMMENTS_EX_SKELETON
                ex_root = ET.fromstring(ex_text)
            if ex_root is not None:
                seed = f"{src.name}|{c['author']}|{c['note']}|{c['cid']}|{target['pi']}"
                para_id = _new_para_id(seed, used_para_ids)
            comments_root.append(_build_comment_element(cid, c, para_id))
            if ex_root is not None and para_id:
                ex_attrs = {
                    f"{{{W15}}}paraId": para_id,
                    f"{{{W15}}}done": "1" if c.get("done") else "0",
                }
                parent_pid = None
                if c.get("parent_cid"):
                    mapped = src_map.get(c["parent_cid"])
                    if mapped and mapped[1]:
                        parent_pid = mapped[1]
                if parent_pid:
                    ex_attrs[f"{{{W15}}}paraIdParent"] = parent_pid
                    stats["threadLinked"] = stats.get("threadLinked", 0) + 1
                ET.SubElement(ex_root, f"{{{W15}}}commentEx", ex_attrs)
            src_map[c["cid"]] = (cid, para_id)

            stats["merged"] += 1
            merged_here += 1
            if approx:
                stats["approximate"] += 1
            if c["author"] and c["author"] not in stats["authors"]:
                stats["authors"].append(c["author"])
        stats["perFile"][src.name] = merged_here

    for name, pd in extra_parts.items():
        if pd["dirty"]:
            entries[name] = _serialize_preserving_ns(pd["root"], pd["text"])

    entries["word/document.xml"] = _serialize_preserving_ns(doc_root, doc_text)
    entries["word/comments.xml"] = _serialize_preserving_ns(
        comments_root, comments_text or COMMENTS_SKELETON
    )

    rels_name = "word/_rels/document.xml.rels"
    rels_text = entries.get(rels_name, RELS_SKELETON.encode("utf-8")).decode("utf-8")
    rels_text = _ensure_comments_rel(rels_text)
    if ex_root is not None:
        rels_text = _ensure_rel(rels_text, COMMENTS_EX_REL, "commentsExtended.xml")
    entries[rels_name] = rels_text.encode("utf-8")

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
    conflicts = stats.get("conflicts", []) or []
    return {
        "base": stats.get("base", ""),
        "output": stats.get("output", ""),
        "existing": stats.get("existing", 0),
        "merged": stats.get("merged", 0),
        "approximate": stats.get("approximate", 0),
        "skipped": len(stats.get("skipped", [])),
        "perFile": stats.get("perFile", {}),
        "authors": stats.get("authors", []),
        "revMerged": stats.get("revMerged", 0),
        "revInserted": stats.get("revInserted", 0),
        "revDeleted": stats.get("revDeleted", 0),
        "revSkipped": len(stats.get("revSkipped", [])),
        "revAuthors": stats.get("revAuthors", []),
        "conflicts": len(conflicts),
        "conflictPreview": conflicts[:5],
        "threadLinked": stats.get("threadLinked", 0),
    }
