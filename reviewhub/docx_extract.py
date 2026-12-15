"""Word .docx extractor: comments, red (marked) text and browser-preview blocks."""
from __future__ import annotations

import re
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

from .extractors import is_red, normalize_color

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def _q(tag: str) -> str:
    return f"{{{W}}}{tag}"


def _attr(el: ET.Element | None, name: str) -> str | None:
    if el is None:
        return None
    return el.get(f"{{{W}}}{name}")


def _bool_prop(el: ET.Element | None) -> bool:
    if el is None:
        return False
    v = (_attr(el, "val") or "").lower()
    return v not in ("0", "false", "none", "off")


def _fmt_date(value: str | None) -> str:
    if not value:
        return ""
    # Word/WPS writes ISO-like timestamps; keep the author's local wall time
    # instead of converting time zones (WPS appends 'Z' to local times).
    return value.replace("T", " ")[:16].strip()


def _load_styles(z: zipfile.ZipFile) -> dict[str, dict]:
    if "word/styles.xml" not in z.namelist():
        return {}
    root = ET.fromstring(z.read("word/styles.xml"))
    styles: dict[str, dict] = {}
    for st in root.findall(_q("style")):
        sid = _attr(st, "styleId")
        if not sid:
            continue
        name_el = st.find(_q("name"))
        info = {"name": _attr(name_el, "val") or ""}
        ppr = st.find(_q("pPr"))
        if ppr is not None:
            jc = ppr.find(_q("jc"))
            if jc is not None:
                info["align"] = _attr(jc, "val") or ""
        styles[sid] = info
    return styles


def _classify_style(name: str) -> str:
    n = (name or "").lower()
    if "title" in n or "标题" in n:
        return "title"
    if "heading" in n or re.search(r"标题\s*\d", n):
        return "heading"
    if "list" in n or "列表" in n:
        return "list"
    if "quote" in n or "引用" in n:
        return "quote"
    return "body"


def _run_props(r: ET.Element) -> dict:
    rpr = r.find(_q("rPr"))
    color = None
    bold = italic = underline = False
    size = None
    if rpr is not None:
        color = normalize_color(_attr(rpr.find(_q("color")), "val"))
        bold = _bool_prop(rpr.find(_q("b")))
        italic = _bool_prop(rpr.find(_q("i")))
        u = rpr.find(_q("u"))
        underline = u is not None and (_attr(u, "val") or "single") != "none"
        sz = _attr(rpr.find(_q("sz")), "val")
        if sz:
            try:
                size = float(sz) / 2
            except ValueError:
                size = None
    return {"color": color, "bold": bold, "italic": italic, "underline": underline, "size": size}


def _run_text(r: ET.Element) -> str:
    parts: list[str] = []
    for ch in r:
        tag = ch.tag
        if tag == _q("t"):
            parts.append(ch.text or "")
        elif tag == _q("tab"):
            parts.append("\t")
        elif tag in (_q("br"), _q("cr")):
            parts.append("\n")
        elif tag == _q("noBreakHyphen"):
            parts.append("-")
    return "".join(parts)


def _parse_comments(z: zipfile.ZipFile) -> dict[str, dict]:
    if "word/comments.xml" not in z.namelist():
        return {}
    root = ET.fromstring(z.read("word/comments.xml"))
    out: dict[str, dict] = {}
    for c in root.findall(_q("comment")):
        cid = _attr(c, "id")
        if cid is None:
            continue
        paras = ["".join(p.itertext()).strip() for p in c.findall(_q("p"))]
        note = "\n".join(p for p in paras if p).strip()
        out[cid] = {
            "author": _attr(c, "author") or "",
            "date": _fmt_date(_attr(c, "date")),
            "note": note,
        }
    return out


def _iterate_paragraphs(container: ET.Element):
    """Yield body paragraphs in document order (including paragraphs inside tables/SDTs)."""
    for child in list(container):
        tag = child.tag
        if tag == _q("p"):
            yield child
        elif tag == _q("tbl"):
            for tr in child.findall(_q("tr")):
                for tc in tr.findall(_q("tc")):
                    yield from _iterate_paragraphs(tc)
        elif tag == _q("sdt"):
            content = child.find(_q("sdtContent"))
            if content is not None:
                yield from _iterate_paragraphs(content)


def load_docx(path: Path) -> dict:
    """Parse a .docx into records (comments + red runs) and preview blocks."""
    with zipfile.ZipFile(path) as z:
        styles = _load_styles(z)
        comments_meta = _parse_comments(z)
        root = ET.fromstring(z.read("word/document.xml"))
    body = root.find(_q("body"))
    if body is None:
        body = root

    ctx: dict = {
        "active": set(),
        "anchors": {},
        "anchorPara": {},
        "refPara": {},
    }
    blocks: list[dict] = []
    records: list[dict] = []
    para_texts: dict[int, str] = {}

    for idx, p in enumerate(_iterate_paragraphs(body)):
        ppr = p.find(_q("pPr"))
        style_id = _attr(ppr.find(_q("pStyle")), "val") if ppr is not None else None
        sinfo = styles.get(style_id or "", {})
        style_name = sinfo.get("name", "")
        cls = _classify_style(style_name)
        align = ""
        is_list = False
        if ppr is not None:
            jc = ppr.find(_q("jc"))
            if jc is not None:
                align = _attr(jc, "val") or ""
            if ppr.find(_q("numPr")) is not None:
                is_list = True
        if not align:
            align = sinfo.get("align", "")

        runs: list[dict] = []
        for el in p.iter():
            tag = el.tag
            if tag == _q("commentRangeStart"):
                cid = _attr(el, "id")
                if cid is not None:
                    ctx["active"].add(cid)
                    ctx["anchors"].setdefault(cid, "")
            elif tag == _q("commentRangeEnd"):
                cid = _attr(el, "id")
                if cid is not None:
                    ctx["active"].discard(cid)
            elif tag == _q("commentReference"):
                cid = _attr(el, "id")
                if cid is not None:
                    ctx["refPara"][cid] = idx
            elif tag == _q("r"):
                text = _run_text(el)
                if not text:
                    continue
                cids = sorted(ctx["active"])
                for cid in cids:
                    ctx["anchors"][cid] = ctx["anchors"].get(cid, "") + text
                    ctx["anchorPara"].setdefault(cid, idx)
                run = {"text": text, **_run_props(el), "commentIds": cids, "redLocator": None}
                runs.append(run)

        para_text = "".join(r["text"] for r in runs).strip()
        para_texts[idx] = para_text

        blocks.append({
            "kind": "p",
            "index": idx,
            "page": 1,
            "style": cls,
            "styleName": style_name,
            "align": align,
            "list": is_list,
            "runs": runs,
        })

        # Merge consecutive red runs into one marked span per paragraph.
        k = 0
        i = 0
        while i < len(runs):
            r = runs[i]
            if r["text"].strip() and is_red(r.get("color")):
                j = i
                group = []
                while j < len(runs) and runs[j]["text"].strip() and is_red(runs[j].get("color")):
                    group.append(runs[j])
                    j += 1
                marked_text = "".join(x["text"] for x in group).strip()
                if marked_text:
                    locator = f"red-{idx}-{k}"
                    k += 1
                    for x in group:
                        x["redLocator"] = locator
                    colors = sorted({normalize_color(x.get("color")) for x in group if x.get("color")})
                    records.append({
                        "file": path.name,
                        "page": 1,
                        "locator": locator,
                        "locatorType": "red",
                        "shapeType": "标红文本",
                        "category": "标红",
                        "fill": None,
                        "line": None,
                        "x": 0, "y": 0, "w": 0, "h": 0,
                        "text": para_text,
                        "marked": [{"text": marked_text, "color": colors[0] if colors else None}],
                        "markedText": marked_text,
                        "markedColors": colors,
                        "runs": [[runs]],
                        "note": "",
                        "author": "",
                        "commentDate": "",
                        "anchorText": "",
                        "commentGroup": None,
                        "commentCount": 1,
                    })
                i = j
            else:
                i += 1

    # One record per comment (duplicate comment texts are grouped later across files).
    preview_comments: dict[str, dict] = {}
    for cid, meta in comments_meta.items():
        anchor = ctx["anchors"].get(cid, "").strip()
        para_idx = ctx["anchorPara"].get(cid, ctx["refPara"].get(cid))
        context_text = para_texts.get(para_idx, "") if para_idx is not None else ""
        para_runs = blocks[para_idx]["runs"] if para_idx is not None and para_idx < len(blocks) else []
        locator = f"comment-{cid}"
        records.append({
            "file": path.name,
            "page": 1,
            "locator": locator,
            "locatorType": "comment",
            "shapeType": "批注",
            "category": "批注",
            "fill": None,
            "line": None,
            "x": 0, "y": 0, "w": 0, "h": 0,
            "text": context_text or anchor,
            "marked": [],
            "markedText": "",
            "markedColors": [],
            "runs": [[para_runs]] if para_runs else [],
            "note": meta["note"],
            "author": meta["author"],
            "commentDate": meta["date"],
            "anchorText": anchor,
            "commentGroup": None,
            "commentCount": 1,
        })
        preview_comments[cid] = {
            "id": cid,
            "locator": locator,
            "author": meta["author"],
            "date": meta["date"],
            "note": meta["note"],
            "anchor": anchor,
        }

    return {
        "type": "docx",
        "file": path.name,
        "pageCount": 1,
        "legend": {},
        "pages": [],
        "blocks": blocks,
        "comments": preview_comments,
        "records": records,
    }
