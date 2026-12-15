"""PDF extractor: annotations (comments/markup) + red text spans + page render for preview."""
from __future__ import annotations

import re
import threading
from collections import OrderedDict
from pathlib import Path

import fitz  # PyMuPDF

from .extractors import is_red, normalize_color

MARKUP_TYPES = {"Highlight", "Underline", "Squiggly", "StrikeOut"}
SHAPE_NAMES = {
    "Highlight": "高亮批注",
    "Underline": "下划线批注",
    "Squiggly": "波浪线批注",
    "StrikeOut": "删除线批注",
    "Text": "便签批注",
    "FreeText": "自由文本批注",
    "Square": "矩形批注",
    "Circle": "圆形批注",
    "Ink": "手写批注",
    "Polygon": "多边形批注",
}
SKIP_TYPES = {"Popup", "Link", "Widget"}

_render_lock = threading.Lock()
_render_cache: "OrderedDict[tuple, bytes]" = OrderedDict()
_RENDER_CACHE_MAX = 24


def _fmt_pdf_date(value: str | None) -> str:
    """'D:20261215215752+08'00'' -> '2026-12-15 21:57'."""
    if not value:
        return ""
    m = re.search(r"D:(\d{4})(\d{2})(\d{2})(\d{2})(\d{2})", value)
    if not m:
        return value
    y, mo, d, h, mi = m.groups()
    return f"{y}-{mo}-{d} {h}:{mi}"


def _int_color(c: int) -> str:
    return f"#{(c & 0xFFFFFF):06x}"


def _rect_list(r: fitz.Rect) -> list[float]:
    return [round(r.x0, 2), round(r.y0, 2), round(r.x1, 2), round(r.y1, 2)]


def _annot_rects(annot) -> list[list[float]]:
    atype = annot.type[1]
    rects: list[list[float]] = []
    if atype in MARKUP_TYPES:
        verts = annot.vertices or []
        for i in range(0, len(verts) - 3, 4):
            pts = verts[i:i + 4]
            xs = [p[0] for p in pts]
            ys = [p[1] for p in pts]
            rects.append([round(min(xs), 2), round(min(ys), 2), round(max(xs), 2), round(max(ys), 2)])
    if not rects:
        rects.append(_rect_list(annot.rect))
    return rects


def _words_in_rect(page, rect: fitz.Rect) -> str:
    picked = []
    for w in page.get_text("words"):
        wr = fitz.Rect(w[:4])
        if wr.is_empty:
            continue
        cx, cy = (wr.x0 + wr.x1) / 2, (wr.y0 + wr.y1) / 2
        if cx < rect.x0 - 0.5 or cx > rect.x1 + 0.5 or cy < rect.y0 - 0.5 or cy > rect.y1 + 0.5:
            continue
        picked.append((round(cy, 1), wr.x0, w[4]))
    picked.sort()
    parts: list[str] = []
    for _cy, _x, text in picked:
        if parts and parts[-1] == text:
            continue
        parts.append(text)
    out = ""
    for part in parts:
        if out and re.match(r"[A-Za-z0-9]$", out[-1]) and re.match(r"[A-Za-z0-9]", part[0]):
            out += " "
        out += part
    return out.strip()


def _context_line(page, rect: fitz.Rect) -> str:
    best = None
    d = page.get_text("dict")
    for b in d.get("blocks", []):
        for ln in b.get("lines", []):
            lr = fitz.Rect(ln["bbox"])
            inter = lr & rect
            if inter.is_empty or inter.get_area() <= 0:
                continue
            overlap = min(lr.x1, rect.x1) - max(lr.x0, rect.x0)
            score = overlap if overlap > 0 else inter.get_area()
            text = "".join(s.get("text", "") for s in ln.get("spans", [])).strip()
            if not text:
                continue
            if best is None or score > best[0]:
                best = (score, text)
    return best[1] if best else ""


def _anchor_text(page, rects: list[list[float]]) -> str:
    parts = []
    for r in rects:
        rect = fitz.Rect(*r)
        text = _words_in_rect(page, rect)
        if not text:
            text = page.get_textbox(rect).strip()
        text = re.sub(r"\s+", " ", text).strip()
        if text and text not in parts:
            parts.append(text)
    return " ".join(parts)


def load_pdf(path: Path) -> dict:
    doc = fitz.open(path)
    pdf_pages: list[dict] = []
    records: list[dict] = []

    for pi in range(len(doc)):
        page = doc.load_page(pi)
        pno = pi + 1
        pdf_pages.append({
            "page": pno,
            "width": round(page.rect.width, 2),
            "height": round(page.rect.height, 2),
        })

        # ---- annotations ----
        annots = list(page.annots() or [])
        for annot in annots:
            atype = annot.type[1]
            if atype in SKIP_TYPES:
                continue
            info = annot.info
            rects = _annot_rects(annot)
            content = (info.get("content") or "").strip()
            author = (info.get("title") or "").strip()
            date = _fmt_pdf_date(info.get("modDate") or info.get("creationDate"))
            anchor = ""
            context = ""
            if atype in MARKUP_TYPES:
                anchor = _anchor_text(page, rects)
                context = _context_line(page, annot.rect)
            shape_name = SHAPE_NAMES.get(atype, f"{atype}批注")
            records.append({
                "file": path.name,
                "page": pno,
                "locator": f"annot-{annot.xref}",
                "locatorType": "comment",
                "shapeType": shape_name,
                "category": "批注",
                "fill": None,
                "line": None,
                "x": round(annot.rect.x0, 2), "y": round(annot.rect.y0, 2),
                "w": round(annot.rect.width, 2), "h": round(annot.rect.height, 2),
                "rects": rects,
                "text": context or anchor or content,
                "marked": [],
                "markedText": "",
                "markedColors": [],
                "runs": [],
                "note": content,
                "author": author,
                "commentDate": date,
                "anchorText": anchor,
                "commentGroup": None,
                "commentCount": 1,
            })

        # ---- red text spans ----
        red_no = 0
        d = page.get_text("dict")
        for b in d.get("blocks", []):
            for ln in b.get("lines", []):
                spans = ln.get("spans", [])
                if not spans:
                    continue
                runs_all = []
                for s in spans:
                    text = s.get("text", "")
                    if not text:
                        continue
                    runs_all.append({
                        "text": text,
                        "color": _int_color(s.get("color", 0)),
                        "bold": bool(s.get("flags", 0) & 16),
                        "italic": bool(s.get("flags", 0) & 2),
                        "underline": False,
                        "size": round(float(s.get("size", 0)), 1) or None,
                    })
                line_text = "".join(r["text"] for r in runs_all).strip()
                if not line_text:
                    continue
                i = 0
                while i < len(runs_all):
                    r = runs_all[i]
                    if r["text"].strip() and is_red(r["color"]):
                        j = i
                        group = []
                        while j < len(runs_all) and runs_all[j]["text"].strip() and is_red(runs_all[j]["color"]):
                            group.append(runs_all[j])
                            j += 1
                        marked_text = "".join(x["text"] for x in group).strip()
                        if marked_text:
                            red_bboxes = []
                            run_idx = -1
                            for s in spans:
                                if not s.get("text"):
                                    continue
                                run_idx += 1
                                if i <= run_idx < j:
                                    red_bboxes.append(_rect_list(fitz.Rect(s["bbox"])))
                            colors = sorted({normalize_color(x["color"]) for x in group if x.get("color")})
                            locator = f"red-{pno}-{red_no}"
                            red_no += 1
                            rects = red_bboxes or [[0, 0, 0, 0]]
                            x0 = min(r[0] for r in rects)
                            y0 = min(r[1] for r in rects)
                            x1 = max(r[2] for r in rects)
                            y1 = max(r[3] for r in rects)
                            records.append({
                                "file": path.name,
                                "page": pno,
                                "locator": locator,
                                "locatorType": "red",
                                "shapeType": "标红文本",
                                "category": "标红",
                                "fill": None,
                                "line": None,
                                "x": round(x0, 2),
                                "y": round(y0, 2),
                                "w": round(x1 - x0, 2),
                                "h": round(y1 - y0, 2),
                                "rects": red_bboxes,
                                "text": line_text,
                                "marked": [{"text": marked_text, "color": colors[0] if colors else None}],
                                "markedText": marked_text,
                                "markedColors": colors,
                                "runs": [[runs_all]],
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

    doc.close()
    return {
        "type": "pdf",
        "file": path.name,
        "pageCount": len(pdf_pages),
        "legend": {},
        "pages": [],
        "blocks": [],
        "comments": {},
        "pdfPages": pdf_pages,
        "records": records,
    }


def render_page_png(path: Path, page_no: int, scale: float = 1.5) -> bytes:
    """Render one PDF page to PNG bytes (cached)."""
    path = Path(path)
    st = path.stat()
    key = (str(path), st.st_mtime_ns, st.st_size, int(page_no), round(float(scale), 2))
    with _render_lock:
        if key in _render_cache:
            _render_cache.move_to_end(key)
            return _render_cache[key]
    doc = fitz.open(path)
    try:
        if page_no < 1 or page_no > len(doc):
            raise ValueError("page out of range")
        page = doc.load_page(page_no - 1)
        pix = page.get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=False)
        data = pix.tobytes("png")
    finally:
        doc.close()
    with _render_lock:
        _render_cache[key] = data
        while len(_render_cache) > _RENDER_CACHE_MAX:
            _render_cache.popitem(last=False)
    return data


def render_page_jpeg(path: Path, page_no: int, scale: float = 2.0, quality: int = 82) -> bytes:
    """Render one PDF page to JPEG bytes (cached).

    Used when embedding page images into the offline HTML snapshot: JPEG keeps
    photo-heavy pages an order of magnitude smaller than PNG.
    """
    path = Path(path)
    st = path.stat()
    key = (str(path), st.st_mtime_ns, st.st_size, int(page_no), round(float(scale), 2), "jpg", int(quality))
    with _render_lock:
        if key in _render_cache:
            _render_cache.move_to_end(key)
            return _render_cache[key]
    doc = fitz.open(path)
    try:
        if page_no < 1 or page_no > len(doc):
            raise ValueError("page out of range")
        page = doc.load_page(page_no - 1)
        pix = page.get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=False)
        data = pix.tobytes("jpg", jpg_quality=quality)
    finally:
        doc.close()
    with _render_lock:
        _render_cache[key] = data
        while len(_render_cache) > _RENDER_CACHE_MAX:
            _render_cache.popitem(last=False)
    return data
