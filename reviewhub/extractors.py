"""Document extractors.

Unified record model (one row in the Excel export):

    {
        "key": "file::page:shape_id",
        "file": "a.eddx",
        "page": 1,
        "locator": "126",            # shape id for eddx, paragraph/comment id later
        "locatorType": "shape",
        "shapeType": "Shape",
        "category": "手动操作",
        "fill": "#ffc0be",
        "line": "#101843",
        "x": 663.0, "y": 859.9, "w": 242.6, "h": 56.6,
        "text": "确认XXX信号出现；",
        "marked": [{"text": "XXX", "color": "#ff0000"}],
        "markedText": "XXX",
        "runs": [[{"text": "确认", "color": "#191919"}, {"text": "XXX", "color": "#ff0000"}]],
        "note": "",                  # Word/PDF comment body
        "author": "",                # Word/PDF comment author
        "commentDate": "",           # Word/PDF comment timestamp
        "anchorText": "",            # text the comment is anchored to
        "revisionText": "",          # changed text of a Word tracked change
        "revisionType": "",          # "insert" | "delete" for Word tracked changes
        "commentGroup": None,        # duplicate-comment consolidation (comments only)
        "commentCount": 1,           # duplicate-comment consolidation (comments only)
        "similarGroup": None,        # near-identical comment clusters (comments only)
        "similarCount": 0,           # occurrences in the similarity cluster
        "similarFiles": [...],       # files involved in the similarity cluster
        "similarTexts": [...],       # distinct phrases inside the similarity cluster
    }

Text screening applies ONLY to comment bodies; diagram/shape text is never
deduplicated. Exact duplicates are grouped across the selected files by
``group_duplicate_comments(records)``; near-identical wording is then clustered by
``cluster_similar_comments(records)``.
"""
from __future__ import annotations

import difflib
import re
import unicodedata
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

# Fallback mapping: fill colour (RGB) -> category, derived from the sample's legend.
# A legend inside the file always takes precedence over this table.
DEFAULT_LEGEND = {
    ("#ffff00", ""): "前提条件确认",
    ("#92d050", ""): "自动动作",
    ("#ffffff", "#00b0f0"): "启动过程中小阶段名称",
    ("#ffc0be", ""): "手动操作",
    ("#7ba9e1", ""): "待确定状态或参数",
    ("#fe9d17", ""): "备注信息",
    ("#b0bffe", ""): "主要阶段名称",
}

LEGEND_CATEGORY_FIELD = "category"

# How a shape got its category (stored as ``categorySource``):
#   "legend"       exact (fill, line) or fill-only hit in the file's own legend
#   "near"         fuzzy fill colour match within tolerance  -> LOW confidence
#   "default"      no file legend; matched the built-in colour table -> LOW confidence
#   "shared"       borrowed from a sibling eddx's file legend
#   "shared-near"  fuzzy match against a shared legend -> LOW confidence
#   "manual"       user override / template / copied from another file
#   "none"         no category matched (e.g. 未分类, connectors)
LOW_CONFIDENCE_SOURCES = ("near", "default", "shared-near")


def normalize_color(value: str | None) -> str | None:
    """Normalize '#AARRGGBB' / '#RRGGBB' / 'RRGGBB' to '#rrggbb'."""
    if not value:
        return None
    v = value.strip().lstrip("#").lower()
    if re.fullmatch(r"[0-9a-f]{8}", v):
        v = v[2:]
    if re.fullmatch(r"[0-9a-f]{6}", v):
        return "#" + v
    return None


def is_red(color: str | None) -> bool:
    """Loose red detection: clearly red hue, e.g. #ff0000, #c00000, #e03030."""
    c = normalize_color(color)
    if not c:
        return False
    r, g, b = int(c[1:3], 16), int(c[3:5], 16), int(c[5:7], 16)
    return r >= 120 and r - g >= 60 and r - b >= 60 and g <= 110 and b <= 110


def _text_value(elem: ET.Element | None) -> float | None:
    if elem is None:
        return None
    v = elem.get("V")
    if v is None:
        return None
    try:
        return float(v)
    except ValueError:
        return None


def _shape_bbox(shape: ET.Element, s_type: str) -> dict:
    if s_type == "ConnectLine":
        cp = shape.find("ConPoints")
        if cp is not None:
            bx, by = _text_value(cp.find("BeginX")), _text_value(cp.find("BeginY"))
            ex, ey = _text_value(cp.find("EndX")), _text_value(cp.find("EndY"))
            if None not in (bx, by, ex, ey):
                x, y = min(bx, ex), min(by, ey)
                return {"x": x, "y": y, "w": abs(ex - bx), "h": abs(ey - by),
                        "points": [[bx, by], [ex, ey]]}
    tf = shape.find("Transform")
    w = _text_value(tf.find("Width")) if tf is not None else None
    h = _text_value(tf.find("Height")) if tf is not None else None
    gx = _text_value(tf.find("GPinX")) if tf is not None else None
    gy = _text_value(tf.find("GPinY")) if tf is not None else None
    lx = _text_value(tf.find("LocPinX")) if tf is not None else None
    ly = _text_value(tf.find("LocPinY")) if tf is not None else None
    w = w or 0.0
    h = h or 0.0
    gx = gx or 0.0
    gy = gy or 0.0
    lx = lx if lx is not None else w / 2
    ly = ly if ly is not None else h / 2
    return {"x": gx - lx, "y": gy - ly, "w": w, "h": h}


# Edraw EDDX line-pattern IDs → CSS stroke-dasharray.
# ID 1 = solid, 2 = dashed, 3 = dotted, 4 = dash-dot, 5 = dash-dot-dot.
# The dasharray is expressed in em units so it scales with stroke-width.
EDDX_DASH_PATTERNS = {
    "1": "",
    "2": "6 4",
    "3": "2 3",
    "4": "6 3 2 3",
    "5": "6 3 2 3 2 3",
}


def _shape_style(shape: ET.Element) -> dict:
    out = {"fill": None, "line": None, "lineWidth": 1.0, "hasLine": False, "dash": ""}
    sf = shape.find("ShapeFormat")
    if sf is None:
        return out
    ff = sf.find("FillFormat")
    if ff is not None and (ff.get("Type") or "").lower() not in ("none",):
        c = ff.find("Color")
        out["fill"] = normalize_color(c.get("V")) if c is not None else None
    lf = sf.find("LineFormat")
    if lf is not None:
        lfs = lf.find("LineFill")
        if lfs is not None:
            c = lfs.find("Color")
            if c is not None:
                out["line"] = normalize_color(c.get("V"))
                out["hasLine"] = True
        lw = _text_value(lf.find("LineWeight"))
        if lw:
            out["lineWidth"] = lw
        lp = lf.find("LinePattern")
        if lp is not None:
            lp_id = lp.get("ID") or "1"
            out["dash"] = EDDX_DASH_PATTERNS.get(lp_id, "")
    return out


def _parse_text_blocks(shape: ET.Element) -> list[dict]:
    """Return [{paragraphs: [[{text,color,size,family,bold}...]...]}] per TextBlock."""
    blocks = []
    for tb in shape.findall("./Texts/Text/TextBlock"):
        default_color = normalize_color(tb.find("Color").get("V")) if tb.find("Color") is not None else None
        chars: dict[str, dict] = {}
        for ch in tb.findall("Character"):
            chars[ch.get("IX") or "0"] = {
                "color": normalize_color(ch.get("Color")) or default_color,
                "size": float(ch.get("Size")) if ch.get("Size") else None,
                "family": ch.get("Family"),
                "bold": ch.get("Style") == "1",
            }
        paragraphs = []
        for pp in tb.findall("./Text/pp"):
            runs = []
            for tp in pp.findall("tp"):
                text = "".join(tp.itertext())
                if not text:
                    continue
                style = chars.get(tp.get("CX") or "0", {})
                runs.append({
                    "text": text,
                    "color": style.get("color") or default_color or "#191919",
                    "size": style.get("size"),
                    "family": style.get("family"),
                    "bold": bool(style.get("bold")),
                })
            paragraphs.append(runs)
        if paragraphs:
            blocks.append({"paragraphs": paragraphs})
    return blocks


def _plain_text(blocks: list[dict]) -> str:
    lines = []
    for block in blocks:
        for para in block["paragraphs"]:
            line = "".join(r["text"] for r in para).strip()
            if line:
                lines.append(line)
    return "\n".join(lines)


def _color_distance(a: str | None, b: str | None) -> float:
    """Return 0..1 normalised RGB distance between two '#rrggbb' colours (None -> max)."""
    ca, cb = normalize_color(a), normalize_color(b)
    if not ca or not cb:
        return 1.0
    ra, ga, ba = int(ca[1:3], 16), int(ca[3:5], 16), int(ca[5:7], 16)
    rb, gb, bb = int(cb[1:3], 16), int(cb[3:5], 16), int(cb[5:7], 16)
    return (abs(ra - rb) + abs(ga - gb) + abs(ba - bb)) / (255 * 3)


def _near_color(c: str | None, candidates: dict[str, str], tol: float = 0.04) -> str | None:
    """Best fuzzy match of ``c`` among candidate colour keys within ``tol``."""
    if not c:
        return None
    best, best_d = None, tol + 1e-9
    for key in candidates:
        d = _color_distance(c, key)
        if d < best_d:
            best, best_d = key, d
    return best


def _detect_legend(shapes: list[dict]) -> tuple[dict[tuple[str, str], str], dict[str, str], set[str]]:
    """Discover the file's colour -> category legend.

    Robust to several common legend layouts (the old code only handled
    "colon-prefixed label with a swatch on its left"):

    * labels may or may not be prefixed with a colon;
    * the swatch may sit to the LEFT, RIGHT, ABOVE or BELOW the label;
    * swatches are small, text-less, solid-colour shapes.

    Returns (exact mapping keyed by (fill, line), fill-only fallback mapping,
    excluded ids). The fill-only fallback handles shapes that keep the fill
    colour but use a different border colour than the legend swatch.
    """
    mapping: dict[tuple[str, str], str] = {}
    excluded: set[str] = set()

    # Candidate swatches: text-less shapes with a non-white fill. Legend chips are
    # typically small, but real files use swatches up to ~100px, so do not over-filter
    # on size — the geometric alignment below is what separates a swatch from a box.
    # A white-fill swatch is allowed only when it carries a border colour (e.g. the
    # "阶段名称" swatch is white with a blue outline); pure white with no line is noise.
    swatches = [
        s for s in shapes
        if not s["text"].strip()
        and s["fill"]
        and (s["fill"] != "#ffffff" or s["line"])
        and min(s["w"], s["h"]) <= 120
    ]
    # Candidate labels: short text pieces that are not obviously diagram nodes.
    labels = [
        s for s in shapes
        if s["text"].strip() and len(s["text"].strip()) <= 12
    ]

    # Prefer colon-prefixed labels (strong signal), then fall back to any label.
    for label in sorted(labels, key=lambda s: (not s["text"].strip().startswith(("：", ":")), s["id"])):
        name = label["text"].strip().lstrip("：:").strip()
        if not name:
            continue
        lcy = label["y"] + label["h"] / 2
        best = None
        for sw in swatches:
            if sw["id"] in excluded or sw["id"] == label["id"]:
                continue
            scy = sw["y"] + sw["h"] / 2
            # Horizontal swatch-to-label gap, using label's left edge vs swatch's
            # right edge (robust to wide left-aligned labels), and the reverse for
            # a swatch on the right of the label.
            gap_left = label["x"] - (sw["x"] + sw["w"])   # swatch left of label
            gap_right = sw["x"] - (label["x"] + label["w"])  # swatch right of label
            if abs(scy - lcy) <= 30:
                if -30 <= gap_left <= 80:
                    dist = abs(gap_left) + abs(scy - lcy)
                elif -80 <= gap_right <= 30:
                    dist = abs(gap_right) + abs(scy - lcy)
                else:
                    continue
            else:
                # Vertical: swatch above/below the label, x roughly aligned.
                lcx = label["x"] + label["w"] / 2
                scx = sw["x"] + sw["w"] / 2
                gap_up = label["y"] - (sw["y"] + sw["h"])
                gap_down = sw["y"] - (label["y"] + label["h"])
                if abs(scx - lcx) <= 40 and (-40 <= gap_up <= 40 or -40 <= gap_down <= 40):
                    dist = min(abs(gap_up), abs(gap_down)) + abs(scx - lcx)
                else:
                    continue
            if best is None or dist < best[0]:
                best = (dist, sw)
        if best is not None:
            sw = best[1]
            mapping[(sw["fill"], sw["line"] or "")] = name
            excluded.add(sw["id"])
            excluded.add(label["id"])

    # Legend title shapes ("图例" / "Legend") are noise for extraction.
    for s in shapes:
        if "图例" in s["text"] or "legend" in s["text"].lower():
            excluded.add(s["id"])

    fill_map: dict[str, str] = {}
    fill_conflict: set[str] = set()
    for (fill, _line), name in mapping.items():
        if not fill or fill == "#ffffff":
            continue
        if fill in fill_map and fill_map[fill] != name:
            fill_conflict.add(fill)
        fill_map[fill] = name
    for fill in fill_conflict:
        fill_map.pop(fill, None)
    return mapping, fill_map, excluded


def _shape_to_dict(shape: ET.Element) -> dict:
    s_type = shape.get("Type") or "Shape"
    bbox = _shape_bbox(shape, s_type)
    style = _shape_style(shape)
    blocks = _parse_text_blocks(shape)
    item = {
        "id": shape.get("ID") or "",
        "type": s_type,
        "name": shape.get("Name") or shape.get("NameU") or "",
        "x": round(bbox["x"], 2), "y": round(bbox["y"], 2),
        "w": round(bbox["w"], 2), "h": round(bbox["h"], 2),
        "fill": style["fill"],
        "line": style["line"],
        "lineWidth": style["lineWidth"],
        "hasLine": style["hasLine"],
        "dash": style["dash"],
        "blocks": blocks,
        "text": _plain_text(blocks),
        "category": "",
        "categorySource": "none",
        "kind": "connector" if s_type == "ConnectLine" else "shape",
    }
    if "points" in bbox:
        item["points"] = [[round(p[0], 2), round(p[1], 2)] for p in bbox["points"]]
    return item


def load_eddx(path: Path) -> dict:
    """Parse an .eddx file into pages/shapes plus extracted records."""
    pages = []
    doc_xml = None
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
        page_names = sorted(
            (n for n in names if re.fullmatch(r"pages/page\d+\.xml", n)),
            key=lambda n: int(re.search(r"(\d+)", n).group(1)),
        )
        for pname in page_names:
            page_no = int(re.search(r"(\d+)", pname).group(1))
            root = ET.fromstring(z.read(pname))
            shapes = [_shape_to_dict(s) for s in root.findall("Shape")]
            pages.append({"page": page_no, "shapes": shapes})
        if "document.xml" in names:
            doc_xml = z.read("document.xml").decode("utf-8", "replace")

    page_count = 1
    if doc_xml:
        m = re.search(r"<Pages V=\"(\d+)\"", doc_xml)
        if m:
            page_count = int(m.group(1))

    all_records: list[dict] = []
    legend_info = {}
    for pg in pages:
        shapes = pg["shapes"]
        mapping, fill_map, excluded = _detect_legend(shapes)
        has_file_legend = bool(mapping)
        source = "file legend" if has_file_legend else "built-in default"
        if not has_file_legend:
            mapping = DEFAULT_LEGEND
            fill_map = {k[0]: v for k, v in DEFAULT_LEGEND.items() if k[0] != "#ffffff"}
        legend_info[str(pg["page"])] = {
            "source": source,
            "categories": {f"{k[0]}|{k[1]}": v for k, v in mapping.items()},
        }
        for s in shapes:
            key_colors = (s["fill"] or "", s["line"] or "")
            cat = mapping.get(key_colors, "")
            cat_source = "legend" if cat else "none"
            if not cat and s["fill"]:
                cat = mapping.get((s["fill"], "")) or fill_map.get(s["fill"], "")
                if cat:
                    cat_source = "legend"
            # Fuzzy fallback: some shapes differ from the legend swatch by a hair
            # (e.g. slight RGB drift). Match on fill colour within a small tolerance.
            if not cat and s["fill"] and fill_map:
                near = _near_color(s["fill"], fill_map)
                if near:
                    cat = fill_map[near]
                    cat_source = "near"
            if cat and not has_file_legend:
                # Matched the built-in fallback table, not this file's own legend.
                cat_source = "default"
            s["category"] = cat
            s["categorySource"] = cat_source
            s["isLegend"] = s["id"] in excluded
            if s["id"] in excluded:
                continue
            marked = []
            for block in s["blocks"]:
                for para in block["paragraphs"]:
                    for run in para:
                        if run["text"].strip() and is_red(run["color"]):
                            marked.append({"text": run["text"], "color": run["color"]})
            if not s["text"].strip() and not marked and s["kind"] != "connector":
                continue
            if s["kind"] == "connector" and not s["text"].strip():
                continue
            all_records.append({
                "file": path.name,
                "page": pg["page"],
                "locator": s["id"],
                "locatorType": "shape",
                "shapeType": s["type"],
                "category": s["category"] or ("连接线" if s["kind"] == "connector" else "未分类"),
                "categorySource": s["categorySource"] if s["category"] else "none",
                "fill": s["fill"],
                "line": s["line"],
                "x": s["x"], "y": s["y"], "w": s["w"], "h": s["h"],
                "text": s["text"],
                "marked": marked,
                "markedText": " | ".join(m["text"].strip() for m in marked),
                "markedColors": sorted({m["color"] for m in marked}),
                "runs": [b["paragraphs"] for b in s["blocks"]],
                "note": "",
                "author": "",
                "commentDate": "",
                "anchorText": "",
                "commentGroup": None,
                "commentCount": 1,
            })

    for r in all_records:
        r["key"] = f"{r['file']}::{r['page']}:{r['locator']}"

    return {
        "type": "eddx",
        "file": path.name,
        "pageCount": page_count,
        "legend": legend_info,
        "pages": pages,
        "records": all_records,
    }


def _legend_maps_from_categories(
    categories: dict[str, str],
) -> tuple[dict[tuple[str, str], str], dict[str, str]]:
    """Convert ``{"fill|line": category}`` into (exact mapping, fill-only map)."""
    mapping: dict[tuple[str, str], str] = {}
    fill_map: dict[str, str] = {}
    conflict: set[str] = set()
    for key, cat in (categories or {}).items():
        fill, _, line = str(key).partition("|")
        mapping[(fill, line)] = cat
        if fill and fill != "#ffffff":
            if fill in fill_map and fill_map[fill] != cat:
                conflict.add(fill)
            fill_map[fill] = cat
    for fill in conflict:
        fill_map.pop(fill, None)
    return mapping, fill_map


def apply_shared_legend(
    res: dict, categories: dict[str, str], *, source_files: list[str] | None = None
) -> int:
    """Re-categorise an eddx result using another file's legend.

    *categories* uses the same ``"fill|line" -> category`` layout as
    ``res["legend"][page]["categories"]``.  Only pages that fell back to the
    built-in colour table are touched (a file with its own legend is never
    overwritten), and only shapes whose source is ``default`` / ``none`` /
    ``near``.  Returns the number of shapes whose category changed.
    """
    if res.get("type") != "eddx" or not categories:
        return 0
    mapping, fill_map = _legend_maps_from_categories(categories)
    legend = res.get("legend") or {}
    changed = 0
    for pg in res.get("pages", []):
        info = legend.get(str(pg.get("page")))
        if not info or info.get("source") != "built-in default":
            continue
        page_changed = 0
        for s in pg.get("shapes", []):
            if s.get("isLegend") or s.get("kind") == "connector":
                continue
            if s.get("categorySource") not in ("default", "none", "near"):
                continue
            cat = mapping.get((s.get("fill") or "", s.get("line") or ""), "")
            src = "shared" if cat else "none"
            if not cat and s.get("fill"):
                cat = mapping.get((s["fill"], "")) or fill_map.get(s["fill"], "")
                if cat:
                    src = "shared"
            if not cat and s.get("fill") and fill_map:
                near = _near_color(s["fill"], fill_map)
                if near:
                    cat = fill_map[near]
                    src = "shared-near"
            if not cat:
                continue
            if s.get("category") == cat and s.get("categorySource") == src:
                continue
            s["category"] = cat
            s["categorySource"] = src
            changed += 1
            page_changed += 1
        if page_changed:
            info["source"] = "shared legend"
            info["sharedFrom"] = list(source_files or [])
            info["categories"] = dict(categories)

    if changed:
        by_loc = {}
        for pg in res.get("pages", []):
            for s in pg.get("shapes", []):
                by_loc[(str(pg.get("page")), str(s.get("id")))] = s
        for rec in res.get("records", []):
            if rec.get("locatorType") != "shape":
                continue
            s = by_loc.get((str(rec.get("page")), str(rec.get("locator"))))
            if s is None:
                continue
            rec["category"] = s.get("category") or "未分类"
            rec["categorySource"] = s.get("categorySource", "none")
    return changed


def group_duplicate_comments(records: list[dict]) -> None:
    """Consolidate identical comment bodies across the selected files (comments only).

    Mutates records in place: sets ``commentGroup`` (1-based group id, only for
    groups with >1 occurrence), ``commentCount`` and ``commentFiles``. Non-comment
    records are reset and never receive a group.
    """
    for r in records:
        r["commentGroup"] = None
        r["commentCount"] = 1
        r.pop("commentFiles", None)

    norm = lambda text: re.sub(r"\s+", "", text or "").lower()
    groups: dict[str, list[dict]] = {}
    for r in records:
        if r.get("locatorType") != "comment":
            continue
        key = norm(r.get("note", ""))
        if key:
            groups.setdefault(key, []).append(r)

    gid = 0
    for members in groups.values():
        if len(members) <= 1:
            continue
        gid += 1
        files = sorted({m["file"] for m in members})
        for m in members:
            m["commentGroup"] = gid
            m["commentCount"] = len(members)
            m["commentFiles"] = files


SIMILAR_COMMENT_THRESHOLD = 0.62
SIMILAR_CONTEXT_BODY_THRESHOLD = 0.5
SIMILAR_CONTEXT_MIN_BODY = 3
SIMILAR_CONTEXT_THRESHOLD = 0.8

# Strictness presets: (body threshold, context-rescue body floor)
SIMILAR_LEVELS: dict[str, tuple[float, float]] = {
    "strict": (0.72, 0.60),
    "standard": (0.62, 0.50),
    "loose": (0.52, 0.40),
}

_NEGATION_CHARS = set("不没未无非勿别莫否")
_COMMENT_PUNCT_RE = re.compile(
    r"[\s\u3000，。、；：？！,.;:?!\"'“”‘’（）()\[\]【】《》<>〈〉—–\-_/\\·…~|]+"
)


def _norm_comment(text: str | None) -> str:
    """Normalise a comment body for similarity comparison (NFKC, no punctuation/space)."""
    t = unicodedata.normalize("NFKC", text or "").lower()
    return _COMMENT_PUNCT_RE.sub("", t)


def _negation_conflict(a: str, b: str) -> bool:
    """True when one phrase negates the other, e.g. "同意" vs "不同意"."""
    neg_a = bool(a) and a[0] in _NEGATION_CHARS
    neg_b = bool(b) and b[0] in _NEGATION_CHARS
    if neg_a == neg_b:
        return False
    if neg_a:
        stem, other = a[1:], b
    else:
        stem, other = b[1:], a
    if not stem:
        return True
    return stem == other or stem in other or other in stem


def _body_similarity(a: str, b: str) -> float:
    """Combine sequence ratio with character Dice; short Chinese phrases score fairly."""
    if a == b:
        return 1.0
    if not a or not b or _negation_conflict(a, b):
        return 0.0
    ratio = difflib.SequenceMatcher(None, a, b, autojunk=False).ratio()
    shared = len(set(a) & set(b))
    dice = 2.0 * shared / (len(a) + len(b))
    return max(ratio, dice)


def _comment_contexts(rec: dict) -> list[str]:
    keys = []
    for field in ("text", "anchorText"):
        key = _norm_comment(rec.get(field))
        if len(key) >= 4:
            keys.append(key)
    return keys


def _contexts_overlap(a: list[str], b: list[str]) -> bool:
    for x in a:
        for y in b:
            if x == y:
                return True
            if len(x) >= 6 and len(y) >= 6:
                if difflib.SequenceMatcher(None, x, y, autojunk=False).ratio() >= SIMILAR_CONTEXT_THRESHOLD:
                    return True
    return False


def cluster_similar_comments(records: list[dict], level: str = "standard") -> None:
    """Cluster near-identical comment bodies on top of exact duplicate grouping.

    Mutates records in place: sets ``similarGroup`` (1-based frequency rank, only for
    clusters covering at least two distinct phrases), ``similarCount`` (total
    occurrences), ``similarFiles`` and ``similarTexts``. Non-comment records are reset.

    ``level`` selects the strictness preset (``strict`` / ``standard`` / ``loose``);
    it controls the body-similarity threshold and the context-rescue body floor (see
    :data:`SIMILAR_LEVELS`). Two comments are linked when their normalised bodies are
    close enough, or — for short replies such as "运行太差" / "运行不好" — when they
    share characters *and* their context paragraph/anchor is the same. Negation flips
    ("同意" vs "不同意") never merge.
    """
    body_threshold, context_floor = SIMILAR_LEVELS.get(level, SIMILAR_LEVELS["standard"])

    for r in records:
        r["similarGroup"] = None
        r["similarCount"] = 0
        r.pop("similarFiles", None)
        r.pop("similarTexts", None)

    items: list[dict] = []
    by_key: dict[str, dict] = {}
    for r in records:
        if r.get("locatorType") != "comment":
            continue
        key = _norm_comment(r.get("note", ""))
        if not key:
            continue
        item = by_key.get(key)
        if item is None:
            item = {
                "key": key,
                "records": [],
                "contexts": [],
            }
            by_key[key] = item
            items.append(item)
        item["records"].append(r)
        item["contexts"].extend(_comment_contexts(r))

    n = len(items)
    if n < 2:
        return
    parent = list(range(n))

    def find(i: int) -> int:
        while parent[i] != i:
            parent[i] = parent[parent[i]]
            i = parent[i]
        return i

    def union(i: int, j: int) -> None:
        ri, rj = find(i), find(j)
        if ri != rj:
            parent[rj] = ri

    for i in range(n):
        a = items[i]
        for j in range(i + 1, n):
            b = items[j]
            la, lb = len(a["key"]), len(b["key"])
            if min(la, lb) / max(la, lb) < 0.4:
                continue
            sim = _body_similarity(a["key"], b["key"])
            if sim >= body_threshold:
                union(i, j)
                continue
            if sim < context_floor:
                continue
            if min(la, lb) <= SIMILAR_CONTEXT_MIN_BODY:
                continue
            if len(set(a["key"]) & set(b["key"])) < 2:
                continue
            if _contexts_overlap(a["contexts"], b["contexts"]):
                union(i, j)

    components: dict[int, list[dict]] = {}
    for i, item in enumerate(items):
        components.setdefault(find(i), []).append(item)

    clusters = [members for members in components.values() if len(members) >= 2]

    def sort_key(members: list[dict]):
        notes = [m["records"][0].get("note", "").strip() for m in members]
        total = sum(len(m["records"]) for m in members)
        return (-total, min(notes))

    clusters.sort(key=sort_key)
    for gid, members in enumerate(clusters, start=1):
        recs = [rec for m in members for rec in m["records"]]
        files = sorted({rec.get("file", "") for rec in recs})
        texts = sorted({(rec.get("note") or "").strip() for rec in recs if (rec.get("note") or "").strip()})
        for rec in recs:
            rec["similarGroup"] = gid
            rec["similarCount"] = len(recs)
            rec["similarFiles"] = files
            rec["similarTexts"] = texts


def extract_file(path: Path) -> dict:
    """Dispatcher: .eddx, .docx and .pdf are supported."""
    ext = path.suffix.lower()
    if ext == ".eddx":
        res = load_eddx(path)
    elif ext == ".docx":
        from .docx_extract import load_docx

        res = load_docx(path)
    elif ext == ".pdf":
        from .pdf_extract import load_pdf

        res = load_pdf(path)
    else:
        return {
            "type": ext.lstrip("."),
            "file": path.name,
            "pageCount": 0,
            "legend": {},
            "pages": [],
            "records": [],
            "unsupported": True,
            "message": f"{ext} 暂不支持",
        }
    for r in res.get("records", []):
        r["key"] = f"{r['file']}::{r['page']}:{r['locator']}"
    return res
