"""审阅文本汇总工作台：本地 Web 服务。

启动：python app.py  → 浏览器打开 http://127.0.0.1:8000
"""
from __future__ import annotations

import sys
from pathlib import Path

# Offline bundle bootstrap: if a sibling ``_deps/site-packages`` directory exists
# (i.e. this app was shipped as a portable offline bundle), put it on sys.path so
# third-party dependencies resolve without a network ``pip install``. This must
# run before any third-party import below.
_DEPS_DIR = Path(__file__).resolve().parent / "_deps" / "site-packages"
if _DEPS_DIR.is_dir():
    sys.path.insert(0, str(_DEPS_DIR))

import argparse
import base64
import json
import re
import threading
import time
import zipfile
from copy import deepcopy
from datetime import datetime
from typing import Iterable
from urllib.parse import quote

from fastapi import FastAPI, File, HTTPException, Query, Request, UploadFile
from fastapi.responses import FileResponse, JSONResponse, Response
from fastapi.staticfiles import StaticFiles

from reviewhub.audit import audit_comments
from reviewhub.brief import build_brief, render_brief_html
from reviewhub.compare import build_compare
from reviewhub.diff import build_diff
from reviewhub.docx_annotate import add_docx_comment
from reviewhub.docx_merge import analyze_merge, merge_docx_comments, summarize_merge
from reviewhub.excel_export import save_workbook
from reviewhub.extractors import (
    SIMILAR_LEVELS,
    apply_shared_legend,
    cluster_similar_comments,
    extract_file,
    group_duplicate_comments,
    normalize_color,
)
from reviewhub.html_export import save_static_workbench, summarize_result
from reviewhub.response import build_response, render_response_html

def _resolve_dirs() -> tuple[Path, Path]:
    """Return ``(resource_dir, app_home)``.

    * Normal source run: both are the project folder.
    * PyInstaller frozen build: bundled resources (``static``, ``samples``) live
      under ``sys._MEIPASS`` while writable user data (``uploads``, ``output``,
      ``classifications.json``) lives next to the executable so it survives
      upgrades and stays visible to the user.
    """
    if getattr(sys, "frozen", False):
        home = Path(sys.executable).resolve().parent
        resource = Path(getattr(sys, "_MEIPASS", None) or home)
        return resource, home
    here = Path(__file__).resolve().parent
    return here, here


RESOURCE_DIR, APP_HOME = _resolve_dirs()
BASE_DIR = APP_HOME
SAMPLES_DIR = RESOURCE_DIR / "samples" / "real"
UPLOADS_DIR = APP_HOME / "uploads"
OUTPUT_DIR = APP_HOME / "output"
STATIC_DIR = RESOURCE_DIR / "static"
# User overrides for shape categories: {filename: {shape_id: category}}.
# Survives restarts; empty category removes the override. Not versioned.
CLASSIFICATIONS_FILE = BASE_DIR / "classifications.json"
# Reusable EDDX category templates: {"templates": {name: {colors, shapes, auto, ...}}}.
CATEGORY_TEMPLATES_FILE = BASE_DIR / "category_templates.json"

ALLOWED_EXTS = {".eddx", ".docx", ".pdf"}

app = FastAPI(title="审阅文本汇总工作台")
app.mount("/static", StaticFiles(directory=str(STATIC_DIR)), name="static")

_cache: dict[tuple[str, int, int], dict] = {}


def _load_classifications() -> dict[str, dict[str, str]]:
    try:
        with open(CLASSIFICATIONS_FILE, "r", encoding="utf-8") as fh:
            data = json.load(fh)
        if isinstance(data, dict):
            return {k: v for k, v in data.items() if isinstance(v, dict)}
    except (OSError, json.JSONDecodeError):
        pass
    return {}


def _save_classifications(data: dict[str, dict[str, str]]) -> None:
    CLASSIFICATIONS_FILE.parent.mkdir(parents=True, exist_ok=True)
    tmp = CLASSIFICATIONS_FILE.with_suffix(".json.tmp")
    with open(tmp, "w", encoding="utf-8") as fh:
        json.dump(data, fh, ensure_ascii=False, indent=2)
    tmp.replace(CLASSIFICATIONS_FILE)


def _load_templates() -> dict[str, dict]:
    """Load saved EDDX category templates: {name: {colors, shapes, auto, ...}}."""
    try:
        with open(CATEGORY_TEMPLATES_FILE, "r", encoding="utf-8") as fh:
            data = json.load(fh)
        tpls = data.get("templates") if isinstance(data, dict) else None
        if isinstance(tpls, dict):
            return {k: v for k, v in tpls.items() if isinstance(v, dict)}
    except (OSError, json.JSONDecodeError):
        pass
    return {}


def _save_templates(templates: dict[str, dict]) -> None:
    CATEGORY_TEMPLATES_FILE.parent.mkdir(parents=True, exist_ok=True)
    tmp = CATEGORY_TEMPLATES_FILE.with_suffix(".json.tmp")
    with open(tmp, "w", encoding="utf-8") as fh:
        json.dump({"templates": templates}, fh, ensure_ascii=False, indent=2)
    tmp.replace(CATEGORY_TEMPLATES_FILE)


def _find_file(name: str) -> Path | None:
    safe = Path(name).name
    for folder in (UPLOADS_DIR, SAMPLES_DIR):
        p = folder / safe
        if p.is_file() and p.suffix.lower() in ALLOWED_EXTS:
            return p
    return None


def _list_files() -> list[dict]:
    items: dict[str, dict] = {}
    for source, folder in (("samples", SAMPLES_DIR), ("uploads", UPLOADS_DIR)):
        if not folder.is_dir():
            continue
        for p in sorted(folder.iterdir()):
            if p.is_file() and p.suffix.lower() in ALLOWED_EXTS:
                # uploads override a same-named file under samples/
                items[p.name] = {
                    "name": p.name,
                    "ext": p.suffix.lower(),
                    "size": p.stat().st_size,
                    "mtime": int(p.stat().st_mtime),
                    "source": source,
                    "path": str(p),
                }
    return sorted(items.values(), key=lambda x: (x["source"] != "samples", x["name"]))


def _raw_extract(path: Path) -> dict:
    """Cached raw extraction of *path* (no user overrides / shared legend)."""
    st = path.stat()
    ck = (str(path), st.st_mtime_ns, st.st_size)
    if ck not in _cache:
        _cache[ck] = extract_file(path)
    return _cache[ck]


def _iter_eddx_paths() -> list[Path]:
    """All visible .eddx files (uploads win over same-named samples)."""
    items: dict[str, Path] = {}
    for folder in (SAMPLES_DIR, UPLOADS_DIR):
        if not folder.is_dir():
            continue
        for p in sorted(folder.iterdir()):
            if p.is_file() and p.suffix.lower() == ".eddx":
                items[p.name] = p
    return list(items.values())


def _eddx_legend_categories(res: dict) -> dict[str, str]:
    """``{"fill|line": category}`` of a file that carries its own legend, else {}."""
    cats: dict[str, str] = {}
    for info in (res.get("legend") or {}).values():
        if info.get("source") == "file legend":
            cats.update(info.get("categories") or {})
    return cats


def _share_legend_into(res: dict) -> dict:
    """Borrow a sibling eddx's file legend when this file fell back to the default.

    Only applied when exactly one distinct legend exists among the other eddx
    files (conflicting legends are left alone so categories are never guessed).
    Mutates *res* in place.
    """
    if res.get("type") != "eddx":
        return res
    legend = res.get("legend") or {}
    if not any(info.get("source") == "built-in default" for info in legend.values()):
        return res
    candidates: dict[tuple, tuple[dict[str, str], list[str]]] = {}
    for p in _iter_eddx_paths():
        if p.name == res.get("file"):
            continue
        cats = _eddx_legend_categories(_raw_extract(p))
        if not cats:
            continue
        key = tuple(sorted(cats.items()))
        if key not in candidates:
            candidates[key] = (cats, [])
        candidates[key][1].append(p.name)
    if len(candidates) != 1:
        return res
    cats, sources = next(iter(candidates.values()))
    apply_shared_legend(res, cats, source_files=sources)
    return res


def _extract(name: str) -> dict:
    path = _find_file(name)
    if path is None:
        raise HTTPException(status_code=404, detail=f"文件不存在或格式不支持: {name}")
    raw = _raw_extract(path)
    overrides = _load_classifications().get(raw.get("file", ""))
    needs_shared = raw.get("type") == "eddx" and any(
        info.get("source") == "built-in default"
        for info in (raw.get("legend") or {}).values()
    )
    if not overrides and not needs_shared:
        return raw
    # Work on a copy so the cache stays pristine.
    res = deepcopy(raw)
    if needs_shared:
        _share_legend_into(res)
    if overrides:
        _apply_classifications(res, overrides)
    return res


def _apply_classifications(res: dict, overrides: dict[str, str] | None = None) -> dict:
    """Return a copy of ``res`` with user category overrides applied.

    The override map is keyed by filename; each shape id maps to a category
    name. Both the preview ``pages`` shapes and the extracted ``records`` are
    updated so the preview badge, the detail list and the export stay in sync.
    Overridden shapes are marked ``categorySource = "manual"`` (high confidence).
    """
    if overrides is None:
        overrides = _load_classifications().get(res.get("file", ""), {})
    if not overrides:
        return res
    by_id = {}
    for pg in res.get("pages", []):
        for s in pg.get("shapes", []):
            by_id[str(s.get("id"))] = s
    for sid, cat in overrides.items():
        shape = by_id.get(sid)
        if shape is not None:
            shape["category"] = cat
            shape["categorySource"] = "manual"
    for r in res.get("records", []):
        if str(r.get("locator")) in overrides and r.get("locatorType") == "shape":
            r["category"] = overrides[str(r["locator"])]
            r["categorySource"] = "manual"
    return res


def _resolve_names(files: Iterable[str] | None) -> list[str]:
    available = [f["name"] for f in _list_files()]
    if not files:
        return available
    wanted = []
    for f in files:
        if f in available and f not in wanted:
            wanted.append(f)
    return wanted


def _collect(files: Iterable[str] | None, similar_level: str = "standard") -> tuple[list[dict], list[dict]]:
    names = _resolve_names(files)
    results = [_extract(n) for n in names]
    records = []
    for res in results:
        records.extend(res.get("records", []))
    group_duplicate_comments(records)
    cluster_similar_comments(records, level=similar_level)
    return results, records


def _similar_level(value: str | None) -> str:
    """Validate the similarity-clustering strictness query parameter."""
    level = (value or "standard").strip().lower()
    if level not in SIMILAR_LEVELS:
        raise HTTPException(status_code=400, detail=f"similar 取值须为 {sorted(SIMILAR_LEVELS)} 之一")
    return level


@app.get("/")
def index():
    return FileResponse(STATIC_DIR / "index.html")


@app.get("/view")
def view():
    return FileResponse(STATIC_DIR / "index.html")


@app.get("/api/health")
def health():
    return {"ok": True}


@app.get("/api/files")
def api_files():
    return {"files": _list_files()}


@app.delete("/api/delete")
def api_delete(file: str = Query(...)):
    """Delete a user-uploaded file (under ``uploads/`` only).

    Bundled samples under ``samples/`` are read-only and cannot be deleted here;
    requesting one returns 400. Deleting drops the matching cache entry.
    """
    safe = Path(file).name
    target = UPLOADS_DIR / safe
    if not target.is_file() or target.suffix.lower() not in ALLOWED_EXTS:
        raise HTTPException(status_code=404, detail="文件不存在或不可删除")
    for k in [k for k in _cache if k[0] == str(target)]:
        _cache.pop(k, None)
    try:
        target.unlink()
    except OSError as exc:
        raise HTTPException(status_code=500, detail=f"删除失败: {exc}")
    return {"deleted": safe}


@app.get("/api/classifications")
def api_classifications(file: str = Query(...)):
    """Return the user's category overrides for a file: {shape_id: category}."""
    data = _load_classifications().get(file, {})
    return {"file": file, "classifications": data}


@app.post("/api/classify")
async def api_classify(request: Request):
    """Set (or clear, when ``category`` is empty) a shape's category override.

    Body: ``{"file": "...", "shape": "126", "category": "手动操作"}``.
    ``category`` empty removes the override, reverting to auto-detection.
    """
    body = await request.json()
    file = (body.get("file") or "").strip()
    shape = str(body.get("shape") or "").strip()
    category = (body.get("category") or "").strip()
    if not file or not shape:
        raise HTTPException(status_code=400, detail="缺少 file 或 shape")
    # Validate the file exists (so we never store overrides for ghosts).
    if _find_file(file) is None:
        raise HTTPException(status_code=404, detail="文件不存在")
    data = _load_classifications()
    per_file = data.setdefault(file, {})
    if category:
        per_file[shape] = category
    else:
        per_file.pop(shape, None)
        if not per_file:
            data.pop(file, None)
    _save_classifications(data)
    # Drop the cache so the next extract reflects the override immediately.
    _cache.clear()
    return {"file": file, "shape": shape, "category": category or None}


def _rules_from_file(file: str) -> dict:
    """Derive reusable rules ``{colors, shapes}`` from a file's resolved categories.

    * ``colors`` maps fill colour -> category, keeping only unambiguous colours.
      The file's own (or shared) legend is authoritative; a manually reclassified
      shape is kept as a shape rule only, so an exception does not erase the
      colour rule of the other shapes.
    * ``shapes`` copies the file's manual overrides (shape id -> category).
    """
    res = _extract(file)
    manual = {
        str(k): str(v)
        for k, v in _load_classifications().get(file, {}).items()
        if v
    }
    colors: dict[str, str] = {}
    conflicted: set[str] = set()

    def add(fill: str | None, cat: str) -> None:
        fill = normalize_color(fill)
        if not cat or cat in ("未分类", "连接线") or not fill or fill == "#ffffff":
            return
        if fill in colors and colors[fill] != cat:
            conflicted.add(fill)
        else:
            colors.setdefault(fill, cat)

    for info in (res.get("legend") or {}).values():
        if info.get("source") not in ("file legend", "shared legend"):
            continue
        for key, cat in (info.get("categories") or {}).items():
            fill, _, _line = str(key).partition("|")
            add(fill, cat)
    for pg in res.get("pages", []):
        for s in pg.get("shapes", []):
            if s.get("isLegend") or s.get("kind") == "connector":
                continue
            if str(s.get("id")) in manual:
                continue
            add(s.get("fill"), (s.get("category") or "").strip())
    for fill in conflicted:
        colors.pop(fill, None)
    return {"colors": colors, "shapes": manual}


def _overrides_from_rules(
    rules: dict, target: str, existing: dict[str, str] | None = None
) -> dict[str, str]:
    """Compute ``{shape_id: category}`` overrides for *target* from template rules.

    Only eddx shapes are matched; an existing manual override always wins. A
    shape is overridden when the rule disagrees with its auto category, or when
    its auto category was low-confidence (so the review marker clears).
    """
    path = _find_file(target)
    if path is None or path.suffix.lower() != ".eddx":
        return {}
    res = _raw_extract(path)
    if existing is None:
        existing = _load_classifications().get(target, {})
    shape_rule = rules.get("shapes") or {}
    color_rule = rules.get("colors") or {}
    out: dict[str, str] = {}
    for pg in res.get("pages", []):
        for s in pg.get("shapes", []):
            if s.get("isLegend") or s.get("kind") == "connector":
                continue
            sid = str(s.get("id"))
            if sid in existing:
                continue
            cat = shape_rule.get(sid, "")
            if not cat:
                fill = normalize_color(s.get("fill"))
                if fill:
                    cat = color_rule.get(fill, "")
            if not cat or cat == "未分类":
                continue
            cur = s.get("category") or ""
            cur_src = s.get("categorySource") or "none"
            if cur != cat or cur_src in ("near", "default", "shared-near", "none"):
                out[sid] = cat
    return out


def _apply_rules_to_files(
    rules: dict, files: list[str], *, skip: str | None = None
) -> dict[str, int]:
    """Apply template/copied rules to eddx files, persisting overrides."""
    data = _load_classifications()
    applied: dict[str, int] = {}
    for target in files:
        if skip and target == skip:
            continue
        path = _find_file(target)
        if path is None or path.suffix.lower() != ".eddx":
            continue
        ov = _overrides_from_rules(rules, target, data.get(target, {}))
        if ov:
            data.setdefault(target, {}).update(ov)
        applied[target] = len(ov)
    if any(applied.values()):
        _save_classifications(data)
        _cache.clear()
    return applied


@app.get("/api/templates")
def api_templates_list():
    """List saved EDDX category templates."""
    tpls = _load_templates()
    out = []
    for name in sorted(tpls):
        t = tpls[name]
        out.append({
            "name": name,
            "auto": bool(t.get("auto")),
            "source": t.get("source", ""),
            "updatedAt": t.get("updatedAt", ""),
            "colorCount": len(t.get("colors") or {}),
            "shapeCount": len(t.get("shapes") or {}),
        })
    return {"templates": out}


@app.post("/api/templates")
async def api_template_save(request: Request):
    """Save the current eddx's classification rules as a reusable template.

    Body: ``{"name": "启动流程图模板", "file": "x.eddx", "auto": true}``.
    ``auto`` marks the template for automatic application to newly uploaded eddx.
    """
    body = await request.json()
    name = (body.get("name") or "").strip()
    file = (body.get("file") or "").strip()
    auto = bool(body.get("auto"))
    if not name or not file:
        raise HTTPException(status_code=400, detail="缺少 name 或 file")
    path = _find_file(file)
    if path is None:
        raise HTTPException(status_code=404, detail="文件不存在")
    if path.suffix.lower() != ".eddx":
        raise HTTPException(status_code=400, detail="只有 .eddx 文件可以保存为分类模板")
    rules = _rules_from_file(file)
    if not rules["colors"] and not rules["shapes"]:
        raise HTTPException(status_code=400, detail="当前文件没有可保存的分类规则")
    tpls = _load_templates()
    existed = name in tpls
    tpls[name] = {
        "colors": rules["colors"],
        "shapes": rules["shapes"],
        "auto": auto,
        "source": file,
        "updatedAt": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }
    _save_templates(tpls)
    return {
        "name": name,
        "overwritten": existed,
        "auto": auto,
        "colorCount": len(rules["colors"]),
        "shapeCount": len(rules["shapes"]),
    }


@app.delete("/api/templates")
def api_template_delete(name: str = Query(...)):
    tpls = _load_templates()
    if name not in tpls:
        raise HTTPException(status_code=404, detail="模板不存在")
    tpls.pop(name, None)
    _save_templates(tpls)
    return {"deleted": name}


@app.post("/api/templates/apply")
async def api_template_apply(request: Request):
    """Apply a saved template to one or more eddx files.

    Body: ``{"name": "...", "files": ["a.eddx", ...]}``; when ``files`` is
    omitted/empty, every visible eddx file is targeted.
    """
    body = await request.json()
    name = (body.get("name") or "").strip()
    files = [str(f) for f in (body.get("files") or []) if f]
    tpls = _load_templates()
    if name not in tpls:
        raise HTTPException(status_code=404, detail="模板不存在")
    if not files:
        files = [p.name for p in _iter_eddx_paths()]
    applied = _apply_rules_to_files(tpls[name], files)
    return {"template": name, "applied": applied, "total": sum(applied.values())}


@app.post("/api/classify/copy")
async def api_classify_copy(request: Request):
    """Copy the resolved categories of one eddx to other eddx files.

    Body: ``{"from": "src.eddx", "to": ["a.eddx", ...]}``; when ``to`` is
    omitted/empty every other visible eddx is targeted.  Manual overrides of the
    source are matched by shape id, auto categories by fill colour.
    """
    body = await request.json()
    src = (body.get("from") or body.get("file") or "").strip()
    targets = [str(f) for f in (body.get("to") or []) if f]
    if not src:
        raise HTTPException(status_code=400, detail="缺少 from")
    path = _find_file(src)
    if path is None:
        raise HTTPException(status_code=404, detail="文件不存在")
    if path.suffix.lower() != ".eddx":
        raise HTTPException(status_code=400, detail="只有 .eddx 文件可以复制分类")
    if not targets:
        targets = [p.name for p in _iter_eddx_paths() if p.name != src]
    rules = _rules_from_file(src)
    applied = _apply_rules_to_files(rules, targets, skip=src)
    return {
        "from": src,
        "applied": applied,
        "total": sum(applied.values()),
        "colorCount": len(rules["colors"]),
        "shapeCount": len(rules["shapes"]),
    }


@app.post("/api/upload")
async def api_upload(files: list[UploadFile] = File(...)):
    UPLOADS_DIR.mkdir(parents=True, exist_ok=True)
    saved, skipped = [], []
    for up in files:
        name = Path(up.filename or "").name
        name = re.sub(r'[\\/:*?"<>|]', "_", name).strip()
        ext = Path(name).suffix.lower()
        if not name or ext not in ALLOWED_EXTS:
            skipped.append(up.filename or "")
            continue
        target = UPLOADS_DIR / name
        data = await up.read()
        target.write_bytes(data)
        # drop stale cache entries for this path
        for k in [k for k in _cache if k[0] == str(target)]:
            _cache.pop(k, None)
        saved.append(name)

    # Auto-apply templates marked "auto" to newly uploaded eddx files.
    template_applied: dict[str, int] = {}
    auto_tpls = {n: t for n, t in _load_templates().items() if t.get("auto")}
    eddx_saved = [n for n in saved if Path(n).suffix.lower() == ".eddx"]
    if auto_tpls and eddx_saved:
        for tpl in auto_tpls.values():
            for target, count in _apply_rules_to_files(tpl, eddx_saved).items():
                if count:
                    template_applied[target] = template_applied.get(target, 0) + count
    return {"saved": saved, "skipped": skipped, "templateApplied": template_applied}


@app.get("/api/extract")
def api_extract(files: list[str] | None = Query(default=None), similar: str = Query(default="standard")):
    results, records = _collect(files, similar_level=_similar_level(similar))
    audit = audit_comments(records)
    return {"files": [summarize_result(res) for res in results], "records": records, "audit": audit}


@app.get("/api/preview")
def api_preview(file: str = Query(...)):
    res = _extract(file)
    return {
        "name": res["file"],
        "type": res.get("type"),
        "supported": not res.get("unsupported", False),
        "message": res.get("message", ""),
        "pageCount": res.get("pageCount", 0),
        "legend": res.get("legend", {}),
        "pages": res.get("pages", []),
        "blocks": res.get("blocks", []),
        "comments": res.get("comments", {}),
        "pdfPages": res.get("pdfPages", []),
    }


@app.get("/api/pdf_page")
def api_pdf_page(file: str = Query(...), page: int = Query(1), scale: float = Query(1.5)):
    path = _find_file(file)
    if path is None or path.suffix.lower() != ".pdf":
        raise HTTPException(status_code=404, detail="PDF 文件不存在")
    if not (0.5 <= scale <= 4):
        raise HTTPException(status_code=400, detail="scale 超出范围")
    from reviewhub.pdf_extract import render_page_png

    try:
        data = render_page_png(path, page, scale)
    except ValueError:
        raise HTTPException(status_code=404, detail="页码超出范围")
    return Response(content=data, media_type="image/png", headers={"Cache-Control": "max-age=3600"})


@app.get("/api/export")
def api_export(
    request: Request,
    files: list[str] | None = Query(default=None),
    redact: bool = Query(default=False),
    similar: str = Query(default="standard"),
):
    results, records = _collect(files, similar_level=_similar_level(similar))
    if not records:
        raise HTTPException(status_code=400, detail="没有可导出的条目，请先选择包含内容的文件")
    local_paths = {}
    if not redact:
        for res in results:
            p = _find_file(res["file"])
            if p is not None:
                local_paths[res["file"]] = str(p)
    base_url = str(request.base_url).rstrip("/")
    out_path = save_workbook(records, base_url, local_paths, OUTPUT_DIR, hide_paths=redact)
    return FileResponse(
        out_path,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename=out_path.name,
    )


@app.get("/api/merge_preview")
def api_merge_preview(
    files: list[str] | None = Query(default=None),
    base: str | None = Query(default=None),
):
    """Dry-run merge: anticipated comment / revision counts, skips and conflicts.

    The UI calls this before merging so conflicting tracked changes (overlapping
    deletions, insertions inside another reviewer's deletion, competing
    insertions at the same position) are shown to the user first.
    """
    names = _resolve_names(files)
    docx_names = [n for n in names if n.lower().endswith(".docx")]
    if len(docx_names) < 2:
        raise HTTPException(
            status_code=400, detail="请至少勾选两份 .docx 文件（同一文档的不同审阅版本）"
        )
    base_name = base if base in docx_names else docx_names[0]
    base_path = _find_file(base_name)
    if base_path is None:
        raise HTTPException(status_code=404, detail="底稿文件不存在")
    source_paths = []
    for n in docx_names:
        if n == base_name:
            continue
        p = _find_file(n)
        if p is not None:
            source_paths.append(p)
    try:
        return analyze_merge(base_path, source_paths)
    except (OSError, ValueError, KeyError, zipfile.BadZipFile) as exc:
        raise HTTPException(status_code=400, detail=f"合并冲突分析失败: {exc}")


@app.get("/api/merge_docx")
def api_merge_docx(
    files: list[str] | None = Query(default=None),
    base: str | None = Query(default=None),
):
    """Merge comments from several .docx versions of one document into one .docx.

    The first selected .docx (or ``base`` when given) is the layout base: its
    styles, images and tracked changes stay untouched. Comments from the other
    selected .docx files are re-anchored onto the matching text in the base and
    written into the base copy's ``word/comments.xml``. Non-docx selections are
    ignored. ``X-Merge-Summary`` carries a base64 JSON summary for the UI.
    """
    names = _resolve_names(files)
    docx_names = [n for n in names if n.lower().endswith(".docx")]
    if len(docx_names) < 2:
        raise HTTPException(
            status_code=400, detail="请至少勾选两份 .docx 文件（同一文档的不同审阅版本）"
        )
    base_name = base if base in docx_names else docx_names[0]
    base_path = _find_file(base_name)
    if base_path is None:
        raise HTTPException(status_code=404, detail="底稿文件不存在")
    source_paths = []
    for n in docx_names:
        if n == base_name:
            continue
        p = _find_file(n)
        if p is not None:
            source_paths.append(p)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    out_path = OUTPUT_DIR / f"合并批注_{base_path.stem}_{stamp}.docx"
    try:
        stats = merge_docx_comments(base_path, source_paths, out_path)
    except (OSError, ValueError, KeyError, zipfile.BadZipFile) as exc:
        raise HTTPException(status_code=400, detail=f"合并失败: {exc}")
    summary = summarize_merge(stats)
    payload = base64.b64encode(
        json.dumps(summary, ensure_ascii=False).encode("utf-8")
    ).decode("ascii")
    return FileResponse(
        out_path,
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        filename=out_path.name,
        headers={"X-Merge-Summary": payload},
    )


_COMMENT_COPY_SUFFIX_RE = re.compile(r"^(?P<base>.+?)_批注(?:_\d+)?$")


def _next_comment_copy_name(stem: str) -> str:
    """Pick a non-clashing ``{base}_批注.docx`` name for a new annotated copy.

    Adding another comment on an already annotated copy (``合同_批注.docx``)
    reuses the original base name so names stay ``合同_批注_2.docx`` instead of
    piling up ``_批注_批注``.
    """
    m = _COMMENT_COPY_SUFFIX_RE.match(stem)
    base = m.group("base") if m else stem
    candidate = f"{base}_批注.docx"
    n = 2
    while (UPLOADS_DIR / candidate).exists():
        candidate = f"{base}_批注_{n}.docx"
        n += 1
    return candidate


@app.post("/api/docx/comment")
async def api_docx_comment(request: Request):
    """Add a Word comment anchored to a text range and save a copy.

    Body (JSON): ``{file, paragraph, start, end, note, author?}`` where
    ``paragraph`` is the preview block index and ``[start, end)`` a character
    range in that paragraph's plain text. The annotated document is written to
    ``uploads/{stem}_批注.docx`` (never overwriting the source) and returned in
    the JSON response as ``saved``.
    """
    try:
        body = await request.json()
    except Exception:
        raise HTTPException(status_code=400, detail="请求体必须是 JSON")
    if not isinstance(body, dict):
        raise HTTPException(status_code=400, detail="请求体必须是 JSON 对象")
    name = str(body.get("file") or "").strip()
    if not name:
        raise HTTPException(status_code=400, detail="缺少 file 参数")
    path = _find_file(name)
    if path is None or path.suffix.lower() != ".docx":
        raise HTTPException(status_code=404, detail="Word 文件不存在")
    note = body.get("note")
    author = body.get("author")
    if note is not None and not isinstance(note, str):
        raise HTTPException(status_code=400, detail="批注内容格式无效")
    if author is not None and not isinstance(author, str):
        raise HTTPException(status_code=400, detail="批注人格式无效")
    try:
        paragraph = int(body.get("paragraph"))
        start = int(body.get("start"))
        end = int(body.get("end"))
    except (TypeError, ValueError):
        raise HTTPException(status_code=400, detail="段落序号或选区偏移无效")
    UPLOADS_DIR.mkdir(parents=True, exist_ok=True)
    target = UPLOADS_DIR / _next_comment_copy_name(path.stem)
    try:
        stats = add_docx_comment(
            path, target, paragraph, start, end, note or "", author=author or ""
        )
    except (OSError, ValueError, KeyError, zipfile.BadZipFile) as exc:
        try:
            if target.exists():
                target.unlink()
        except OSError:
            pass
        raise HTTPException(status_code=400, detail=f"新增批注失败: {exc}")
    for k in [k for k in _cache if k[0] == str(target)]:
        _cache.pop(k, None)
    return {"ok": True, "saved": target.name, **stats}


@app.get("/api/compare")
def api_compare(files: list[str] | None = Query(default=None), similar: str = Query(default="standard")):
    results, records = _collect(files, similar_level=_similar_level(similar))
    try:
        return build_compare(results, records)
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc))


@app.get("/api/export_html")
def api_export_html(
    request: Request,
    files: list[str] | None = Query(default=None),
    redact: bool = Query(default=False),
    similar: str = Query(default="standard"),
):
    """Export a self-contained offline workbench HTML snapshot."""
    results, records = _collect(files, similar_level=_similar_level(similar))
    if not records:
        raise HTTPException(status_code=400, detail="没有可导出的条目，请先选择包含内容的文件")
    names = [res["file"] for res in results]
    local_paths = {}
    for res in results:
        p = _find_file(res["file"])
        if p is not None:
            local_paths[res["file"]] = str(p)
    base_url = str(request.base_url).rstrip("/")
    # redact=True: the embedded Excel hides local absolute paths; local_paths is
    # still needed internally to render PDF page images into the snapshot.
    xlsx_path = save_workbook(records, base_url, local_paths, OUTPUT_DIR, hide_paths=redact)
    wanted = set(names)
    file_items = [f for f in _list_files() if f["name"] in wanted]
    try:
        compare = build_compare(results, records)
    except ValueError:
        compare = None
    out_path = save_static_workbench(
        results,
        records,
        file_items,
        OUTPUT_DIR,
        base_url=base_url,
        local_paths=local_paths,
        xlsx_path=xlsx_path,
        compare=compare,
    )
    return FileResponse(
        out_path,
        media_type="text/html; charset=utf-8",
        filename=out_path.name,
    )


@app.get("/api/brief")
def api_brief(files: list[str] | None = Query(default=None), similar: str = Query(default="standard")):
    """Structured review brief (JSON) for the selected files."""
    results, records = _collect(files, similar_level=_similar_level(similar))
    if not records:
        raise HTTPException(status_code=400, detail="没有可汇总的条目，请先选择包含内容的文件")
    return build_brief(results, records)


@app.get("/api/brief_html")
def api_brief_html(files: list[str] | None = Query(default=None), similar: str = Query(default="standard")):
    """Self-contained single-page review brief (HTML download)."""
    results, records = _collect(files, similar_level=_similar_level(similar))
    if not records:
        raise HTTPException(status_code=400, detail="没有可汇总的条目，请先选择包含内容的文件")
    brief = build_brief(results, records)
    html = render_brief_html(brief)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    return Response(
        content=html,
        media_type="text/html; charset=utf-8",
        headers={"Content-Disposition": f"attachment; filename*=utf-8''{quote('审阅简报_' + stamp + '.html')}"},
    )


@app.post("/api/response_html")
async def api_response_html(request: Request):
    """Self-contained response-to-reviewers table (HTML download).

    The request body is a JSON object: ``{"files": [...], "similar": "standard",
    "dispositions": {"<key>": {"status": "已处理", "disposition": "..."}}}``.
    ``dispositions`` carries the status/response the reviewer entered in the UI.
    """
    body = await request.json()
    files = body.get("files")
    similar = _similar_level(body.get("similar"))
    results, records = _collect(files, similar_level=similar)
    comments = [r for r in records if r.get("locatorType") == "comment"]
    if not comments:
        raise HTTPException(status_code=400, detail="没有可答复的批注，请先选择含批注的文件")
    response_data = build_response(records, dispositions=body.get("dispositions"))
    audit = audit_comments(records)
    for row in response_data["rows"]:
        sug = audit.get(row.get("key", ""))
        if sug:
            row["suggestedStatus"] = sug["suggestedStatus"]
            row["auditEvidence"] = sug["evidence"]
            row["auditReason"] = sug["reason"]
    html = render_response_html(response_data)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    return Response(
        content=html,
        media_type="text/html; charset=utf-8",
        headers={"Content-Disposition": f"attachment; filename*=utf-8''{quote('审阅答复表_' + stamp + '.html')}"},
    )


@app.post("/api/response")
async def api_response(request: Request):
    """Structured response-to-reviewers table (JSON)."""
    body = await request.json()
    files = body.get("files")
    similar = _similar_level(body.get("similar"))
    results, records = _collect(files, similar_level=similar)
    comments = [r for r in records if r.get("locatorType") == "comment"]
    if not comments:
        raise HTTPException(status_code=400, detail="没有可答复的批注，请先选择含批注的文件")
    response_data = build_response(records, dispositions=body.get("dispositions"))
    # Attach resolution-audit suggestions to each row.
    audit = audit_comments(records)
    for row in response_data["rows"]:
        sug = audit.get(row.get("key", ""))
        if sug:
            row["suggestedStatus"] = sug["suggestedStatus"]
            row["auditEvidence"] = sug["evidence"]
            row["auditReason"] = sug["reason"]
    return response_data


@app.get("/api/diff")
def api_diff(files: list[str] | None = Query(default=None)):
    """Text diff between two versions of the same Word document.

    The first selected docx is the original, the second the revision. Returns
    aligned paragraphs with character-level add/remove/change segments.
    """
    results, _records = _collect(files)
    try:
        return build_diff(results)
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc))


@app.get("/api/link")
def api_link(file: str, shape: str = "", page: int = 1):
    """Hint endpoint: returns the canonical workbench URL (handy for copy/paste)."""
    return {"url": f"/view?file={quote(file)}&page={page}&shape={quote(shape)}"}


def _probe_running(host: str, port: int) -> bool:
    """Return True when a workbench instance already answers on host:port."""
    import urllib.request

    probe_host = "127.0.0.1" if host in ("0.0.0.0", "") else host
    try:
        with urllib.request.urlopen(f"http://{probe_host}:{port}/api/health", timeout=0.8) as r:
            return r.status == 200
    except Exception:
        return False


def _configure_stdio(platform_name: str | None = None) -> None:
    """Avoid garbled Chinese in console output from the frozen exe.

    A real Windows console talks Unicode through ``_WindowsConsoleIO``, so it
    already prints Chinese correctly.  Redirected / piped streams (``exe >
    log.txt``, Git Bash, VS Code terminal) fall back to the ANSI code page
    (cp936 / cp1252 / ...), which garbles Chinese in UTF-8 terminals and can
    even raise ``UnicodeEncodeError`` on non-CJK locales.  Force UTF-8 for
    those non-console streams; ``errors="replace"`` guarantees startup never
    crashes on an exotic encoding.
    """
    plat = sys.platform if platform_name is None else platform_name
    for name in ("stdout", "stderr"):
        stream = getattr(sys, name, None)
        if stream is None or not hasattr(stream, "reconfigure"):
            continue
        try:
            if plat == "win32" and stream.isatty():
                continue
            stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass


def main():
    import threading
    import webbrowser

    import uvicorn

    _configure_stdio()
    parser = argparse.ArgumentParser(description="审阅文本汇总工作台")
    parser.add_argument("--host", default="127.0.0.1")
    parser.add_argument("--port", type=int, default=8000)
    parser.add_argument("--open", action="store_true", help="启动后用默认浏览器打开工作台")
    args = parser.parse_args()
    if getattr(sys, "frozen", False) and len(sys.argv) == 1:
        # Double-clicked exe (no arguments): open the browser automatically.
        args.open = True

    url = f"http://{args.host}:{args.port}"
    if _probe_running(args.host, args.port):
        print(f"工作台已在运行: {url}", flush=True)
        if args.open:
            webbrowser.open(url)
        return
    if args.open:
        # give uvicorn a moment to bind before opening the browser
        threading.Timer(1.0, lambda: webbrowser.open(url)).start()
    print(f"审阅文本汇总工作台: {url}", flush=True)
    uvicorn.run(app, host=args.host, port=args.port, log_level="warning")


if __name__ == "__main__":
    main()
