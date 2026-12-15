"""离线 HTML 工作台导出。

把当前选中的文件、抽取记录、预览数据（docx/eddx 结构 + PDF 页面图）以及
已生成的 Excel 汇总全部内嵌进一个 HTML 文件里。生成的文件双击即可打开，
不依赖本地服务，适合作为审阅结果的“快照载体”分发给他人或归档。
"""
from __future__ import annotations

import base64
import json
import threading
import time
from pathlib import Path

from .pdf_extract import render_page_jpeg

BASE_DIR = Path(__file__).resolve().parent.parent
STATIC_DIR = BASE_DIR / "static"
PDF_EMBED_SCALE = 2.0
PDF_EMBED_QUALITY = 82
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
_save_lock = threading.Lock()


def summarize_result(res: dict) -> dict:
    """File-level summary used by ``/api/extract`` and the offline snapshot."""
    recs = res.get("records", [])
    return {
        "name": res["file"],
        "type": res.get("type"),
        "supported": not res.get("unsupported", False),
        "message": res.get("message", ""),
        "pageCount": res.get("pageCount", 0),
        "legend": res.get("legend", {}),
        "recordCount": len(recs),
        "markedCount": sum(1 for r in recs if r.get("marked")),
        "commentCount": sum(1 for r in recs if r.get("locatorType") == "comment"),
        "revisionCount": sum(1 for r in recs if r.get("locatorType") == "revision"),
    }


def _preview_payload(res: dict) -> dict:
    """Same shape as ``/api/preview``."""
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


def _jpg_data_url(data: bytes) -> str:
    return "data:image/jpeg;base64," + base64.b64encode(data).decode("ascii")


def build_inline_data(
    results: list[dict],
    records: list[dict],
    files: list[dict],
    *,
    base_url: str = "",
    local_paths: dict[str, str] | None = None,
    xlsx_path: Path | None = None,
    compare: dict | None = None,
) -> dict:
    """Assemble everything the frontend would normally fetch from the API."""
    local_paths = local_paths or {}
    previews: dict[str, dict] = {}
    pdf_images: dict[str, dict[str, str]] = {}
    for res in results:
        name = res["file"]
        pv = _preview_payload(res)
        previews[name] = pv
        if pv["type"] == "pdf":
            lp = local_paths.get(name)
            if lp:
                imgs: dict[str, str] = {}
                for pg in res.get("pdfPages") or []:
                    try:
                        no = int(pg.get("page", 0))
                    except (TypeError, ValueError):
                        continue
                    if no > 0:
                        try:
                            img = render_page_jpeg(Path(lp), no, PDF_EMBED_SCALE, PDF_EMBED_QUALITY)
                        except Exception:
                            continue
                        imgs[str(no)] = _jpg_data_url(img)
                if imgs:
                    pdf_images[name] = imgs
    data: dict = {
        "mode": "offline",
        "generatedAt": time.strftime("%Y-%m-%d %H:%M:%S"),
        "baseUrl": base_url,
        "files": [
            {k: f.get(k) for k in ("name", "ext", "size", "mtime", "source")}
            for f in files
        ],
        "summaries": [summarize_result(r) for r in results],
        "records": records,
        "previews": previews,
        "pdfImages": pdf_images,
    }
    if xlsx_path is not None:
        xp = Path(xlsx_path)
        if xp.is_file():
            data["xlsx"] = {
                "name": xp.name,
                "data": f"data:{XLSX_MIME};base64," + base64.b64encode(xp.read_bytes()).decode("ascii"),
            }
    if compare is not None:
        data["compare"] = compare
    return data


def _json_for_script(data: dict) -> str:
    raw = json.dumps(data, ensure_ascii=False, separators=(",", ":"))
    # avoid terminating the inline <script> / breaking JS string literals
    return raw.replace("</", "<\\/").replace("\u2028", "\\u2028").replace("\u2029", "\\u2029")


def render_html(inline_data: dict) -> str:
    """Inline CSS/JS and the payload into a single self-contained HTML page."""
    html = (STATIC_DIR / "index.html").read_text(encoding="utf-8")
    css = (STATIC_DIR / "style.css").read_text(encoding="utf-8")
    js = (STATIC_DIR / "app.js").read_text(encoding="utf-8")

    link_tag = '<link rel="stylesheet" href="/static/style.css">'
    script_tag = '<script src="/static/app.js"></script>'
    if link_tag not in html or script_tag not in html:
        raise RuntimeError("static/index.html 结构已变更，无法内联样式与脚本")

    html = html.replace(link_tag, "<style>\n" + css + "\n</style>")
    payload = _json_for_script(inline_data)
    replacement = (
        "<script>window.__INLINE__ = " + payload + ";</script>\n"
        "<script>\n" + js + "\n</script>"
    )
    html = html.replace(script_tag, replacement)
    return html


def save_static_workbench(
    results: list[dict],
    records: list[dict],
    files: list[dict],
    out_dir: Path | str,
    *,
    base_url: str = "",
    local_paths: dict[str, str] | None = None,
    xlsx_path: Path | None = None,
    compare: dict | None = None,
) -> Path:
    """Write ``审阅工作台_YYYYMMDD_HHMMSS.html`` and return its path."""
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    data = build_inline_data(
        results,
        records,
        files,
        base_url=base_url,
        local_paths=local_paths,
        xlsx_path=xlsx_path,
        compare=compare,
    )
    html = render_html(data)
    with _save_lock:
        stem = "审阅工作台_" + time.strftime("%Y%m%d_%H%M%S")
        out_path = out_dir / f"{stem}.html"
        n = 2
        while out_path.exists():
            out_path = out_dir / f"{stem}_{n}.html"
            n += 1
        out_path.write_text(html, encoding="utf-8")
    return out_path
