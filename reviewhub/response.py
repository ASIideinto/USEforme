"""Response-to-reviewers letter: turn extracted comments into a point-by-point reply table.

Reuses the already-merged records (with duplicate grouping and similarity
clustering applied) but keeps only ``locatorType == "comment"`` entries. Each
comment becomes one row with a ``status`` (待处理 / 已处理 / 需复核) and a
``disposition`` (the reviewer's written response). Both fields are supplied by the
caller so the workbench can render them editable and re-submit them on export.
"""
from __future__ import annotations

from datetime import datetime

STATUSES = ("待处理", "已处理", "需复核")
STATUS_DEFAULT = "待处理"


def build_response(records: list[dict], dispositions: dict[str, dict] | None = None) -> dict:
    """Build a structured response-to-reviewers table from comment records.

    ``dispositions`` maps a record ``key`` to ``{"status": str, "disposition": str}``.
    Records not in the map fall back to the default status and an empty disposition.
    """
    dispositions = dispositions or {}
    comments = [r for r in records if r.get("locatorType") == "comment"]
    # Stable ordering: by file, then page, then locator.
    comments.sort(key=lambda r: (r.get("file", ""), r.get("page", 1), str(r.get("locator", ""))))

    rows = []
    for r in comments:
        disp = dispositions.get(r.get("key", ""), {}) or {}
        status = disp.get("status") if disp.get("status") in STATUSES else STATUS_DEFAULT
        rows.append({
            "key": r.get("key", ""),
            "file": r.get("file", ""),
            "page": r.get("page", 1),
            "locator": r.get("locator", ""),
            "author": r.get("author", ""),
            "commentDate": r.get("commentDate", ""),
            "note": r.get("note", ""),
            "anchorText": r.get("anchorText", ""),
            "text": r.get("text", ""),
            "commentGroup": r.get("commentGroup"),
            "commentCount": r.get("commentCount", 1),
            "similarGroup": r.get("similarGroup"),
            "similarCount": r.get("similarCount", 0),
            "status": status,
            "disposition": disp.get("disposition", ""),
            "threadRoot": r.get("threadRoot"),
            "threadParent": r.get("threadParent"),
            "threadDepth": r.get("threadDepth", 0),
            "threadReplies": r.get("threadReplies", 0),
            "threadDone": bool(r.get("threadDone")),
        })

    by_status = {s: sum(1 for row in rows if row["status"] == s) for s in STATUSES}
    return {
        "generatedAt": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "total": len(rows),
        "byStatus": by_status,
        "rows": rows,
    }


def _esc(text: str) -> str:
    return (
        (text or "")
        .replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
    )


_STATUS_CLASS = {"待处理": "pending", "已处理": "done", "需复核": "review"}


def render_response_html(response: dict, title: str = "审阅答复表") -> str:
    """Render a self-contained single-page HTML response-to-reviewers table."""
    rows = response.get("rows", [])
    by_status = response.get("byStatus", {})
    total = response.get("total", 0)

    row_html = []
    for i, r in enumerate(rows, start=1):
        status = r.get("status") or STATUS_DEFAULT
        cls = _STATUS_CLASS.get(status, "pending")
        disp = _esc(r.get("disposition", ""))
        # audit suggestion badge (only when present)
        sug_html = ""
        if r.get("suggestedStatus"):
            sug_cls = _STATUS_CLASS.get(r["suggestedStatus"], "pending")
            sug_html = (
                f"<div class='sug'>建议：<span class='status {sug_cls}'>{_esc(r['suggestedStatus'])}</span>"
                f"<span class='meta'>{_esc(r.get('auditReason', ''))}</span></div>"
            )
        reply_html = ""
        thread_meta = ""
        if r.get("threadDepth", 0) > 0:
            reply_html = "<span class='reply-tag'>↳ 回复</span> "
        if r.get("threadReplies", 0) > 0:
            thread_meta += f"<div class='meta'>线程：共 {int(r['threadReplies'])} 条回复</div>"
        if r.get("threadDone"):
            thread_meta += "<div class='meta'>线程已标记为已解决</div>"
        row_html.append(
            "<tr>"
            f"<td class='c'>{i}</td>"
            f"<td>{_esc(r['file'])}<div class='meta'>P{r['page']} · {_esc(str(r['locator']))}</div></td>"
            f"<td>{_esc(r['author'] or '（未知）')}<div class='meta'>{_esc(r.get('commentDate', ''))}</div></td>"
            f"<td class='note-cell'>{reply_html}{_esc(r['note'] or '（空批注）')}"
            f"<div class='meta'>原文：{_esc(r.get('anchorText') or r.get('text') or '（未锚定）')}</div>{thread_meta}</td>"
            f"<td class='c'><span class='status {cls}'>{_esc(status)}</span>{sug_html}</td>"
            f"<td class='disp'>{disp}</td>"
            "</tr>"
        )

    stats = " · ".join(f"{s} {by_status.get(s, 0)}" for s in STATUSES)

    return f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>{_esc(title)}</title>
<style>
  :root {{ --ink:#1f2937; --muted:#6b7280; --line:#e5e7eb; --accent:#1f4e79; }}
  * {{ box-sizing:border-box; }}
  body {{ font-family:"Microsoft YaHei","PingFang SC",system-ui,sans-serif; color:var(--ink); margin:0; background:#f5f6f8; line-height:1.6; }}
  .wrap {{ max-width:1080px; margin:0 auto; padding:28px 20px 60px; }}
  header {{ background:linear-gradient(135deg,#1f4e79,#2f6ba0); color:#fff; border-radius:12px; padding:24px 30px; margin-bottom:20px; }}
  header h1 {{ margin:0 0 6px; font-size:22px; }}
  header .sub {{ opacity:.85; font-size:13px; }}
  .bar {{ display:flex; gap:16px; flex-wrap:wrap; margin-bottom:18px; }}
  .chip {{ background:#fff; border:1px solid var(--line); border-radius:8px; padding:8px 16px; font-size:13px; color:var(--ink); }}
  .chip b {{ color:var(--accent); font-size:16px; }}
  table {{ width:100%; border-collapse:collapse; font-size:13px; background:#fff; }}
  th,td {{ border:1px solid var(--line); padding:8px 10px; text-align:left; vertical-align:top; }}
  th {{ background:#f0f4f9; font-weight:600; }}
  td.c,th.c {{ text-align:center; }}
  .meta {{ color:var(--muted); font-size:11px; margin-top:3px; }}
  .note-cell {{ max-width:340px; }}
  .disp {{ min-width:220px; white-space:pre-wrap; }}
  .status {{ display:inline-block; border-radius:6px; padding:1px 8px; font-size:12px; }}
  .status.pending {{ background:#fff7ed; color:#b45309; border:1px solid #fed7aa; }}
  .status.done {{ background:#ecfdf5; color:#047857; border:1px solid #a7f3d0; }}
  .status.review {{ background:#fdf2f8; color:#be185d; border:1px solid #fbcfe8; }}
  .sug {{ margin-top:5px; font-size:11px; }}
  .sug .status {{ margin-right:5px; }}
  .reply-tag {{ display:inline-block; background:#eef2ff; color:#4338ca; border:1px solid #c7d2fe; border-radius:5px; padding:0 6px; font-size:11px; margin-right:4px; }}
  footer {{ text-align:center; color:var(--muted); font-size:12px; margin-top:8px; }}
  @media print {{ body{{background:#fff}} }}
</style>
</head>
<body>
<div class="wrap">
  <header>
    <h1>{_esc(title)}</h1>
    <div class="sub">生成时间：{_esc(response.get('generatedAt', ''))} · 共 {total} 条批注</div>
  </header>

  <div class="bar">
    <div class="chip">总计 <b>{total}</b></div>
    <div class="chip">待处理 <b>{by_status.get('待处理', 0)}</b></div>
    <div class="chip">已处理 <b>{by_status.get('已处理', 0)}</b></div>
    <div class="chip">需复核 <b>{by_status.get('需复核', 0)}</b></div>
  </div>

  <table>
    <thead>
      <tr>
        <th class="c" style="width:44px">#</th>
        <th style="width:160px">位置</th>
        <th style="width:120px">批注人</th>
        <th>批注内容</th>
        <th class="c" style="width:90px">处理状态</th>
        <th>处理说明</th>
      </tr>
    </thead>
    <tbody>{''.join(row_html)}</tbody>
  </table>

  <footer>由审阅文本汇总工作台自动生成 · 状态与说明可在工作台中编辑后重新导出</footer>
</div>
</body>
</html>
"""
