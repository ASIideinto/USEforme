"""Review brief: distill extracted review records into an executive summary.

Reuses the already-merged records (with duplicate grouping and similarity
clustering applied) to produce a compact, human-readable brief that answers:
what was reviewed, by whom, what got marked/annotated, which paragraphs several
reviewers cared about, and what the top recurring comments are.
"""
from __future__ import annotations

from collections import Counter
from datetime import datetime
from pathlib import Path

from .compare import build_compare


def _sorted_authors(authors: set[str]) -> list[str]:
    return sorted(a for a in authors if a)


def build_brief(results: list[dict], records: list[dict]) -> dict:
    """Build a structured review brief from extracted results and records."""
    records = list(records)
    files = sorted({r.get("file", "") for r in records})
    categories = sorted({r.get("category", "") for r in records if r.get("category")})

    # ---- global tallies ----
    total = len(records)
    marked = [r for r in records if r.get("marked")]
    comments = [r for r in records if r.get("locatorType") == "comment"]
    revisions = [r for r in records if r.get("locatorType") == "revision"]
    reds = [r for r in records if r.get("locatorType") == "red"]

    authors = _sorted_authors({(r.get("author") or "").strip() for r in records})

    # ---- per-file overview ----
    file_rows = []
    for f in files:
        mine = [r for r in records if r.get("file") == f]
        res = next((x for x in results if x.get("file") == f), {})
        file_rows.append({
            "name": f,
            "type": res.get("type") or "",
            "pageCount": res.get("pageCount", 0),
            "recordCount": len(mine),
            "markedCount": sum(1 for r in mine if r.get("marked")),
            "commentCount": sum(1 for r in mine if r.get("locatorType") == "comment"),
            "revisionCount": sum(1 for r in mine if r.get("locatorType") == "revision"),
        })

    # ---- per-category distribution ----
    cat_by_file: dict[str, Counter] = {}
    for r in records:
        cat_by_file.setdefault(r.get("file", ""), Counter())[r.get("category", "")] += 1
    cat_total = Counter(r.get("category", "") for r in records)

    # ---- per-reviewer summary ----
    reviewer_rows = []
    for a in authors:
        mine = [r for r in records if (r.get("author") or "").strip() == a]
        reviewer_rows.append({
            "author": a,
            "commentCount": sum(1 for r in mine if r.get("locatorType") == "comment"),
            "redCount": sum(1 for r in mine if r.get("locatorType") == "red"),
            "revisionInsert": sum(1 for r in mine if r.get("revisionType") == "insert"),
            "revisionDelete": sum(1 for r in mine if r.get("revisionType") == "delete"),
            "total": len(mine),
        })

    # ---- revision summary (by reviewer) ----
    rev_authors = _sorted_authors({(r.get("author") or "（未知）") for r in revisions})
    revision_rows = []
    for a in rev_authors:
        mine = [r for r in revisions if (r.get("author") or "（未知）") == a]
        revision_rows.append({
            "author": a,
            "insert": sum(1 for r in mine if r.get("revisionType") == "insert"),
            "delete": sum(1 for r in mine if r.get("revisionType") == "delete"),
        })

    # ---- duplicate comment groups (exact) ----
    dup_groups: dict[int, list[dict]] = {}
    for r in comments:
        if r.get("commentGroup"):
            dup_groups.setdefault(int(r["commentGroup"]), []).append(r)
    duplicate_rows = []
    for gid in sorted(dup_groups):
        members = dup_groups[gid]
        duplicate_rows.append({
            "group": gid,
            "note": members[0].get("note", ""),
            "count": len(members),
            "authors": _sorted_authors({(m.get("author") or "") for m in members}),
            "files": sorted({m.get("file", "") for m in members}),
        })

    # ---- similar comment clusters (near-identical) ----
    sim_groups: dict[int, list[dict]] = {}
    for r in comments:
        if r.get("similarGroup"):
            sim_groups.setdefault(int(r["similarGroup"]), []).append(r)
    similar_rows = []
    for gid in sorted(sim_groups):
        members = sim_groups[gid]
        variants = sorted({(m.get("note") or "").strip() for m in members if (m.get("note") or "").strip()})
        counts = Counter((m.get("note") or "").strip() for m in members)
        representative = max(variants, key=lambda t: (counts.get(t, 0), -len(t))) if variants else ""
        similar_rows.append({
            "group": gid,
            "representative": representative,
            "variants": variants,
            "count": len(members),
            "authors": _sorted_authors({(m.get("author") or "") for m in members}),
            "files": sorted({m.get("file", "") for m in members}),
        })

    # ---- multi-reviewer hotspots (shared paragraphs) ----
    shared_rows = []
    try:
        cmp = build_compare(results, records)
        for row in cmp.get("rows", []):
            if not row.get("shared"):
                continue
            cells = row.get("cells", [])
            texts = [c.get("text", "") for c in cells if not c.get("missing")]
            anns = []
            for c in cells:
                for a in c.get("annotations", []):
                    anns.append({
                        "author": a.get("author", ""),
                        "type": a.get("type", ""),
                        "note": a.get("note", ""),
                        "markedText": a.get("markedText", ""),
                    })
            shared_rows.append({
                "text": (texts[0] if texts else ""),
                "annotations": anns,
                "filesWithAnnotations": row.get("filesWithAnnotations", 0),
            })
    except ValueError:
        # fewer than two docx files -> no shared-paragraph view
        pass

    return {
        "generatedAt": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "totals": {
            "files": len(files),
            "records": total,
            "marked": len(marked),
            "reds": len(reds),
            "comments": len(comments),
            "revisions": len(revisions),
            "authors": len(authors),
        },
        "categories": categories,
        "categoryTotal": {c: cat_total.get(c, 0) for c in categories},
        "fileRows": file_rows,
        "reviewerRows": reviewer_rows,
        "revisionRows": revision_rows,
        "duplicateRows": duplicate_rows,
        "similarRows": similar_rows,
        "sharedRows": shared_rows,
    }


def _esc(text: str) -> str:
    return (
        (text or "")
        .replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
    )


def render_brief_html(brief: dict, title: str = "审阅简报") -> str:
    """Render a self-contained single-page HTML review brief."""
    t = brief.get("totals", {})
    files = brief.get("fileRows", [])
    cats = brief.get("categories", [])
    cat_total = brief.get("categoryTotal", {})
    reviewers = brief.get("reviewerRows", [])
    revisions = brief.get("revisionRows", [])
    dups = brief.get("duplicateRows", [])
    sims = brief.get("similarRows", [])
    shared = brief.get("sharedRows", [])

    def file_rows_html() -> str:
        if not files:
            return '<p class="empty">无文件</p>'
        rows = []
        for f in files:
            rows.append(
                "<tr>"
                f"<td>{_esc(f['name'])}</td>"
                f"<td class='c'>{_esc(f['type'])}</td>"
                f"<td class='c'>{f['pageCount']}</td>"
                f"<td class='c'>{f['recordCount']}</td>"
                f"<td class='c'>{f['markedCount']}</td>"
                f"<td class='c'>{f['commentCount']}</td>"
                f"<td class='c'>{f['revisionCount']}</td>"
                "</tr>"
            )
        return "".join(rows)

    def cat_html() -> str:
        if not cats:
            return '<p class="empty">无分类数据</p>'
        cells = "".join(f"<th>{_esc(c)}</th>" for c in cats)
        vals = "".join(f"<td class='c'>{cat_total.get(c, 0)}</td>" for c in cats)
        return (
            "<table><thead><tr><th>分类</th>" + cells + f"<th class='c'>合计</th></tr></thead>"
            f"<tbody><tr><td>数量</td>{vals}<td class='c'>{t.get('records', 0)}</td></tr></tbody></table>"
        )

    def reviewer_html() -> str:
        if not reviewers:
            return '<p class="empty">无审阅人信息</p>'
        rows = []
        for r in reviewers:
            rows.append(
                "<tr>"
                f"<td>{_esc(r['author'])}</td>"
                f"<td class='c'>{r['commentCount']}</td>"
                f"<td class='c'>{r['redCount']}</td>"
                f"<td class='c'>{r['revisionInsert']}</td>"
                f"<td class='c'>{r['revisionDelete']}</td>"
                f"<td class='c'>{r['total']}</td>"
                "</tr>"
            )
        return (
            "<table><thead><tr><th>审阅人</th><th class='c'>批注</th><th class='c'>标红</th>"
            "<th class='c'>修订·插入</th><th class='c'>修订·删除</th><th class='c'>合计</th></tr></thead>"
            f"<tbody>{''.join(rows)}</tbody></table>"
        )

    def revision_html() -> str:
        if not revisions:
            return '<p class="empty">无 Word 修订记录</p>'
        rows = []
        for r in revisions:
            rows.append(
                "<tr>"
                f"<td>{_esc(r['author'])}</td>"
                f"<td class='c'>{r['insert']}</td>"
                f"<td class='c'>{r['delete']}</td>"
                f"<td class='c'>{r['insert'] + r['delete']}</td>"
                "</tr>"
            )
        return (
            "<table><thead><tr><th>修订人</th><th class='c'>插入</th><th class='c'>删除</th><th class='c'>合计</th></tr></thead>"
            f"<tbody>{''.join(rows)}</tbody></table>"
        )

    def dup_html() -> str:
        if not dups:
            return '<p class="empty">无重复批注</p>'
        items = []
        for d in dups:
            items.append(
                "<li>"
                f"<span class='badge'>组{d['group']} ×{d['count']}</span> "
                f"<span class='note'>{_esc(d['note'])}</span>"
                f"<div class='meta'>批注人：{_esc('、'.join(d['authors']) or '（未知）')} · 涉及：{_esc('、'.join(d['files']))}</div>"
                "</li>"
            )
        return f"<ol class='group-list'>{''.join(items)}</ol>"

    def sim_html() -> str:
        if not sims:
            return '<p class="empty">无相似批注聚类</p>'
        items = []
        for s in sims:
            items.append(
                "<li>"
                f"<span class='badge purple'>S{s['group']} ×{s['count']}</span> "
                f"<span class='note'>{_esc(s['representative'])}</span>"
                f"<div class='meta'>全部表述：{_esc(' / '.join(s['variants']))}</div>"
                f"<div class='meta'>批注人：{_esc('、'.join(s['authors']) or '（未知）')} · 涉及：{_esc('、'.join(s['files']))}</div>"
                "</li>"
            )
        return f"<ol class='group-list'>{''.join(items)}</ol>"

    def shared_html() -> str:
        if not shared:
            return '<p class="empty">暂无多人共同关注的段落（需至少两份 Word 文档）</p>'
        items = []
        for s in shared:
            ann_bits = []
            for a in s["annotations"]:
                kind = {"comment": "批注", "red": "标红", "revision": "修订"}.get(a.get("type"), a.get("type"))
                body = a.get("note") or a.get("markedText") or ""
                ann_bits.append(f"<span class='ann'><b>{_esc(a.get('author') or '（未知）')}</b>·{_esc(kind)}：{_esc(body)}</span>")
            items.append(
                "<li>"
                f"<div class='para'>{_esc(s['text'])}</div>"
                f"<div class='anns'>{''.join(ann_bits)}</div>"
                "</li>"
            )
        return f"<ul class='shared-list'>{''.join(items)}</ul>"

    return f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>{_esc(title)}</title>
<style>
  :root {{ --ink:#1f2937; --muted:#6b7280; --line:#e5e7eb; --accent:#1f4e79; --red:#c00000; --purple:#6d28d9; }}
  * {{ box-sizing:border-box; }}
  body {{ font-family:"Microsoft YaHei","PingFang SC",system-ui,sans-serif; color:var(--ink); margin:0; background:#f5f6f8; line-height:1.6; }}
  .wrap {{ max-width:920px; margin:0 auto; padding:28px 20px 60px; }}
  header {{ background:linear-gradient(135deg,#1f4e79,#2f6ba0); color:#fff; border-radius:12px; padding:26px 30px; margin-bottom:22px; }}
  header h1 {{ margin:0 0 6px; font-size:24px; }}
  header .sub {{ opacity:.85; font-size:13px; }}
  .cards {{ display:grid; grid-template-columns:repeat(auto-fit,minmax(120px,1fr)); gap:12px; margin-bottom:24px; }}
  .card {{ background:#fff; border:1px solid var(--line); border-radius:10px; padding:14px 16px; text-align:center; }}
  .card .num {{ font-size:26px; font-weight:700; color:var(--accent); }}
  .card .lbl {{ font-size:12px; color:var(--muted); margin-top:2px; }}
  section {{ background:#fff; border:1px solid var(--line); border-radius:10px; padding:20px 22px; margin-bottom:18px; }}
  h2 {{ font-size:16px; margin:0 0 14px; padding-bottom:8px; border-bottom:2px solid var(--accent); }}
  table {{ width:100%; border-collapse:collapse; font-size:13px; }}
  th,td {{ border:1px solid var(--line); padding:7px 10px; text-align:left; }}
  th {{ background:#f0f4f9; font-weight:600; }}
  td.c,th.c {{ text-align:center; }}
  .empty {{ color:var(--muted); font-size:13px; margin:4px 0; }}
  .group-list {{ margin:0; padding-left:22px; }}
  .group-list li {{ margin-bottom:10px; }}
  .badge {{ display:inline-block; background:#fff7ed; color:#b45309; border:1px solid #fed7aa; border-radius:6px; padding:0 8px; font-size:12px; margin-right:6px; }}
  .badge.purple {{ background:#f5f3ff; color:var(--purple); border-color:#ddd6fe; }}
  .note {{ font-weight:600; }}
  .meta {{ color:var(--muted); font-size:12px; margin-top:2px; }}
  .shared-list {{ margin:0; padding-left:20px; }}
  .shared-list li {{ margin-bottom:14px; }}
  .para {{ font-weight:600; margin-bottom:4px; }}
  .anns {{ display:flex; flex-wrap:wrap; gap:6px; }}
  .ann {{ background:#f3f4f6; border-radius:6px; padding:2px 8px; font-size:12px; color:#374151; }}
  footer {{ text-align:center; color:var(--muted); font-size:12px; margin-top:8px; }}
  @media print {{ body{{background:#fff}} section{{box-shadow:none}} }}
</style>
</head>
<body>
<div class="wrap">
  <header>
    <h1>{_esc(title)}</h1>
    <div class="sub">生成时间：{_esc(brief.get('generatedAt', ''))} · 共 {t.get('files', 0)} 个文件</div>
  </header>

  <div class="cards">
    <div class="card"><div class="num">{t.get('records', 0)}</div><div class="lbl">标注条目</div></div>
    <div class="card"><div class="num" style="color:var(--red)">{t.get('marked', 0)}</div><div class="lbl">含标红</div></div>
    <div class="card"><div class="num">{t.get('comments', 0)}</div><div class="lbl">批注</div></div>
    <div class="card"><div class="num">{t.get('revisions', 0)}</div><div class="lbl">修订</div></div>
    <div class="card"><div class="num">{t.get('authors', 0)}</div><div class="lbl">审阅人</div></div>
  </div>

  <section>
    <h2>文件概览</h2>
    <table><thead><tr><th>文件</th><th class='c'>类型</th><th class='c'>页</th><th class='c'>条目</th><th class='c'>标红</th><th class='c'>批注</th><th class='c'>修订</th></tr></thead>
    <tbody>{file_rows_html()}</tbody></table>
  </section>

  <section>
    <h2>分类分布</h2>
    {cat_html()}
  </section>

  <section>
    <h2>按审阅人汇总</h2>
    {reviewer_html()}
  </section>

  <section>
    <h2>高频相似批注 TopN</h2>
    {sim_html()}
  </section>

  <section>
    <h2>重复批注</h2>
    {dup_html()}
  </section>

  <section>
    <h2>Word 修订汇总</h2>
    {revision_html()}
  </section>

  <section>
    <h2>多人共同关注段落</h2>
    {shared_html()}
  </section>

  <footer>由审阅文本汇总工作台自动生成</footer>
</div>
</body>
</html>
"""
