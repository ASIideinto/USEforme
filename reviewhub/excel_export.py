"""Excel export for extracted review records."""
from __future__ import annotations

from collections import Counter
from datetime import datetime
from pathlib import Path
import threading

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
HEADER_FONT = Font(name="Microsoft YaHei", size=10, bold=True, color="FFFFFF")
BODY_FONT = Font(name="Microsoft YaHei", size=10)
BOLD_FONT = Font(name="Microsoft YaHei", size=10, bold=True)
LINK_FONT = Font(name="Microsoft YaHei", size=10, color="0563C1", underline="single")
RED_FONT = Font(name="Microsoft YaHei", size=10, bold=True, color="C00000")
INS_FONT = Font(name="Microsoft YaHei", size=10, bold=True, color="1D4ED8")
REV_FONT = Font(name="Microsoft YaHei", size=10, bold=True, color="C00000")
AMBER_FONT = Font(name="Microsoft YaHei", size=10, color="B45309")
SIM_FONT = Font(name="Microsoft YaHei", size=10, bold=True, color="6D28D9")
THIN = Side(style="thin", color="D0D7DE")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
WRAP = Alignment(vertical="top", wrap_text=True)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)

HEADERS = [
    ("序号", 6),
    ("文件名", 26),
    ("页", 5),
    ("定位ID", 14),
    ("类型", 10),
    ("分类", 14),
    ("原文全文", 46),
    ("标红片段", 22),
    ("标红颜色", 12),
    ("批注内容", 26),
    ("批注/修订人", 14),
    ("批注/修订时间", 16),
    ("锚定原文", 24),
    ("修订内容", 26),
    ("重复批注", 12),
    ("相似批注", 16),
    ("X", 9),
    ("Y", 9),
    ("宽", 9),
    ("高", 9),
    ("跳转链接", 44),
    ("本地文件路径", 46),
]

CENTER_COLS = {1, 2, 3, 4, 5, 17, 18, 19, 20}
RED_COL = 8
REV_COL = 14
DUP_COL = 15
SIM_COL = 16
LINK_COL = 21
PATH_COL = 22


def build_workbook(
    records: list[dict],
    base_url: str,
    local_paths: dict[str, str] | None = None,
    hide_paths: bool = False,
) -> Workbook:
    local_paths = {} if hide_paths else (local_paths or {})
    wb = Workbook()
    ws = wb.active
    ws.title = "明细"

    for col, (title, width) in enumerate(HEADERS, start=1):
        cell = ws.cell(row=1, column=col, value=title)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = CENTER
        cell.border = BORDER
        ws.column_dimensions[get_column_letter(col)].width = width
    ws.row_dimensions[1].height = 24
    ws.freeze_panes = "A2"

    for i, r in enumerate(records, start=1):
        row = i + 1
        jump_url = (
            f"{base_url.rstrip('/')}/view?file={_q(r['file'])}"
            f"&page={r.get('page', 1)}&shape={_q(str(r.get('locator', '')))}"
        )
        path = local_paths.get(r["file"], "")
        dup_count = r.get("commentCount", 1) if r.get("locatorType") == "comment" else 1
        dup = (
            f"组{r['commentGroup']} ×{dup_count}"
            if r.get("commentGroup") and dup_count > 1 else ""
        )
        sim = ""
        if r.get("locatorType") == "comment" and r.get("similarGroup"):
            variants = r.get("similarTexts") or []
            sim = f"相似组S{r['similarGroup']} ×{r.get('similarCount', 1)}"
            if len(variants) > 1:
                sim += f"（{len(variants)}种表述）"
        values = [
            i,
            r["file"],
            r.get("page", 1),
            r.get("locator", ""),
            r.get("shapeType", ""),
            r.get("category", ""),
            r.get("text", ""),
            r.get("markedText", ""),
            ", ".join(r.get("markedColors", [])),
            r.get("note", ""),
            r.get("author", ""),
            r.get("commentDate", ""),
            r.get("anchorText", ""),
            r.get("revisionText", ""),
            dup,
            sim,
            r.get("x", 0), r.get("y", 0), r.get("w", 0), r.get("h", 0),
            "跳转到工作台",
            path,
        ]
        for col, v in enumerate(values, start=1):
            cell = ws.cell(row=row, column=col, value=v)
            cell.font = BODY_FONT
            cell.border = BORDER
            cell.alignment = WRAP if col not in CENTER_COLS else CENTER
        mark_cell = ws.cell(row=row, column=RED_COL)
        if mark_cell.value:
            mark_cell.font = RED_FONT
        rev_cell = ws.cell(row=row, column=REV_COL)
        if r.get("revisionType") == "delete":
            rev_cell.font = REV_FONT
        elif r.get("revisionType") == "insert":
            rev_cell.font = INS_FONT
        dup_cell = ws.cell(row=row, column=DUP_COL)
        if dup:
            dup_cell.font = AMBER_FONT
        sim_cell = ws.cell(row=row, column=SIM_COL)
        if sim:
            sim_cell.font = SIM_FONT
        link_cell = ws.cell(row=row, column=LINK_COL)
        link_cell.hyperlink = jump_url
        link_cell.font = LINK_FONT
        link_cell.alignment = WRAP
        path_cell = ws.cell(row=row, column=PATH_COL)
        if path:
            path_cell.hyperlink = Path(path).resolve().as_uri()
            path_cell.font = LINK_FONT
    if records:
        ws.auto_filter.ref = f"A1:{get_column_letter(len(HEADERS))}{len(records) + 1}"

    # ---- statistics sheet ----
    st = wb.create_sheet("统计")
    files = sorted({r["file"] for r in records})
    categories = sorted({r["category"] for r in records})
    total_by_cat = Counter(r["category"] for r in records)
    red_by_cat = Counter(r["category"] for r in records if r.get("marked"))
    matrix: dict[tuple[str, str], int] = Counter((r["file"], r["category"]) for r in records)

    st.cell(row=1, column=1, value="文件 / 分类").font = HEADER_FONT
    st.cell(row=1, column=1).fill = HEADER_FILL
    st.cell(row=1, column=1).alignment = CENTER
    for j, cat in enumerate(categories, start=2):
        c = st.cell(row=1, column=j, value=cat)
        c.font = HEADER_FONT
        c.fill = HEADER_FILL
        c.alignment = CENTER
    for j, name in ((len(categories) + 2, "合计"), (len(categories) + 3, "其中含标红")):
        c = st.cell(row=1, column=j, value=name)
        c.font = HEADER_FONT
        c.fill = HEADER_FILL
        c.alignment = CENTER

    for i, f in enumerate(files, start=2):
        st.cell(row=i, column=1, value=f).font = BODY_FONT
        row_total = 0
        for j, cat in enumerate(categories, start=2):
            n = matrix.get((f, cat), 0)
            c = st.cell(row=i, column=j, value=n)
            c.font = BODY_FONT
            c.alignment = CENTER
            row_total += n
        row_red = sum(1 for r in records if r["file"] == f and r.get("marked"))
        st.cell(row=i, column=len(categories) + 2, value=row_total).alignment = CENTER
        st.cell(row=i, column=len(categories) + 3, value=row_red).alignment = CENTER

    last = len(files) + 1
    st.cell(row=last + 1, column=1, value="合计").font = BOLD_FONT
    for j, cat in enumerate(categories, start=2):
        st.cell(row=last + 1, column=j, value=total_by_cat.get(cat, 0)).alignment = CENTER
    st.cell(row=last + 1, column=len(categories) + 2, value=len(records)).alignment = CENTER
    st.cell(row=last + 1, column=len(categories) + 3, value=sum(red_by_cat.values())).alignment = CENTER

    row = last + 3
    st.cell(row=row, column=1, value="含标红分类明细").font = BOLD_FONT
    st.cell(row=row + 1, column=1, value="分类")
    st.cell(row=row + 1, column=2, value="含标红条目数")
    for k, (cat, n) in enumerate(sorted(red_by_cat.items()), start=row + 2):
        st.cell(row=k, column=1, value=cat).font = BODY_FONT
        st.cell(row=k, column=2, value=n).alignment = CENTER

    # Duplicate comment consolidation (comments only)
    dup_groups: dict[int, list[dict]] = {}
    for r in records:
        if r.get("locatorType") == "comment" and r.get("commentGroup"):
            dup_groups.setdefault(int(r["commentGroup"]), []).append(r)
    row = max(row + len(red_by_cat) + 4, last + 6)
    st.cell(row=row, column=1, value="批注重复汇总（仅批注文案）").font = BOLD_FONT
    dup_headers = ["重复组", "批注内容", "出现次数", "批注人", "涉及文件"]
    for j, name in enumerate(dup_headers, start=1):
        c = st.cell(row=row + 1, column=j, value=name)
        c.font = HEADER_FONT
        c.fill = HEADER_FILL
        c.alignment = CENTER
    if dup_groups:
        for offset, (gid, members) in enumerate(sorted(dup_groups.items()), start=row + 2):
            authors = "、".join(sorted({m.get("author", "") for m in members if m.get("author")}))
            files_in = "、".join(sorted({m["file"] for m in members}))
            st.cell(row=offset, column=1, value=f"组{gid}").alignment = CENTER
            st.cell(row=offset, column=2, value=members[0].get("note", "")).font = BODY_FONT
            st.cell(row=offset, column=2).alignment = WRAP
            st.cell(row=offset, column=3, value=len(members)).alignment = CENTER
            st.cell(row=offset, column=4, value=authors).font = BODY_FONT
            st.cell(row=offset, column=5, value=files_in).font = BODY_FONT
            st.cell(row=offset, column=5).alignment = WRAP
        last_dup = row + 1 + len(dup_groups)
    else:
        st.cell(row=row + 2, column=1, value="（无重复批注）")
        last_dup = row + 2

    # Similar-comment clusters (comments only): near-identical wording across reviewers
    sim_groups: dict[int, list[dict]] = {}
    for r in records:
        if r.get("locatorType") == "comment" and r.get("similarGroup"):
            sim_groups.setdefault(int(r["similarGroup"]), []).append(r)
    row = last_dup + 3
    st.cell(row=row, column=1, value="批注相似聚类（近似表述归组，按出现次数排序）").font = BOLD_FONT
    sim_headers = ["相似组", "代表文案", "出现次数", "批注人", "全部表述", "涉及文件"]
    for j, name in enumerate(sim_headers, start=1):
        c = st.cell(row=row + 1, column=j, value=name)
        c.font = HEADER_FONT
        c.fill = HEADER_FILL
        c.alignment = CENTER
    if sim_groups:
        for offset, (gid, members) in enumerate(sorted(sim_groups.items()), start=row + 2):
            variants = sorted({(m.get("note") or "").strip() for m in members if (m.get("note") or "").strip()})
            counts = Counter((m.get("note") or "").strip() for m in members)
            representative = max(variants, key=lambda t: (counts.get(t, 0), -len(t))) if variants else ""
            authors = "、".join(sorted({m.get("author", "") for m in members if m.get("author")}))
            files_in = "、".join(sorted({m["file"] for m in members}))
            st.cell(row=offset, column=1, value=f"相似组S{gid}").alignment = CENTER
            c = st.cell(row=offset, column=2, value=representative)
            c.font = BODY_FONT
            c.alignment = WRAP
            st.cell(row=offset, column=3, value=len(members)).alignment = CENTER
            st.cell(row=offset, column=4, value=authors).font = BODY_FONT
            c = st.cell(row=offset, column=5, value=" / ".join(variants))
            c.font = BODY_FONT
            c.alignment = WRAP
            c = st.cell(row=offset, column=6, value=files_in)
            c.font = BODY_FONT
            c.alignment = WRAP
        last_sim = row + 1 + len(sim_groups)
    else:
        st.cell(row=row + 2, column=1, value="（无相似批注）")
        last_sim = row + 2

    # Tracked-change summary (Word revisions, by reviewer)
    rev_records = [r for r in records if r.get("locatorType") == "revision"]
    row = last_sim + 3
    st.cell(row=row, column=1, value="Word 修订汇总（按修订人）").font = BOLD_FONT
    for j, name in enumerate(["修订人", "插入", "删除", "合计"], start=1):
        c = st.cell(row=row + 1, column=j, value=name)
        c.font = HEADER_FONT
        c.fill = HEADER_FILL
        c.alignment = CENTER
    if rev_records:
        authors = sorted({(r.get("author") or "（未知）") for r in rev_records})
        for offset, author in enumerate(authors, start=row + 2):
            mine = [r for r in rev_records if (r.get("author") or "（未知）") == author]
            ins_n = sum(1 for r in mine if r.get("revisionType") == "insert")
            del_n = sum(1 for r in mine if r.get("revisionType") == "delete")
            st.cell(row=offset, column=1, value=author).font = BODY_FONT
            st.cell(row=offset, column=2, value=ins_n).alignment = CENTER
            st.cell(row=offset, column=3, value=del_n).alignment = CENTER
            st.cell(row=offset, column=4, value=ins_n + del_n).alignment = CENTER
    else:
        st.cell(row=row + 2, column=1, value="（无修订）")

    st.column_dimensions["A"].width = 30
    for j in range(2, len(categories) + 4):
        st.column_dimensions[get_column_letter(j)].width = 16
    for j, width in ((2, 30), (3, 10), (4, 24), (5, 40), (6, 36)):
        if j >= len(categories) + 2:
            current = st.column_dimensions[get_column_letter(j)].width
            st.column_dimensions[get_column_letter(j)].width = max(current or 0, width)
    return wb


_save_lock = threading.Lock()


def save_workbook(
    records: list[dict],
    base_url: str,
    local_paths: dict[str, str] | None,
    out_dir: Path,
    hide_paths: bool = False,
) -> Path:
    out_dir.mkdir(parents=True, exist_ok=True)
    wb = build_workbook(records, base_url, local_paths, hide_paths=hide_paths)
    # Serialize naming + save so two concurrent exports never overwrite each other.
    with _save_lock:
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        path = out_dir / f"审阅汇总_{stamp}.xlsx"
        n = 2
        while path.exists():
            path = out_dir / f"审阅汇总_{stamp}_{n}.xlsx"
            n += 1
        wb.save(path)
    return path


def _q(value: str) -> str:
    from urllib.parse import quote
    return quote(value, safe="")
