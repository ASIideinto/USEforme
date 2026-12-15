"""Excel export for extracted review records."""
from __future__ import annotations

from collections import Counter
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
HEADER_FONT = Font(name="Microsoft YaHei", size=10, bold=True, color="FFFFFF")
BODY_FONT = Font(name="Microsoft YaHei", size=10)
LINK_FONT = Font(name="Microsoft YaHei", size=10, color="0563C1", underline="single")
RED_FONT = Font(name="Microsoft YaHei", size=10, bold=True, color="C00000")
THIN = Side(style="thin", color="D0D7DE")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
WRAP = Alignment(vertical="top", wrap_text=True)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)

HEADERS = [
    ("序号", 6),
    ("文件名", 26),
    ("页", 5),
    ("形状ID", 8),
    ("形状类型", 10),
    ("分类", 18),
    ("原文全文", 46),
    ("标红片段", 22),
    ("标红颜色", 12),
    ("批注内容(预留)", 24),
    ("批注人(预留)", 12),
    ("重复标记", 10),
    ("X", 9),
    ("Y", 9),
    ("宽", 9),
    ("高", 9),
    ("跳转链接", 44),
    ("本地文件路径", 46),
]


def build_workbook(records: list[dict], base_url: str, local_paths: dict[str, str] | None = None) -> Workbook:
    local_paths = local_paths or {}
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
        jump_url = (
            f"{base_url.rstrip('/')}/view?file={_q(r['file'])}"
            f"&page={r.get('page', 1)}&shape={_q(str(r.get('locator', '')))}"
        )
        path = local_paths.get(r["file"], "")
        dup = f"重复x{r['duplicateCount']}" if r.get("duplicateCount", 1) > 1 else ""
        values = [
            i, r["file"], r.get("page", 1), r.get("locator", ""), r.get("shapeType", ""),
            r.get("category", ""), r.get("text", ""), r.get("markedText", ""),
            ", ".join(r.get("markedColors", [])),
            r.get("note", ""), r.get("author", ""), dup,
            r.get("x", 0), r.get("y", 0), r.get("w", 0), r.get("h", 0),
            "跳转到工作台", path,
        ]
        for col, v in enumerate(values, start=1):
            cell = ws.cell(row=i, column=col, value=v)
            cell.font = BODY_FONT
            cell.border = BORDER
            cell.alignment = CENTER if col in (1, 2, 3, 4, 5, 12, 13, 14, 15, 16) else WRAP
        mark_cell = ws.cell(row=i, column=8)
        if mark_cell.value:
            mark_cell.font = RED_FONT
        if r.get("duplicateCount", 1) > 1:
            ws.cell(row=i, column=12).font = Font(name="Microsoft YaHei", size=10, color="B45309")
        link_cell = ws.cell(row=i, column=17)
        link_cell.hyperlink = jump_url
        link_cell.font = LINK_FONT
        link_cell.alignment = WRAP
        path_cell = ws.cell(row=i, column=18)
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
        row_red = 0
        for j, cat in enumerate(categories, start=2):
            n = matrix.get((f, cat), 0)
            if not n:
                # show red count for category if any
                reds = sum(1 for r in records if r["file"] == f and r["category"] == cat and r.get("marked"))
                n = 0
            else:
                n = matrix[(f, cat)]
            c = st.cell(row=i, column=j, value=n)
            c.font = BODY_FONT
            c.alignment = CENTER
            row_total += n
        row_red = sum(1 for r in records if r["file"] == f and r.get("marked"))
        st.cell(row=i, column=len(categories) + 2, value=row_total).alignment = CENTER
        st.cell(row=i, column=len(categories) + 3, value=row_red).alignment = CENTER

    last = len(files) + 1
    st.cell(row=last + 1, column=1, value="合计").font = Font(name="Microsoft YaHei", size=10, bold=True)
    for j, cat in enumerate(categories, start=2):
        st.cell(row=last + 1, column=j, value=total_by_cat.get(cat, 0)).alignment = CENTER
    st.cell(row=last + 1, column=len(categories) + 2, value=len(records)).alignment = CENTER
    st.cell(row=last + 1, column=len(categories) + 3, value=sum(red_by_cat.values())).alignment = CENTER
    st.cell(row=last + 3, column=1, value="含标红分类明细").font = Font(name="Microsoft YaHei", size=10, bold=True)
    st.cell(row=last + 4, column=1, value="分类")
    st.cell(row=last + 4, column=2, value="含标红条目数")
    for k, (cat, n) in enumerate(sorted(red_by_cat.items()), start=last + 5):
        st.cell(row=k, column=1, value=cat).font = BODY_FONT
        st.cell(row=k, column=2, value=n).alignment = CENTER
    st.column_dimensions["A"].width = 30
    for j in range(2, len(categories) + 4):
        st.column_dimensions[get_column_letter(j)].width = 16
    return wb


def save_workbook(records: list[dict], base_url: str, local_paths: dict[str, str] | None, out_dir: Path) -> Path:
    out_dir.mkdir(parents=True, exist_ok=True)
    wb = build_workbook(records, base_url, local_paths)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    path = out_dir / f"审阅汇总_{stamp}.xlsx"
    wb.save(path)
    return path


def _q(value: str) -> str:
    from urllib.parse import quote
    return quote(value, safe="")
