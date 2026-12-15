"""Multi-reviewer document comparison for Word (.docx) files.

Aligns the paragraphs of the selected docx files (content-based, via difflib)
and reports, for every aligned paragraph, each file's text and the annotations
(comments / red marks / tracked revisions) anchored in it. That makes it easy
to see which paragraphs several reviewers cared about and where texts differ.
"""
from __future__ import annotations

import difflib


def _para_text(block: dict) -> str:
    return "".join((r.get("text") or "") for r in (block.get("runs") or []))


def _norm(text: str) -> str:
    return " ".join(text.split())


def _missing_cell() -> dict:
    return {"missing": True, "paraIndex": None, "text": "", "runs": [], "annotations": []}


PAIR_THRESHOLD = 0.42
GAP_PENALTY = 0.02
MAX_DP_CELLS = 8000


def _similarity(x: str, y: str) -> float:
    if not x and not y:
        return 1.0
    if not x or not y:
        return 0.0
    return difflib.SequenceMatcher(None, x, y, autojunk=False).ratio()


def _align_replace(ref_norm: list[str], other_norm: list[str], i1: int, i2: int, j1: int, j2: int) -> list[tuple]:
    """Order-preserving similarity alignment inside a ``replace`` block.

    Plain sequential pairing pairs unrelated paragraphs when a reviewer both
    inserts and rewrites paragraphs in the same block, so use a small DP that
    pairs paragraphs only when they are similar enough and leaves the rest as
    deletions / insertions. Returns ops in document order:
    ``("pair", ref_idx, other_idx)``, ``("del", ref_idx, None)``, ``("ins", None, other_idx)``.
    """
    n = i2 - i1
    m = j2 - j1
    if n == 0 or m == 0:
        return []
    if n * m > MAX_DP_CELLS:
        ops = []
        pairs = min(n, m)
        for off in range(pairs):
            ops.append(("pair", i1 + off, j1 + off))
        for off in range(pairs, n):
            ops.append(("del", i1 + off, None))
        for off in range(pairs, m):
            ops.append(("ins", None, j1 + off))
        return ops

    sim = [[_similarity(ref_norm[i1 + a], other_norm[j1 + b]) for b in range(m)] for a in range(n)]
    dp = [[0.0] * (m + 1) for _ in range(n + 1)]
    for a in range(1, n + 1):
        dp[a][0] = -GAP_PENALTY * a
    for b in range(1, m + 1):
        dp[0][b] = -GAP_PENALTY * b
    for a in range(1, n + 1):
        for b in range(1, m + 1):
            best = max(dp[a - 1][b] - GAP_PENALTY, dp[a][b - 1] - GAP_PENALTY)
            s = sim[a - 1][b - 1]
            if s >= PAIR_THRESHOLD:
                best = max(best, dp[a - 1][b - 1] + s)
            dp[a][b] = best

    ops: list[tuple] = []
    a, b = n, m
    while a > 0 or b > 0:
        s = sim[a - 1][b - 1] if a > 0 and b > 0 else -1.0
        if a > 0 and b > 0 and s >= PAIR_THRESHOLD and abs(dp[a][b] - (dp[a - 1][b - 1] + s)) < 1e-9:
            ops.append(("pair", i1 + a - 1, j1 + b - 1))
            a -= 1
            b -= 1
        elif a > 0 and abs(dp[a][b] - (dp[a - 1][b] - GAP_PENALTY)) < 1e-9:
            ops.append(("del", i1 + a - 1, None))
            a -= 1
        else:
            ops.append(("ins", None, j1 + b - 1))
            b -= 1
    ops.reverse()
    return ops


def _annot_summary(rec: dict) -> dict:
    return {
        "key": rec.get("key") or f"{rec.get('file')}::{rec.get('page')}:{rec.get('locator')}",
        "file": rec.get("file", ""),
        "locator": rec.get("locator", ""),
        "type": rec.get("locatorType", ""),
        "category": rec.get("category", ""),
        "note": rec.get("note", ""),
        "author": rec.get("author", ""),
        "date": rec.get("commentDate", ""),
        "markedText": rec.get("markedText", ""),
        "revisionText": rec.get("revisionText", ""),
        "revisionType": rec.get("revisionType", ""),
        "anchorText": rec.get("anchorText", ""),
        "text": rec.get("text", ""),
        "commentCount": rec.get("commentCount", 1),
        "commentFiles": rec.get("commentFiles", []),
        "similarGroup": rec.get("similarGroup"),
        "similarCount": rec.get("similarCount", 0),
        "similarTexts": rec.get("similarTexts", []),
    }


def _find_comment(comments: dict, cid):
    if not isinstance(comments, dict):
        return None
    return comments.get(str(cid)) or comments.get(cid)


def _cell_for(res: dict, index: int, rec_by_loc: dict[str, dict]) -> dict:
    block = (res.get("blocks") or [])[index]
    comments = res.get("comments") or {}
    runs_out: list[dict] = []
    locators: list[str] = []
    seen: set[str] = set()

    def add_loc(loc):
        if loc and loc not in seen:
            seen.add(loc)
            locators.append(loc)

    for run in block.get("runs") or []:
        runs_out.append({
            "text": run.get("text", "") or "",
            "color": run.get("color"),
            "bold": bool(run.get("bold")),
            "italic": bool(run.get("italic")),
            "underline": bool(run.get("underline")),
            "revType": run.get("revType"),
        })
        add_loc(run.get("redLocator"))
        add_loc(run.get("revLocator"))
        for cid in run.get("commentIds") or []:
            info = _find_comment(comments, cid)
            add_loc((info or {}).get("locator") or f"comment-{cid}")

    annotations = []
    for loc in locators:
        rec = rec_by_loc.get(loc)
        if rec:
            annotations.append(_annot_summary(rec))

    return {
        "missing": False,
        "paraIndex": index,
        "text": _para_text(block),
        "runs": runs_out,
        "annotations": annotations,
    }


def build_compare(results: list[dict], records: list[dict]) -> dict:
    """Build the paragraph-aligned comparison payload for selected docx files.

    Raises ``ValueError`` when fewer than two supported docx results are given.
    Non-docx results are ignored.
    """
    docs = [r for r in results if r.get("type") == "docx" and not r.get("unsupported")]
    if len(docs) < 2:
        raise ValueError("需要至少两份 Word（.docx）文档才能对比")
    n = len(docs)

    rec_by_file: dict[str, dict[str, dict]] = {}
    for rec in records:
        if rec.get("locatorType") not in ("comment", "red", "revision"):
            continue
        rec_by_file.setdefault(rec.get("file", ""), {})[rec.get("locator", "")] = rec

    ref = docs[0]
    ref_blocks = ref.get("blocks") or []
    ref_norm = [_norm(_para_text(b)) for b in ref_blocks]
    ref_rows = [{"cells": [_missing_cell() for _ in range(n)]} for _ in ref_blocks]
    ref_recs = rec_by_file.get(ref["file"], {})
    for i in range(len(ref_blocks)):
        ref_rows[i]["cells"][0] = _cell_for(ref, i, ref_recs)

    extras: dict[int, list[dict]] = {}

    for k in range(1, n):
        doc = docs[k]
        blocks = doc.get("blocks") or []
        other_norm = [_norm(_para_text(b)) for b in blocks]
        recmap = rec_by_file.get(doc["file"], {})
        sm = difflib.SequenceMatcher(None, ref_norm, other_norm, autojunk=False)

        def cell(j: int) -> dict:
            return _cell_for(doc, j, recmap)

        for tag, i1, i2, j1, j2 in sm.get_opcodes():
            if tag == "equal":
                for off in range(i2 - i1):
                    ref_rows[i1 + off]["cells"][k] = cell(j1 + off)
            elif tag == "replace":
                next_ref = i1
                for kind, ri, oj in _align_replace(ref_norm, other_norm, i1, i2, j1, j2):
                    if kind == "pair":
                        ref_rows[ri]["cells"][k] = cell(oj)
                        next_ref = ri + 1
                    elif kind == "del":
                        # this file has no counterpart for the reference paragraph
                        next_ref = ri + 1
                    else:  # ins: other file inserted a paragraph between reference rows
                        row = {"cells": [_missing_cell() for _ in range(n)]}
                        row["cells"][k] = cell(oj)
                        extras.setdefault(next_ref, []).append(row)
            elif tag == "insert":
                for j in range(j1, j2):
                    row = {"cells": [_missing_cell() for _ in range(n)]}
                    row["cells"][k] = cell(j)
                    extras.setdefault(i1, []).append(row)
            # "delete": paragraph exists only in the reference -> stays missing

    ordered: list[dict] = []
    for i, row in enumerate(ref_rows):
        ordered.extend(extras.get(i, []))
        ordered.append(row)
    ordered.extend(extras.get(len(ref_rows), []))

    out_rows: list[dict] = []
    for row in ordered:
        cells = row["cells"]
        present = [_norm(c["text"]) for c in cells if not c["missing"]]
        # "changed" compares texts of paragraphs that exist in both sides;
        # a missing counterpart (paragraph only in some file) is shown per-cell
        # and should not mark every row as different when a shorter file is compared.
        changed = len(set(present)) > 1
        annotation_count = sum(len(c["annotations"]) for c in cells)
        files_with = sum(1 for c in cells if c["annotations"])
        shared = files_with >= 2
        if not any(present) and annotation_count == 0:
            continue
        out_rows.append({
            "n": len(out_rows) + 1,
            "cells": cells,
            "changed": changed,
            "shared": shared,
            "annotationCount": annotation_count,
            "filesWithAnnotations": files_with,
        })

    files_out = []
    for doc in docs:
        recs = [r for r in records if r.get("file") == doc["file"]]
        authors: list[str] = []
        for r in recs:
            a = (r.get("author") or "").strip()
            if a and a not in authors:
                authors.append(a)
        files_out.append({
            "name": doc["file"],
            "paragraphs": len(doc.get("blocks") or []),
            "recordCount": len(recs),
            "markedCount": sum(1 for r in recs if r.get("marked")),
            "commentCount": sum(1 for r in recs if r.get("locatorType") == "comment"),
            "revisionCount": sum(1 for r in recs if r.get("locatorType") == "revision"),
            "authors": authors,
        })

    stats = {
        "totalRows": len(out_rows),
        "annotatedRows": sum(1 for r in out_rows if r["annotationCount"]),
        "sharedRows": sum(1 for r in out_rows if r["shared"]),
        "changedRows": sum(1 for r in out_rows if r["changed"]),
    }
    return {"files": files_out, "rows": out_rows, "stats": stats}
