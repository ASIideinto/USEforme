"""Text diff between two versions of the same Word (.docx) document.

Given an original and a revised copy of one document, this aligns their
paragraphs (reusing the content-based alignment strategy from :mod:`.compare`)
and, for each aligned paragraph whose text differs, produces a character-level
diff so the reader can see exactly what was added, removed or rewritten.

The result is rendered as a side-by-side / inline diff view by the front end.
"""
from __future__ import annotations

import difflib


def _para_text(block: dict) -> str:
    return "".join((r.get("text") or "") for r in (block.get("runs") or []))


def _norm(text: str) -> str:
    return " ".join(text.split())


def _char_diff(a: str, b: str) -> list[dict]:
    """Character-level diff of two strings -> list of segments.

    Each segment is ``{"op": "equal" | "insert" | "delete", "text": str}``.
    ``replace`` blocks are split into a delete followed by an insert.
    """
    if a == b:
        return [{"op": "equal", "text": a}] if a else []
    sm = difflib.SequenceMatcher(None, a, b, autojunk=False)
    segments: list[dict] = []
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            segments.append({"op": "equal", "text": a[i1:i2]})
        elif tag == "delete":
            segments.append({"op": "delete", "text": a[i1:i2]})
        elif tag == "insert":
            segments.append({"op": "insert", "text": b[j1:j2]})
        elif tag == "replace":
            if a[i1:i2]:
                segments.append({"op": "delete", "text": a[i1:i2]})
            if b[j1:j2]:
                segments.append({"op": "insert", "text": b[j1:j2]})
    return segments


def _aligned_paragraphs(orig_blocks: list[dict], rev_blocks: list[dict]) -> list[dict]:
    """Align paragraphs of the two versions content-first.

    Returns a list of rows; each row is one of:
    ``{"kind": "pair", "orig": block|None, "rev": block|None}``
    ``{"kind": "orig-only", "orig": block}`` (paragraph removed)
    ``{"kind": "rev-only", "rev": block}`` (paragraph added)
    """
    orig_norm = [_norm(_para_text(b)) for b in orig_blocks]
    rev_norm = [_norm(_para_text(b)) for b in rev_blocks]
    sm = difflib.SequenceMatcher(None, orig_norm, rev_norm, autojunk=False)
    rows: list[dict] = []
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            for off in range(i2 - i1):
                rows.append({"kind": "pair", "orig": orig_blocks[i1 + off], "rev": rev_blocks[j1 + off]})
        elif tag == "replace":
            rows.extend(_pair_replace(orig_norm, rev_norm, i1, i2, j1, j2, orig_blocks, rev_blocks))
        elif tag == "delete":
            for i in range(i1, i2):
                rows.append({"kind": "orig-only", "orig": orig_blocks[i]})
        elif tag == "insert":
            for j in range(j1, j2):
                rows.append({"kind": "rev-only", "rev": rev_blocks[j]})
    return rows


def _pair_replace(orig_norm, rev_norm, i1, i2, j1, j2, orig_blocks, rev_blocks):
    """Greedy similarity pairing inside a ``replace`` block.

    Paragraphs that are similar enough (>= 0.5) are treated as rewrites of the
    same paragraph (``pair``); the rest become independent ``orig-only``
    (removed) and ``rev-only`` (added) rows.
    """
    n, m = i2 - i1, j2 - j1
    rows: list[dict] = []
    used_j: set[int] = set()
    for a in range(n):
        best_j = -1
        best_s = 0.0
        for b in range(m):
            if b in used_j:
                continue
            s = difflib.SequenceMatcher(None, orig_norm[i1 + a], rev_norm[j1 + b], autojunk=False).ratio()
            if s > best_s:
                best_s = s
                best_j = b
        if best_j >= 0 and best_s >= 0.5:
            used_j.add(best_j)
            rows.append({"kind": "pair", "orig": orig_blocks[i1 + a], "rev": rev_blocks[j1 + best_j]})
        else:
            rows.append({"kind": "orig-only", "orig": orig_blocks[i1 + a]})
    for b in range(m):
        if b not in used_j:
            rows.append({"kind": "rev-only", "rev": rev_blocks[j1 + b]})
    return rows


def build_diff(results: list[dict]) -> dict:
    """Build a two-version text diff for exactly two docx files.

    The first docx is treated as the original, the second as the revision.
    Raises ``ValueError`` when fewer than two docx results are given.
    """
    docs = [r for r in results if r.get("type") == "docx" and not r.get("unsupported")]
    if len(docs) < 2:
        raise ValueError("文本对比需要两份 Word（.docx）文档：第一份为原稿，第二份为修订稿")
    orig, rev = docs[0], docs[1]
    orig_blocks = orig.get("blocks") or []
    rev_blocks = rev.get("blocks") or []

    rows: list[dict] = []
    for row in _aligned_paragraphs(orig_blocks, rev_blocks):
        kind = row["kind"]
        if kind == "orig-only":
            text = _para_text(row["orig"])
            if not text.strip():
                continue
            rows.append({
                "kind": "removed",
                "orig": text,
                "rev": "",
                "segments": [{"op": "delete", "text": text}],
            })
        elif kind == "rev-only":
            text = _para_text(row["rev"])
            if not text.strip():
                continue
            rows.append({
                "kind": "added",
                "orig": "",
                "rev": text,
                "segments": [{"op": "insert", "text": text}],
            })
        else:  # pair
            otext = _para_text(row["orig"])
            rtext = _para_text(row["rev"])
            if otext == rtext:
                if not otext.strip():
                    continue
                rows.append({
                    "kind": "same",
                    "orig": otext,
                    "rev": rtext,
                    "segments": [{"op": "equal", "text": otext}],
                })
            else:
                segments = _char_diff(otext, rtext)
                rows.append({
                    "kind": "changed",
                    "orig": otext,
                    "rev": rtext,
                    "segments": segments,
                })

    stats = {
        "totalRows": len(rows),
        "sameRows": sum(1 for r in rows if r["kind"] == "same"),
        "changedRows": sum(1 for r in rows if r["kind"] == "changed"),
        "addedRows": sum(1 for r in rows if r["kind"] == "added"),
        "removedRows": sum(1 for r in rows if r["kind"] == "removed"),
        "insertChars": sum(len(s["text"]) for r in rows for s in r["segments"] if s["op"] == "insert"),
        "deleteChars": sum(len(s["text"]) for r in rows for s in r["segments"] if s["op"] == "delete"),
    }
    return {
        "original": orig["file"],
        "revision": rev["file"],
        "rows": rows,
        "stats": stats,
    }
