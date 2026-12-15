"""Comment resolution audit: suggest a handling status for each review comment.

Following the conservative philosophy of projects like ReviewTrace, we never
claim a comment is definitively *resolved* — instead we emit a **suggestion**
plus the **evidence** that led to it. A human confirms the final status.

Three evidence levels (strongest first):

1. ``anchor-revision`` — the comment's anchor paragraph itself contains tracked
   insertions/deletions. This strongly suggests the author edited *exactly* the
   text the comment pointed at. Suggested status: ``需复核`` (review it — the edit
   may or may not address the comment's request).
2. ``document-revision`` — the same file has tracked changes somewhere else, but
   not in the anchor paragraph. The document was revised, but we cannot tell
   whether this specific comment was addressed. Suggested status: ``待处理``.
3. ``no-revision`` — no tracked changes anywhere in the file. Suggested status:
   ``待处理``.

The suggestion is exposed as ``suggestedStatus`` and ``auditEvidence`` so the
workbench can render a hint badge with a one-click "adopt" action. It never
overrides the reviewer's manually chosen status.
"""
from __future__ import annotations

SUGGESTED_STATUSES = ("待处理", "需复核")

# Evidence -> (suggested status, human-readable reason)
_EVIDENCE_INFO = {
    "anchor-revision": ("需复核", "批注锚点段落内存在修订，可能已按批注修改，请人工确认"),
    "document-revision": ("待处理", "该文档其他位置有修订，但不确定是否针对本条批注"),
    "no-revision": ("待处理", "该文档未发现修订记录"),
}


def audit_comments(records: list[dict]) -> dict[str, dict]:
    """Compute a resolution suggestion for every comment record.

    Returns a dict mapping record ``key`` -> ``{"suggestedStatus": str,
    "evidence": str, "reason": str}``. Records without comments are ignored.
    """
    # Precompute, per file, whether any tracked revision exists at all.
    file_has_revision: dict[str, bool] = {}
    for r in records:
        if r.get("locatorType") == "revision":
            file_has_revision[r.get("file", "")] = True

    out: dict[str, dict] = {}
    for r in records:
        if r.get("locatorType") != "comment":
            continue
        key = r.get("key", "")
        anchor_rev = r.get("anchorRevTypes") or []
        fname = r.get("file", "")
        if anchor_rev:
            evidence = "anchor-revision"
        elif file_has_revision.get(fname):
            evidence = "document-revision"
        else:
            evidence = "no-revision"
        status, reason = _EVIDENCE_INFO[evidence]
        out[key] = {
            "suggestedStatus": status,
            "evidence": evidence,
            "reason": reason,
            "anchorRevTypes": sorted(anchor_rev),
        }
    return out
