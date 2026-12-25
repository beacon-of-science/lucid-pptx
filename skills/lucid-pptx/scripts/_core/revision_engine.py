# -*- coding: utf-8 -*-
"""Revision DAG lineage, source-version conflict guard, and external-edit detection (lucid-pptx v3.8)."""

from __future__ import annotations

import pathlib
from typing import Any

from .errors import make_error
from .io_utils import file_sha256


def get_active_revision_chain(revisions: list[dict[str, Any]], head_rev_id: str | None) -> list[dict[str, Any]]:
    """从 head_revision_id 沿 parent_revision_id 回溯，返回当前生效分支（按时间正序）。"""
    if not head_rev_id or not revisions:
        return []
    by_id = {str(r.get("revision_id")): r for r in revisions if r.get("revision_id")}
    chain: list[dict[str, Any]] = []
    seen: set[str] = set()
    cur_id: str | None = str(head_rev_id)
    while cur_id and cur_id not in seen and cur_id in by_id:
        seen.add(cur_id)
        node = by_id[cur_id]
        chain.append(node)
        parent = node.get("parent_revision_id")
        cur_id = str(parent) if parent else None
    chain.reverse()
    return chain


def resolve_revision_source(
    meta: dict[str, Any],
    explicit_source_raw: str,
    *,
    allow_branch_from_old: bool,
    accept_external_edits: bool,
) -> tuple[pathlib.Path | None, str | None, dict[str, Any] | None, dict[str, Any] | None]:
    """
    校验版本继承链与外部修改冲突。
    返回 (src_path, parent_rev_id, external_edit_record, error_dict)。
    """
    head_id = meta.get("head_revision_id")
    head_pptx_raw = meta.get("head_pptx") or meta.get("latest_revised_pptx")
    head_sha = str(meta.get("head_sha256") or "")
    ext_record: dict[str, Any] | None = None

    # 1) 若存在 head 产物且磁盘文件被外部程序改动（如用户手改 PowerPoint），先拦住防静默覆盖
    if head_id and head_pptx_raw:
        head_p = pathlib.Path(str(head_pptx_raw)).resolve()
        if head_p.is_file() and head_sha:
            cur_head_sha = file_sha256(head_p)
            if cur_head_sha != head_sha:
                if not accept_external_edits:
                    return None, None, None, make_error(
                        "OUTPUT_EXTERNALLY_MODIFIED",
                        "The latest revised presentation was modified outside Lucid PPTX (e.g., manually in PowerPoint). Run 'deck_cli.py diff' to inspect user edits, or pass --accept-external-edits to build on top of it.",
                        head_revision_id=head_id,
                        head_pptx=str(head_p),
                        recorded_sha256=head_sha,
                        current_sha256=cur_head_sha,
                    )
                ext_record = {
                    "revision_id": f"EXT{len(meta.get('revisions', [])) + 1:03d}",
                    "parent_revision_id": head_id,
                    "slide_id": None,
                    "page": None,
                    "operation": "external_edit",
                    "status": "completed",
                    "source": str(head_p),
                    "source_sha256": head_sha,
                    "output": str(head_p),
                    "output_sha256": cur_head_sha,
                    "verified": True,
                }
                head_id = ext_record["revision_id"]
                head_sha = cur_head_sha

    # 2) 未显式传 --source-pptx：自动接续 head（若 head 已丢失则显式报错，绝不悄悄回退旧稿！）
    if not explicit_source_raw:
        if head_id and head_pptx_raw:
            hp = pathlib.Path(str(head_pptx_raw)).resolve()
            if not hp.is_file():
                return None, None, None, make_error(
                    "OUTPUT_ARTIFACT_MISSING",
                    f"Latest revision artifact is missing: {hp}. Restore it or pass --source-pptx with --allow-branch-from-old.",
                    head_revision_id=head_id,
                    missing_pptx=str(hp),
                )
            return hp, head_id, ext_record, None
        base_raw = meta.get("source_pptx")
        if not base_raw:
            return None, None, None, make_error(
                "SOURCE_PPTX_REQUIRED",
                "Provide --source-pptx or init workspace with --source-pptx.",
            )
        bp = pathlib.Path(str(base_raw)).resolve()
        if not bp.is_file():
            return None, None, None, make_error("SOURCE_PPTX_REQUIRED", f"Source presentation not found: {bp}")
        return bp, None, None, None

    # 3) 显式传了 --source-pptx：校验其字节哈希是否等于当前 head
    given_p = pathlib.Path(explicit_source_raw).resolve()
    if not given_p.is_file():
        return None, None, None, make_error("SOURCE_PPTX_REQUIRED", f"Source presentation not found: {given_p}")
    given_sha = file_sha256(given_p)

    if head_id and head_sha and given_sha != head_sha:
        if not allow_branch_from_old:
            return None, None, None, make_error(
                "SOURCE_VERSION_CONFLICT",
                "Explicit --source-pptx differs from the latest revision head; continuing would discard prior edits. Omit --source-pptx to chain on top of head, or pass --allow-branch-from-old to intentionally start a new branch.",
                head_revision_id=head_id,
                expected_source_pptx=str(head_pptx_raw),
                expected_source_sha256=head_sha,
                provided_source_pptx=str(given_p),
                provided_source_sha256=given_sha,
            )
        # 显式分支：匹配历史输出哈希决定 parent_revision_id
        matched_parent: str | None = None
        for r in reversed(meta.get("revisions", [])):
            if r.get("output_sha256") == given_sha:
                matched_parent = str(r.get("revision_id"))
                break
        return given_p, matched_parent, None, None

    return given_p, head_id, ext_record, None


def mark_superseded_off_branch(revisions: list[dict[str, Any]], new_head_rev_id: str) -> None:
    """将不在新分支祖先链上的历史修订统一标记为 superseded。"""
    active_ids = {str(r.get("revision_id")) for r in get_active_revision_chain(revisions, new_head_rev_id)}
    for r in revisions:
        rid = str(r.get("revision_id", ""))
        if rid not in active_ids and r.get("status") == "completed":
            r["status"] = "superseded"
            r["superseded_by"] = new_head_rev_id
