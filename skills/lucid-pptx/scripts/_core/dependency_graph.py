# -*- coding: utf-8 -*-
"""Lightweight cross-stage dependency summary derived from existing JSON metadata (lucid-pptx v3.8)."""

from __future__ import annotations

import pathlib
from typing import Any

from .io_utils import collect_script_asset_deps, file_sha256


def build_dependency_summary(
    ws: pathlib.Path,
    meta: dict[str, Any],
    manifest: dict[str, Any] | None,
    reg: list[dict[str, Any]],
    *,
    dirty_pages: list[int],
    failed_pages: list[int],
    outline_modified: bool,
    assembly_status: str,
    artifact_status: str,
    approved_outline: bool,
    approved_storyboard: bool,
    locked_slide_ids: list[str],
) -> dict[str, Any]:
    """输出简洁的跨阶段依赖节点、失效目标与仍有效的审批/锁定列表。"""
    shared_assets: dict[str, str] = {}
    script_nodes: dict[str, dict[str, Any]] = {}
    for e in reg:
        sid = e["slide_id"]
        scr = e.get("script", "")
        sp = (ws / scr).resolve() if scr else None
        deps = collect_script_asset_deps(ws, sp)
        dep_rels = []
        for ap in deps:
            try:
                rl = str(ap.relative_to(ws)).replace("\\", "/")
            except ValueError:
                rl = str(ap)
            dep_rels.append(rl)
            shared_assets[rl] = file_sha256(ap)[:16]
        script_nodes[sid] = {
            "page": int(e["page"]),
            "script": scr,
            "script_sha256": file_sha256(sp)[:16] if sp and sp.is_file() else "",
            "assets": dep_rels,
        }

    invalidated: list[str] = []
    if outline_modified:
        invalidated.append("approval:outline")
    for p in sorted(set(dirty_pages) | set(failed_pages)):
        ent = next((x for x in reg if int(x["page"]) == int(p)), None)
        if ent:
            invalidated.append(f"slide:{ent['slide_id']}")
    if assembly_status in ("outdated", "missing", "externally_modified", "failed"):
        invalidated.append(f"assembly:{assembly_status}")
    if artifact_status in ("missing", "externally_modified"):
        invalidated.append(f"artifact:{artifact_status}")

    preserved: list[str] = []
    if approved_outline and not outline_modified:
        preserved.append("approval:outline")
    if approved_storyboard:
        preserved.append("approval:storyboard")
    for sid in locked_slide_ids:
        preserved.append(f"lock:{sid}")

    return {
        "nodes": {
            "outline_sha256": file_sha256(ws / "01_outline.md")[:16],
            "manifest_sha256": file_sha256(ws / "manifest.json")[:16] if manifest else "",
            "theme_sha256": file_sha256(ws / "theme.json")[:16],
            "facts_sha256": file_sha256(ws / "facts.json")[:16],
            "shared_assets": shared_assets,
            "slides": script_nodes,
            "head_revision_id": meta.get("head_revision_id"),
        },
        "invalidated_targets": invalidated,
        "preserved_approvals": preserved,
    }
