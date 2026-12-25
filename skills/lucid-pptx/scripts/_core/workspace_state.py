# -*- coding: utf-8 -*-
"""Unified workspace status computation with 6-state artifact integrity & dependency summary."""

from __future__ import annotations

import json
import pathlib
from typing import Any

from .decision_ledger import get_locks_for_slide
from .dependency_graph import build_dependency_summary
from .io_utils import (
    compute_page_input_hash,
    derive_task_profile,
    file_sha256,
    load_manifest,
    read_json,
    resolve_slide_registry,
    write_json,
)
from .revision_engine import get_active_revision_chain


def compute_workspace_status(ws: pathlib.Path) -> dict[str, Any]:
    meta_path = ws / "deck_meta.json"
    if not meta_path.is_file():
        return {"workspace": str(ws), "state": "UNINITIALIZED", "next_action": "init_workspace"}
    meta = read_json(meta_path)
    manifest = load_manifest(ws)
    reg = resolve_slide_registry(ws, meta, manifest)
    has_theme = (ws / "theme.json").is_file()
    has_outline = (ws / "01_outline.md").is_file()
    has_storyboard = (ws / "02_storyboard.md").is_file()
    task_type = meta.get("task_type", "create")
    exec_mode = meta.get("execution_mode", "guided")
    profile = meta.get("task_profile") or derive_task_profile(
        task_type=task_type,
        style=meta.get("style", "editorial"),
        execution_mode=exec_mode,
        has_template=bool(meta.get("template_path")),
        has_source_pptx=bool(meta.get("source_pptx")),
    )[0]
    constraints = meta.get("constraints") or {}
    operation = profile.get("operation", "create")
    scope = profile.get("scope", "full_deck")
    revision_requested = sorted({int(p) for p in meta.get("revision_requested", [])})
    assembled_outputs = sorted(str(p.name) for p in ws.glob("*.pptx"))

    decisions = meta.get("decisions", [])
    active_decisions = [d for d in decisions if d.get("status") in ("active", "locked")]
    locked_slide_ids_set: set[str] = set()
    locked_pages_set: set[int] = set()
    for e in reg:
        if get_locks_for_slide(meta, slide_id=e["slide_id"], page=e["page"], script_rel=e.get("script", "")):
            locked_slide_ids_set.add(e["slide_id"])
            locked_pages_set.add(int(e["page"]))
    locked_pages = sorted(locked_pages_set)
    locked_slide_ids = sorted(locked_slide_ids_set)

    completed: list[int] = []
    completed_sids: list[str] = []
    dirty: list[int] = []
    failed: list[int] = []
    pending: list[int] = []
    missing_pages: list[int] = []
    conflicted_locked_pages: list[int] = []
    conflicted_locked_sids: list[str] = []
    artifact_status = "pending"
    superseded_revisions = sum(1 for r in meta.get("revisions", []) if r.get("status") == "superseded")

    if operation == "revise":
        revisions = meta.get("revisions", [])
        head_id = meta.get("head_revision_id")
        chain = get_active_revision_chain(revisions, head_id)
        if chain:
            head_rev = chain[-1]
            head_file = pathlib.Path(str(head_rev.get("output", "")))
            if not head_file.is_file():
                artifact_status = "missing"
                missing_pages = sorted({int(r["page"]) for r in chain if r.get("page")})
            elif head_rev.get("output_sha256") and file_sha256(head_file) != head_rev["output_sha256"]:
                artifact_status = "externally_modified"
            else:
                artifact_status = "completed"

            # 仅统计当前有效继承链上的页面修订结果（被分支淘汰的 superseded 不计入已完成！）
            chain_sid_status: dict[str, dict[str, Any]] = {}
            for rv in chain:
                rsid = str(rv.get("slide_id", "") or "").strip()
                if rsid:
                    chain_sid_status[rsid] = rv
            for e in reg:
                p, sid = int(e["page"]), e["slide_id"]
                if p in revision_requested:
                    dirty.append(p)
                    continue
                rv = chain_sid_status.get(sid)
                if rv is not None:
                    if rv.get("status") == "completed" and artifact_status == "completed":
                        completed.append(p)
                        completed_sids.append(sid)
                    elif rv.get("status") == "failed":
                        failed.append(p)
        else:
            # 兼容没有 head_revision_id 的早期 revise_page_XX_gate.json
            for e in reg:
                p, sid = int(e["page"]), e["slide_id"]
                if p in revision_requested:
                    dirty.append(p)
                    continue
                rev_f = ws / "build" / f"revise_page_{p:02d}_gate.json"
                if rev_f.is_file():
                    try:
                        gd = read_json(rev_f)
                        if gd.get("status") == "PASS" and gd.get("render_status") != "RENDER_FAILED":
                            completed.append(p)
                            completed_sids.append(sid)
                            artifact_status = "completed"
                        else:
                            failed.append(p)
                            artifact_status = "failed"
                    except json.JSONDecodeError:
                        failed.append(p)
                        artifact_status = "failed"
    else:
        slide_builds = meta.get("slide_builds", {})
        for e in reg:
            p = int(e["page"])
            sid = e["slide_id"]
            scr_rel = e.get("script", "") or f"slides/slide_{p:02d}.py"
            sp = (ws / scr_rel).resolve()
            gate_f = ws / "build" / f"page_{p:02d}_gate.json"
            locks = get_locks_for_slide(meta, slide_id=sid, page=p, script_rel=scr_rel)
            cur_hash = compute_page_input_hash(ws, sp)

            if locks:
                lock_base = next((str(lk.get("locked_input_sha256", "") or "") for lk in locks if lk.get("locked_input_sha256")), "")
                if not lock_base:
                    lock_base = str((slide_builds.get(sid) or {}).get("input_sha256", "") or "")
                if not lock_base and gate_f.is_file():
                    try:
                        lock_base = str(read_json(gate_f).get("input_sha256", "") or "")
                    except json.JSONDecodeError:
                        lock_base = ""
                if lock_base and cur_hash != lock_base:
                    conflicted_locked_pages.append(p)
                    conflicted_locked_sids.append(sid)
                    dirty.append(p)
                    continue

            if p in revision_requested:
                dirty.append(p)
                continue

            sb = slide_builds.get(sid)
            if isinstance(sb, dict) and sb.get("input_sha256"):
                if sb.get("status") != "PASS" or sb.get("render_status") == "RENDER_FAILED":
                    failed.append(p)
                    continue
                if (not sp.is_file()) or (sb.get("input_sha256") != cur_hash):
                    dirty.append(p)
                    continue
                completed.append(p)
                completed_sids.append(sid)
                continue

            if not gate_f.is_file():
                pending.append(p)
                continue
            try:
                gdata = read_json(gate_f)
            except json.JSONDecodeError:
                failed.append(p)
                continue
            if gdata.get("status") != "PASS" or gdata.get("render_status") == "RENDER_FAILED":
                failed.append(p)
                continue
            recorded_hash = gdata.get("input_sha256", "")
            if (not sp.is_file()) or (recorded_hash and recorded_hash != cur_hash) or (not recorded_hash):
                dirty.append(p)
                continue
            completed.append(p)
            completed_sids.append(sid)

    outline_modified_after_approval = False
    approved_outline_hash = str(meta.get("approved_outline_sha256", "") or "")
    if has_outline and approved_outline_hash and file_sha256(ws / "01_outline.md") != approved_outline_hash:
        if exec_mode != "autonomous" and not constraints.get("preserve_outline", False):
            outline_modified_after_approval = True

    storyboard_exists = bool(manifest and manifest.get("slides"))
    approved_outline = has_outline and (not outline_modified_after_approval) and (
        bool(meta.get("approved_outline", False))
        or bool(constraints.get("preserve_outline", False))
        or bool(manifest and manifest.get("storyboard_confirmed", False))
        or exec_mode == "autonomous"
    )
    approved_storyboard = bool(
        manifest
        and manifest.get("storyboard_confirmed", False)
        and all(bool(s.get("confirmed", False)) for s in manifest.get("slides", []))
    )
    outline_unconfirmed = outline_modified_after_approval or (
        exec_mode == "guided" and has_outline and not storyboard_exists and not approved_outline
    )
    storyboard_unconfirmed = (exec_mode != "autonomous" and storyboard_exists and not approved_storyboard)

    last_asm = meta.get("last_assembly")
    if isinstance(last_asm, dict):
        asm_out = pathlib.Path(str(last_asm.get("output_pptx", "")))
        if not last_asm.get("gate_ok", False):
            assembly_status = "failed"
            artifact_status = "failed"
        elif not asm_out.is_file():
            assembly_status = "missing"
            artifact_status = "missing"
        elif last_asm.get("output_sha256") and file_sha256(asm_out) != last_asm["output_sha256"]:
            assembly_status = "externally_modified"
            artifact_status = "externally_modified"
        elif dirty or pending or failed:
            assembly_status = "outdated"
            artifact_status = "pending"
        else:
            cur_man_hash = file_sha256(ws / "manifest.json")
            hashes_match = True
            saved_sid_hashes = last_asm.get("slide_id_hashes", {})
            saved_hashes = last_asm.get("page_hashes", {})
            for e in reg:
                p, sid = int(e["page"]), e["slide_id"]
                sp = (ws / (e.get("script") or f"slides/slide_{p:02d}.py")).resolve()
                cur_h = compute_page_input_hash(ws, sp)
                expected_h = saved_sid_hashes.get(sid) if sid in saved_sid_hashes else saved_hashes.get(str(p))
                if expected_h != cur_h:
                    hashes_match = False
                    break
            assembly_status = "outdated" if (cur_man_hash != last_asm.get("manifest_sha256", "") or not hashes_match) else "up_to_date"
            artifact_status = "completed" if assembly_status == "up_to_date" else "pending"
        raw_rs = str(last_asm.get("render_status", "NOT_REQUESTED"))
        render_status = {"RENDER_FAILED": "failed", "RENDER_OK": "ok", "SKIPPED_NO_RENDERER": "skipped_no_renderer", "NOT_REQUESTED": "not_requested"}.get(raw_rs, raw_rs.lower())
    elif operation == "revise" and meta.get("revisions"):
        if artifact_status == "missing":
            assembly_status = "missing"
        elif artifact_status == "externally_modified":
            assembly_status = "externally_modified"
        else:
            assembly_status = "up_to_date" if (completed and not dirty and not failed) else "outdated"
        last_rs = str((meta.get("last_revision") or {}).get("render_status", "NOT_REQUESTED"))
        render_status = {"RENDER_FAILED": "failed", "RENDER_OK": "ok", "SKIPPED_NO_RENDERER": "skipped_no_renderer", "NOT_REQUESTED": "not_requested"}.get(last_rs, last_rs.lower())
    elif assembled_outputs:
        assembly_status = "outdated" if (dirty or pending or failed) else "up_to_date"
        render_status = "not_run"
    else:
        assembly_status = "not_assembled"
        render_status = "not_run"

    last_successful_stage = "initialized"
    if has_theme:
        last_successful_stage = "theme_locked"
    if has_outline and not outline_modified_after_approval:
        last_successful_stage = "outline"
    if has_storyboard or storyboard_exists:
        last_successful_stage = "storyboard"
    if completed and not pending and not dirty and not failed and artifact_status == "completed":
        last_successful_stage = "revised" if operation == "revise" else "production"
    if assembly_status == "up_to_date" and operation != "revise":
        last_successful_stage = "assembled"

    blocking_reason: str | None = None
    pending_approval = False

    if operation == "plan" or task_type == "plan" or scope == "outline_only":
        if not has_outline:
            stage, nxt = "outline", "draft_outline"
        else:
            stage, nxt = "plan_review", "await_user_review"
            pending_approval = True
            blocking_reason = "AWAITING_USER_PLAN_REVIEW"
    elif not has_theme or meta.get("state") == "PENDING_COLOR_SELECTION":
        stage, nxt = "brief_and_theme", "set_color"
        blocking_reason = "PENDING_COLOR_SELECTION"
        pending_approval = (exec_mode != "autonomous")
    elif conflicted_locked_pages:
        stage, nxt = "blocked", "resolve_locked_slide_conflict"
        blocking_reason = "LOCKED_SLIDE_CHANGED"
    elif artifact_status == "externally_modified":
        stage, nxt = "blocked", "inspect_external_edits_with_diff"
        blocking_reason = "OUTPUT_EXTERNALLY_MODIFIED"
    elif operation == "revise":
        if artifact_status == "missing":
            stage, nxt = "artifact_missing", "rebuild_or_restore_missing_output"
            blocking_reason = "OUTPUT_ARTIFACT_MISSING"
        elif failed or dirty:
            tgt = (failed + dirty)[0]
            stage, nxt = "revision", f"revise_page_{tgt:02d}"
            if failed:
                blocking_reason = "PAGE_REVISION_FAILED"
        elif completed:
            last_rev_render = str((meta.get("last_revision") or {}).get("render_status", ""))
            if last_rev_render == "RENDER_FAILED":
                stage, nxt = "render_failed", "fix_or_disclose_render_failure"
                blocking_reason = "RENDER_FAILED"
                render_status = "failed"
            else:
                stage, nxt = "revised", "deliver_or_revise_more"
        else:
            stage, nxt = "revision", "revise_target_page"
    elif not has_outline and not storyboard_exists:
        stage, nxt = "outline", "draft_outline"
    elif outline_modified_after_approval:
        stage, nxt = "outline_review", "confirm_outline"
        pending_approval = True
        blocking_reason = "OUTLINE_MODIFIED_AWAITING_REAPPROVAL"
    elif outline_unconfirmed:
        stage, nxt = "outline_review", "confirm_outline"
        pending_approval = True
        blocking_reason = "AWAITING_OUTLINE_APPROVAL"
    elif not storyboard_exists and not completed and not pending and not dirty and not failed:
        stage, nxt = "storyboard", "draft_storyboard_and_plan_manifest"
    elif storyboard_unconfirmed:
        stage, nxt = "storyboard_review", "confirm_storyboard"
        pending_approval = True
        blocking_reason = "AWAITING_STORYBOARD_APPROVAL"
    elif failed:
        stage, nxt = "production", f"fix_and_rebuild_page_{failed[0]:02d}"
        blocking_reason = "PAGE_BUILD_FAILED"
    elif dirty:
        stage, nxt = "revision", f"rebuild_page_{dirty[0]:02d}"
    elif pending:
        stage, nxt = "production", f"build_page_{pending[0]:02d}"
    elif assembly_status in ("not_assembled", "outdated", "missing"):
        stage, nxt = "ready_to_assemble", "assemble_deck"
    elif assembly_status == "failed":
        stage, nxt = "assembly_failed", "fix_assembly_gate_errors"
        blocking_reason = "ASSEMBLY_GATE_FAILED"
    elif render_status == "failed":
        stage, nxt = "render_failed", "fix_or_disclose_render_failure"
        blocking_reason = "RENDER_FAILED"
    elif render_status == "skipped_no_renderer":
        stage, nxt = "assembled", "deliver_with_no_renderer_disclosure"
    else:
        stage, nxt = "assembled", "deliver_or_revise"

    dep_summary = build_dependency_summary(
        ws, meta, manifest, reg,
        dirty_pages=dirty,
        failed_pages=failed,
        outline_modified=outline_modified_after_approval,
        assembly_status=assembly_status,
        artifact_status=artifact_status,
        approved_outline=approved_outline,
        approved_storyboard=approved_storyboard,
        locked_slide_ids=locked_slide_ids,
    )

    return {
        "workspace": str(ws),
        "task_type": task_type,
        "task_profile": profile,
        "constraints": constraints,
        "execution_mode": exec_mode,
        "style": meta.get("style", "editorial"),
        "color_state": meta.get("state", "READY" if has_theme else "PENDING_COLOR_SELECTION"),
        "source_pptx": meta.get("source_pptx"),
        "head_revision_id": meta.get("head_revision_id"),
        "head_pptx": meta.get("head_pptx") or meta.get("latest_revised_pptx"),
        "latest_revised_pptx": meta.get("latest_revised_pptx"),
        "template_path": meta.get("template_path"),
        "current_stage": stage,
        "last_successful_stage": last_successful_stage,
        "artifact_status": artifact_status,
        "blocking_reason": blocking_reason,
        "pending_approval": pending_approval,
        "approved_outline": approved_outline,
        "outline_modified_after_approval": outline_modified_after_approval,
        "approved_storyboard": approved_storyboard,
        "slide_registry": reg,
        "completed_pages": completed,
        "completed_slide_ids": completed_sids,
        "dirty_pages": dirty,
        "failed_pages": failed,
        "pending_pages": pending,
        "missing_pages": missing_pages,
        "conflicted_locked_pages": sorted(conflicted_locked_pages),
        "conflicted_locked_slide_ids": conflicted_locked_sids,
        "revision_requested": revision_requested,
        "revision_count": len(meta.get("revisions", [])),
        "superseded_revision_count": superseded_revisions,
        "assembly_status": assembly_status,
        "render_status": render_status,
        "assembled_outputs": assembled_outputs,
        "active_decisions": active_decisions,
        "locked_pages": locked_pages,
        "locked_slide_ids": locked_slide_ids,
        "dependency_graph": dep_summary,
        "next_action": nxt,
    }


def save_progress(ws: pathlib.Path) -> dict[str, Any]:
    snap = compute_workspace_status(ws)
    mp = ws / "deck_meta.json"
    if mp.is_file():
        meta = read_json(mp)
        meta["progress"] = {
            "current_stage": snap["current_stage"],
            "last_successful_stage": snap["last_successful_stage"],
            "artifact_status": snap["artifact_status"],
            "blocking_reason": snap["blocking_reason"],
            "pending_approval": snap["pending_approval"],
            "approved_outline": snap["approved_outline"],
            "approved_storyboard": snap["approved_storyboard"],
            "completed_pages": snap["completed_pages"],
            "dirty_pages": snap["dirty_pages"],
            "failed_pages": snap["failed_pages"],
            "pending_pages": snap["pending_pages"],
            "missing_pages": snap["missing_pages"],
            "conflicted_locked_pages": snap["conflicted_locked_pages"],
            "revision_requested": snap["revision_requested"],
            "assembly_status": snap["assembly_status"],
            "render_status": snap["render_status"],
            "next_action": snap["next_action"],
        }
        meta["dependency_graph"] = snap["dependency_graph"]
        write_json(mp, meta)
    return snap
