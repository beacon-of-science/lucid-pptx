# -*- coding: utf-8 -*-
"""Centralized impact calculator, unified operation guard, and --dry-run preview (lucid-pptx v3.8)."""

from __future__ import annotations

import json
import pathlib
from typing import Any

from .decision_ledger import get_locks_for_slide
from .errors import make_error
from .io_utils import compute_page_input_hash, page_to_entry, read_json, resolve_slide_registry, scan_slide_scripts


def validate_keep_order(keep_order_raw: Any, total_pages: int) -> tuple[list[int] | None, dict[str, Any] | None]:
    """严格校验 restructure 的 keep_order：先拒绝空/非整数/重复索引/越界，避免未捕获异常。"""
    if not isinstance(keep_order_raw, list) or not keep_order_raw:
        return None, make_error(
            "KEEP_ORDER_REQUIRED",
            "restructure requires --patch-spec '{\"keep_order\": [1, 3, 2]}'.",
        )
    keep_order: list[int] = []
    for raw in keep_order_raw:
        if isinstance(raw, bool):
            return None, make_error("INVALID_SLIDE_INDEX", f"Boolean is not a valid slide index: {raw}", keep_order=keep_order_raw, total_pages=total_pages)
        try:
            keep_order.append(int(raw))
        except (TypeError, ValueError):
            return None, make_error("INVALID_SLIDE_INDEX", f"Non-integer slide index: {raw}", keep_order=keep_order_raw, total_pages=total_pages)

    seen: set[int] = set()
    dups: list[int] = []
    for p in keep_order:
        if p in seen and p not in dups:
            dups.append(p)
        seen.add(p)
    if dups:
        return None, make_error(
            "DUPLICATE_SLIDE_INDEX",
            f"Duplicate page index(es) in keep_order: {dups}. Each slide index may appear at most once.",
            duplicate_pages=dups,
            keep_order=keep_order,
            suggested_action="provide_unique_keep_order",
        )

    if any(p < 1 or p > total_pages for p in keep_order):
        return None, make_error(
            "INVALID_SLIDE_INDEX",
            f"keep_order indices must lie in 1..{total_pages}; got {keep_order}.",
            keep_order=keep_order,
            total_pages=total_pages,
        )
    return keep_order, None


def compute_operation_impact(
    reg: list[dict[str, Any]],
    *,
    operation: str,
    affected_slides: list[dict[str, Any]] | None = None,
    keep_order: list[int] | None = None,
    new_slides: list[dict[str, Any]] | None = None,
) -> dict[str, list[dict[str, Any]]]:
    """统一计算任何操作的 modified / deleted / moved / inserted 影响集合。"""
    impact: dict[str, list[dict[str, Any]]] = {"modified": [], "deleted": [], "moved": [], "inserted": []}
    if operation == "restructure" and keep_order is not None:
        keep_set = set(keep_order)
        for e in reg:
            pg = int(e["page"])
            if pg not in keep_set:
                impact["deleted"].append({"page": pg, "slide_id": e["slide_id"], "script": e.get("script", "")})
        for new_idx, old_p in enumerate(keep_order, start=1):
            if new_idx != old_p:
                ent = page_to_entry(reg, old_p) or {"slide_id": f"s{old_p:02d}", "script": ""}
                impact["moved"].append({"page": old_p, "from_page": old_p, "to_page": new_idx, "slide_id": ent["slide_id"]})
        return impact

    if operation == "plan" and new_slides is not None:
        old_by_sid = {e["slide_id"]: e for e in reg}
        old_by_scr = {str(e.get("script", "")).replace("\\", "/"): e for e in reg if e.get("script")}
        new_sids = set()
        new_scrs = set()
        for ns in new_slides:
            sid = str(ns["slide_id"])
            scr = str(ns.get("script", "")).replace("\\", "/")
            new_sids.add(sid)
            new_scrs.add(scr)
            old_ent = old_by_scr.get(scr) or old_by_sid.get(sid)
            if old_ent is None:
                impact["inserted"].append({"page": int(ns["page"]), "slide_id": sid, "script": scr})
            elif int(old_ent["page"]) != int(ns["page"]):
                impact["moved"].append({"page": int(old_ent["page"]), "from_page": int(old_ent["page"]), "to_page": int(ns["page"]), "slide_id": sid})
        for e in reg:
            scr = str(e.get("script", "")).replace("\\", "/")
            if e["slide_id"] not in new_sids and (not scr or scr not in new_scrs):
                impact["deleted"].append({"page": int(e["page"]), "slide_id": e["slide_id"], "script": scr})
        return impact

    for item in affected_slides or []:
        pg = int(item.get("page", 0))
        ent = page_to_entry(reg, pg) if pg > 0 else None
        sid = str(item.get("slide_id") or (ent["slide_id"] if ent else f"s{pg:02d}"))
        impact["modified"].append({
            "page": pg,
            "slide_id": sid,
            "script": str(item.get("script", "") or (ent.get("script", "") if ent else "")),
            "script_path": item.get("script_path"),
        })
    return impact


def validate_operation(
    ws: pathlib.Path,
    meta: dict[str, Any],
    manifest: dict[str, Any] | None,
    *,
    operation: str,
    affected_slides: list[dict[str, Any]] | None = None,
    unlock: bool = False,
    requested_changes: dict[str, Any] | None = None,
) -> dict[str, Any] | None:
    """集中式操作约束守卫：统一保护 PLAN 边界、禁重排、越界修改/删除、锁定页及锁变化。"""
    profile = meta.get("task_profile") or {}
    constraints = meta.get("constraints") or {}
    reg = resolve_slide_registry(ws, meta, manifest)
    changes = requested_changes or {}

    # 1) PLAN 禁编 .pptx
    if profile.get("operation") == "plan" and operation in ("build_page", "revise_page", "assemble", "restructure"):
        return make_error(
            "PLAN_OPERATION_FORBIDDEN",
            "Workspace operation is 'plan'; creating or modifying .pptx files is forbidden.",
            operation=operation,
        )

    keep_order = changes.get("keep_order")
    new_slides = changes.get("new_slides")
    impact = compute_operation_impact(
        reg,
        operation=operation,
        affected_slides=affected_slides,
        keep_order=keep_order if isinstance(keep_order, list) else None,
        new_slides=new_slides if isinstance(new_slides, list) else None,
    )

    # 2) 禁止重排约束（--no-restructure / --preserve-outline）
    if constraints.get("allow_restructure") is False:
        if operation == "restructure":
            return make_error(
                "CONSTRAINT_RESTRUCTURE_FORBIDDEN",
                "Reordering or dropping slides is forbidden by workspace constraints (--no-restructure / --preserve-outline).",
                operation=operation,
                affected_slides=[x["slide_id"] for x in (impact["deleted"] + impact["moved"])],
            )
        if operation == "plan" and manifest and manifest.get("slides"):
            old_slides = sorted(manifest["slides"], key=lambda x: int(x["page"]))
            ns_sorted = sorted(new_slides or [], key=lambda x: int(x["page"]))
            if len(ns_sorted) != len(old_slides) or [str(x["script"]).replace("\\", "/") for x in ns_sorted] != [str(x["script"]).replace("\\", "/") for x in old_slides]:
                return make_error(
                    "CONSTRAINT_RESTRUCTURE_FORBIDDEN",
                    "Changing slide count or order is forbidden by workspace constraints (--no-restructure / --preserve-outline).",
                    operation=operation,
                    old_order=[x["slide_id"] for x in old_slides],
                    new_order=[x["slide_id"] for x in ns_sorted],
                    affected_slides=[x["slide_id"] for x in (impact["deleted"] + impact["moved"] + impact["inserted"])],
                )

    # 3) 统一范围约束（allowed_pages / allowed_slide_ids）—— 涵盖 modified / deleted / moved
    allowed_sids = {str(x) for x in constraints.get("allowed_slide_ids", []) if str(x).strip()}
    allowed_pages = {int(x) for x in constraints.get("allowed_pages", [])}
    if allowed_sids or allowed_pages:
        def _in_scope(pg: int, sid: str) -> bool:
            return (sid in allowed_sids) if allowed_sids else (pg in allowed_pages)

        if operation in ("build_page", "revise_page"):
            for item in impact["modified"]:
                if not _in_scope(item["page"], item["slide_id"]):
                    return make_error(
                        "CONSTRAINT_OUT_OF_SCOPE",
                        f"Page {item['page']} (slide_id={item['slide_id']}) is outside the authorized edit scope.",
                        operation=operation,
                        requested_page=item["page"],
                        requested_slide_id=item["slide_id"],
                        allowed_pages=sorted(allowed_pages),
                        allowed_slide_ids=sorted(allowed_sids),
                        affected_slides=[item["slide_id"]],
                    )
        if operation in ("restructure", "plan"):
            oos_deleted = [x for x in impact["deleted"] if not _in_scope(x["page"], x["slide_id"]) or not constraints.get("allow_delete", False)]
            if oos_deleted:
                return make_error(
                    "CONSTRAINT_OUT_OF_SCOPE",
                    f"Deleting slide(s) {[x['page'] for x in oos_deleted]} is outside the authorized scope (--allowed-pages).",
                    operation=operation,
                    deleted_pages=[x["page"] for x in oos_deleted],
                    deleted_slide_ids=[x["slide_id"] for x in oos_deleted],
                    allowed_pages=sorted(allowed_pages),
                    allowed_slide_ids=sorted(allowed_sids),
                    affected_slides=[x["slide_id"] for x in oos_deleted],
                )
            oos_moved = [x for x in impact["moved"] if not _in_scope(x["page"], x["slide_id"])]
            if oos_moved:
                return make_error(
                    "CONSTRAINT_OUT_OF_SCOPE",
                    f"Moving slide(s) {[x['page'] for x in oos_moved]} violates restricted edit scope (--allowed-pages).",
                    operation=operation,
                    moved_pages=[x["page"] for x in oos_moved],
                    allowed_pages=sorted(allowed_pages),
                    allowed_slide_ids=sorted(allowed_sids),
                    affected_slides=[x["slide_id"] for x in oos_moved],
                )

    # 4) 锁定决策保护（覆盖 modified / deleted / assemble）
    if not unlock:
        slide_builds = meta.get("slide_builds", {})
        check_items = impact["deleted"] if operation == "restructure" else impact["modified"]
        for item in check_items:
            pg = int(item["page"])
            sid = str(item["slide_id"])
            sp_raw = item.get("script_path")
            sp_path = pathlib.Path(sp_raw) if sp_raw else None
            scr_rel = str(item.get("script", "") or "")
            if not scr_rel and sp_path is not None:
                try:
                    scr_rel = str(sp_path.relative_to(ws)).replace("\\", "/")
                except ValueError:
                    scr_rel = str(sp_path)
            locks = get_locks_for_slide(meta, slide_id=sid, page=pg, script_rel=scr_rel)
            if not locks:
                continue

            if operation in ("build_page", "revise_page", "restructure"):
                return make_error(
                    "DECISION_LOCKED_SLIDE",
                    f"Slide {pg} (slide_id={sid}) is locked by user decision; supersede the decision or pass --unlock if explicitly authorized.",
                    operation=operation,
                    page=pg,
                    slide_id=sid,
                    affected_slides=[sid],
                    locked_decisions=locks,
                )

            if operation == "assemble":
                cur_hash = compute_page_input_hash(ws, sp_path)
                for lk in locks:
                    base_hash = str(lk.get("locked_input_sha256", "") or "")
                    if not base_hash:
                        base_hash = str((slide_builds.get(sid) or {}).get("input_sha256", "") or "")
                    if not base_hash:
                        gate_f = ws / "build" / f"page_{pg:02d}_gate.json"
                        if gate_f.is_file():
                            try:
                                base_hash = str(read_json(gate_f).get("input_sha256", "") or "")
                            except json.JSONDecodeError:
                                base_hash = ""
                    if base_hash and cur_hash != base_hash:
                        return make_error(
                            "LOCKED_SLIDE_CHANGED",
                            f"Locked slide {pg} (slide_id={sid}) changed after locking; revert the script/assets, supersede the decision, or pass --unlock.",
                            operation=operation,
                            page=pg,
                            slide_id=sid,
                            affected_slides=[sid],
                            locked_decisions=locks,
                            locked_input_sha256=base_hash,
                            current_input_sha256=cur_hash,
                        )
    return None


def build_dry_run_report(
    ws: pathlib.Path,
    meta: dict[str, Any],
    manifest: dict[str, Any] | None,
    *,
    operation: str,
    affected_slides: list[dict[str, Any]] | None = None,
    keep_order: list[int] | None = None,
    new_slides: list[dict[str, Any]] | None = None,
    unlock: bool = False,
) -> dict[str, Any]:
    """构建零副作用的 --dry-run 操作影响预览报告。"""
    reg = resolve_slide_registry(ws, meta, manifest)
    impact = compute_operation_impact(
        reg,
        operation=operation,
        affected_slides=affected_slides,
        keep_order=keep_order,
        new_slides=new_slides,
    )
    req_changes = {}
    if keep_order is not None:
        req_changes["keep_order"] = keep_order
    if new_slides is not None:
        req_changes["new_slides"] = new_slides
    err = validate_operation(
        ws, meta, manifest,
        operation=operation,
        affected_slides=affected_slides,
        unlock=unlock,
        requested_changes=req_changes,
    )
    touched_sids = {x["slide_id"] for bucket in impact.values() for x in bucket}
    affected_decs = [
        d for d in meta.get("decisions", [])
        if d.get("status") in ("active", "locked") and (d.get("slide_id") in touched_sids or d.get("scope") == "all_slides")
    ]
    locked_conflicts = [d for d in affected_decs if d.get("status") == "locked"] if err and err.get("error_code") in ("DECISION_LOCKED_SLIDE", "LOCKED_SLIDE_CHANGED") else []
    requires_rebuild = sorted({x["to_page"] for x in impact["moved"]} | {x["page"] for x in impact["modified"] if x.get("page", 0) > 0})
    return {
        "status": "DRY_RUN_OK" if err is None else "DRY_RUN_BLOCKED",
        "dry_run": True,
        "would_succeed": err is None,
        "operation": operation,
        "modified_pages": sorted({x["page"] for x in impact["modified"] if x.get("page", 0) > 0}),
        "deleted_pages": sorted({x["page"] for x in impact["deleted"]}),
        "deleted_slide_ids": [x["slide_id"] for x in impact["deleted"]],
        "moved_pages": impact["moved"],
        "inserted_pages": sorted({x["page"] for x in impact["inserted"]}),
        "affected_decisions": affected_decs,
        "locked_conflicts": locked_conflicts,
        "requires_rebuild": requires_rebuild,
        "blocking_error": err,
    }


def validate_assembly_plan(
    ws: pathlib.Path,
    manifest: dict[str, Any] | None,
    meta: dict[str, Any],
    *,
    require_manifest: bool,
    allow_unconfirmed: bool,
) -> tuple[list[dict[str, Any]] | None, dict[str, Any] | None]:
    scanned = scan_slide_scripts(ws)
    if not scanned and not manifest:
        return None, make_error("NO_SLIDE_SCRIPTS", f"No slides/slide_*.py found in {ws}")
    if manifest is None:
        if require_manifest:
            return None, make_error("MANIFEST_REQUIRED", "manifest.json is required for assembly.")
        found = [n for n, _ in scanned]
        expected = list(range(1, max(found) + 1))
        missing = [x for x in expected if x not in found]
        if missing:
            return None, make_error("MISSING_SLIDE_SEQUENCE", f"Missing slide scripts for page(s) {missing}.", expected_pages=expected, found_pages=found, missing_pages=missing)
        return [{"page": n, "slide_id": f"s{n:02d}", "slide_type": "", "rhythm_role": "", "script_path": sp} for n, sp in scanned], None

    slides = manifest.get("slides", [])
    if not slides:
        return None, make_error("MANIFEST_EMPTY", "manifest.json contains zero slides.")
    pages = [int(s["page"]) for s in slides]
    ids = [str(s.get("slide_id", "")) for s in slides]
    if len(set(ids)) != len(ids):
        return None, make_error("MANIFEST_DUPLICATE_ID", "Duplicate slide_id in manifest.", slide_ids=ids)
    expected = list(range(1, len(slides) + 1))
    if sorted(pages) != expected or len(set(pages)) != len(pages):
        missing = [x for x in range(1, max(pages + [len(slides)]) + 1) if x not in pages]
        return None, make_error("MANIFEST_INVALID_SEQUENCE", "Manifest sequence is non-contiguous.", expected_pages=expected, manifest_pages=pages, missing_pages=missing)

    if meta.get("execution_mode") != "autonomous" and not allow_unconfirmed:
        unconfirmed = [int(s["page"]) for s in slides if not s.get("confirmed", False)]
        if not manifest.get("storyboard_confirmed", False) or unconfirmed:
            return None, make_error("UNCONFIRMED_SLIDES", "Confirm storyboard/slides in manifest.json before assembling.", storyboard_confirmed=bool(manifest.get("storyboard_confirmed", False)), unconfirmed_pages=unconfirmed)

    missing_files, manifest_resolved, seen_scripts, plan_items = [], set(), {}, []
    for s in sorted(slides, key=lambda x: int(x["page"])):
        sp = (ws / s["script"]).resolve()
        if sp in seen_scripts and not bool(s.get("allow_reuse", False)):
            return None, make_error("MANIFEST_DUPLICATE_SCRIPT", f"Script '{s['script']}' referenced by multiple pages.", script=s["script"], pages=[seen_scripts[sp], int(s["page"])])
        seen_scripts[sp] = int(s["page"])
        manifest_resolved.add(sp)
        if not sp.is_file():
            missing_files.append({"page": int(s["page"]), "script": s["script"]})
        else:
            plan_items.append({"page": int(s["page"]), "slide_id": s["slide_id"], "slide_type": s.get("slide_type", "content"), "rhythm_role": s.get("rhythm_role", ""), "script": s["script"], "script_path": sp})
    if missing_files:
        return None, make_error("MANIFEST_MISSING_PAGES", f"Manifest references missing slide script(s): {missing_files}", missing_pages=missing_files)
    untracked = [str(sp.name) for _, sp in scanned if sp.resolve() not in manifest_resolved]
    if untracked:
        return None, make_error("UNTRACKED_SLIDE_SCRIPT", f"Slide scripts absent from manifest.json: {untracked}", untracked_scripts=untracked)
    return plan_items, None
