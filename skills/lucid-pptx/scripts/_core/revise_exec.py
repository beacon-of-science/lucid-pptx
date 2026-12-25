# -*- coding: utf-8 -*-
"""Revision execution helpers for restructure and surgical single-page edits (lucid-pptx v3.8)."""

from __future__ import annotations

import json
import pathlib
from typing import Any, Callable

from .errors import make_error
from .io_utils import compute_page_input_hash, file_sha256, page_to_entry, read_json, write_json
from .operation_guard import build_dry_run_report, validate_keep_order, validate_operation
from .revision_engine import mark_superseded_off_branch
from .workspace_state import save_progress


def execute_restructure(
    ws: pathlib.Path,
    mp: pathlib.Path,
    meta: dict[str, Any],
    meta_eff: dict[str, Any],
    manifest: dict[str, Any] | None,
    prs: Any,
    reg: list[dict[str, Any]],
    src_path: pathlib.Path,
    out_pptx: pathlib.Path,
    spec: dict[str, Any],
    *,
    rev_id: str,
    parent_rev_id: str | None,
    ext_record: dict[str, Any] | None,
    revs_list: list[dict[str, Any]],
    unlock: bool,
    dry_run: bool,
    render_flag: bool,
    renderer: str,
    stamp_fn: Callable[..., None],
    diff_fn: Callable[[pathlib.Path, pathlib.Path], dict[str, Any]],
    gate_fn: Callable[..., dict[str, Any]],
    render_fn: Callable[..., dict[str, Any]],
) -> tuple[dict[str, Any], int]:
    total = len(prs.slides)
    keep_order, ko_err = validate_keep_order(spec.get("keep_order"), total)
    if ko_err is not None or keep_order is None:
        return ko_err or make_error("KEEP_ORDER_REQUIRED", "Invalid keep_order."), 1
    if dry_run:
        dr = build_dry_run_report(ws, meta_eff, manifest, operation="restructure", keep_order=keep_order, unlock=unlock)
        return dr, 0 if dr["would_succeed"] else 1
    v_err = validate_operation(ws, meta_eff, manifest, operation="restructure", unlock=unlock, requested_changes={"keep_order": keep_order})
    if v_err is not None:
        return v_err, 1

    dropped = [i for i in range(1, total + 1) if i not in keep_order]
    sld_id_lst = prs.slides._sldIdLst
    old_els = list(sld_id_lst)
    new_els = [old_els[p - 1] for p in keep_order]
    for dp in dropped:
        prs.part.drop_rel(old_els[dp - 1].rId)
    for ch in list(sld_id_lst):
        sld_id_lst.remove(ch)
    for el in new_els:
        sld_id_lst.append(el)

    new_reg = []
    for new_idx, old_p in enumerate(keep_order, start=1):
        old_ent = dict(page_to_entry(reg, old_p) or {"slide_id": f"orig_s{old_p:02d}", "title": "", "script": ""})
        old_ent["page"] = new_idx
        new_reg.append(old_ent)
        stamp_fn(prs.slides[new_idx - 1], old_ent["slide_id"], page_num=new_idx)

    out_pptx.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_pptx))
    diff_rep = diff_fn(src_path, out_pptx)
    write_json(ws / "build" / f"revise_{rev_id}_diff.json", diff_rep)
    gate_rep = gate_fn(out_pptx, out_json=ws / "build" / "revise_restructure_gate.json", relaxed=True, theme_path=ws / "theme.json")
    render_rep = render_fn(out_pptx, ws / "renders", page=None, renderer=renderer) if render_flag else None
    gate_ok = gate_rep.get("_rc", 1) == 0
    render_status = render_rep.get("status", "RENDER_FAILED") if render_rep else "NOT_REQUESTED"
    overall_ok = gate_ok and ((not render_flag) or (render_status in ("RENDER_OK", "SKIPPED_NO_RENDERER")))

    if ext_record:
        revs_list.append(ext_record)
    out_sha = file_sha256(out_pptx)
    revs_list.append({
        "revision_id": rev_id, "parent_revision_id": parent_rev_id, "slide_id": None, "page": None,
        "operation": "restructure", "status": "completed" if overall_ok else "failed",
        "source": str(src_path), "source_sha256": file_sha256(src_path),
        "output": str(out_pptx), "output_sha256": out_sha, "render_status": render_status,
        "verified": overall_ok,
        "diff_summary": {"modified_pages": diff_rep["modified_pages"], "moved_pages": diff_rep["moved_pages"], "removed_pages": diff_rep["removed_pages"]},
    })
    if overall_ok:
        mark_superseded_off_branch(revs_list, rev_id)
        meta.update({"slide_registry": new_reg, "head_revision_id": rev_id, "head_pptx": str(out_pptx), "head_sha256": out_sha, "latest_revised_pptx": str(out_pptx)})
        cons = meta.setdefault("constraints", {})
        if cons.get("allowed_slide_ids"):
            cons["allowed_pages"] = sorted(int(e["page"]) for e in new_reg if e["slide_id"] in set(cons["allowed_slide_ids"]))
    meta["revisions"] = revs_list
    meta["last_revision"] = {"revision_id": rev_id, "mode": "restructure", "keep_order": keep_order, "dropped": dropped, "render_status": render_status}
    write_json(mp, meta)
    save_progress(ws)
    return {
        "status": "PASS" if overall_ok else "FAIL", "revision_id": rev_id, "parent_revision_id": parent_rev_id,
        "mode": "restructure", "keep_order": keep_order, "dropped_pages": dropped, "total_pages": len(keep_order),
        "slide_registry": new_reg, "output_pptx": str(out_pptx),
        "diff_summary": {"moved_pages": diff_rep["moved_pages"], "removed_pages": diff_rep["removed_pages"]},
        "gate_status": gate_rep.get("status"), "render_status": render_status, "render": render_rep,
    }, (0 if overall_ok else 1)


def execute_single_page_revision(
    ws: pathlib.Path,
    mp: pathlib.Path,
    meta: dict[str, Any],
    meta_eff: dict[str, Any],
    manifest: dict[str, Any] | None,
    prs: Any,
    reg: list[dict[str, Any]],
    theme: dict[str, Any],
    src_path: pathlib.Path,
    out_pptx: pathlib.Path,
    page: int,
    revise_mode: str,
    spec: dict[str, Any],
    *,
    args: Any,
    rev_id: str,
    parent_rev_id: str | None,
    ext_record: dict[str, Any] | None,
    revs_list: list[dict[str, Any]],
    unlock: bool,
    dry_run: bool,
    surgical_fns: dict[str, Callable[..., Any]],
    load_mod_fn: Callable[[pathlib.Path], Any],
    canvas_cls: Any,
    stamp_fn: Callable[..., None],
    diff_fn: Callable[[pathlib.Path, pathlib.Path], dict[str, Any]],
    gate_fn: Callable[..., dict[str, Any]],
    render_fn: Callable[..., dict[str, Any]],
) -> tuple[dict[str, Any], int]:
    total = len(prs.slides)
    if page < 1 or page > total:
        return make_error("PAGE_REQUIRED", f"Target --page must be in 1..{total}.", page=page, total_pages=total), 1
    cur_entry = page_to_entry(reg, page) or {"slide_id": f"orig_s{page:02d}", "page": page, "script": ""}
    target_sid = cur_entry["slide_id"]
    aff = [{"page": page, "slide_id": target_sid, "script": cur_entry.get("script", "")}]
    if dry_run:
        dr = build_dry_run_report(ws, meta_eff, manifest, operation="revise_page", affected_slides=aff, unlock=unlock)
        return dr, 0 if dr["would_succeed"] else 1
    v_err = validate_operation(ws, meta_eff, manifest, operation="revise_page", affected_slides=aff, unlock=unlock)
    if v_err is not None:
        return v_err, 1

    target_slide = prs.slides[page - 1]
    rev_detail: dict[str, Any] = {}
    script_path: pathlib.Path | None = None
    try:
        if revise_mode == "patch_text":
            edits = spec.get("edits") if "edits" in spec else ([spec] if spec else [])
            rev_detail["edits_applied"] = surgical_fns["patch_text"](target_slide, edits)
        elif revise_mode == "replace_asset":
            rev_detail["asset_replaced"] = surgical_fns["replace_asset"](target_slide, spec, ws)
        elif revise_mode == "update_chart":
            rev_detail["chart_updated"] = surgical_fns["update_chart"](target_slide, spec)
        elif revise_mode == "restyle":
            rev_detail["restyle"] = surgical_fns["restyle"](target_slide, theme)
        elif revise_mode == "rebuild_page":
            script_path = pathlib.Path(args.script).resolve() if args.script else (ws / "slides" / f"slide_{page:02d}.py")
            if not script_path.is_file():
                raise FileNotFoundError(f"Revision script not found: {script_path}")
            mod = load_mod_fn(script_path)
            canvas = canvas_cls(
                prs, theme, page_num=page, total_pages=total, slide_id=target_sid,
                slide_type=args.slide_type or getattr(mod, "SLIDE_TYPE", "content"),
                rhythm_role=args.rhythm_role or getattr(mod, "RHYTHM_ROLE", ""),
                workspace_dir=ws, is_template_mode=True, default_footer=meta.get("footer", ""),
                existing_slide=target_slide,
            )
            mod.build(canvas)
            canvas.finalize(drop_unused_placeholders=False)
            rev_detail["script"] = str(script_path)
        else:
            raise ValueError(f"Unsupported revise_mode: {revise_mode}")
    except ValueError as exc:
        msg = str(exc)
        return make_error("PATCH_TARGET_NOT_FOUND" if "NOT_FOUND" in msg else "INVALID_SLIDE_INDEX", msg, affected_slides=[target_sid]), 1

    for idx, sl in enumerate(prs.slides, start=1):
        ent = page_to_entry(reg, idx)
        if ent:
            stamp_fn(sl, ent["slide_id"], page_num=idx)

    out_pptx.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_pptx))
    diff_rep = diff_fn(src_path, out_pptx)
    write_json(ws / "build" / f"revise_{rev_id}_diff.json", diff_rep)

    gate_out = ws / "build" / f"revise_page_{page:02d}_gate.json"
    gate_rep = gate_fn(
        out_pptx, out_json=gate_out,
        relaxed=bool(args.relaxed or revise_mode in ("patch_text", "replace_asset", "update_chart", "restyle")),
        theme_path=ws / "theme.json", only_page=page,
        academic_check=bool(args.academic_check or meta.get("academic_mode", False)),
    )
    render_rep = render_fn(out_pptx, ws / "renders", page=page, out_file=ws / "renders" / f"revised_slide_{page:02d}.png", renderer=args.renderer) if args.render else None
    gate_ok = gate_rep.get("_rc", 1) == 0
    render_status = render_rep.get("status", "RENDER_FAILED") if render_rep else "NOT_REQUESTED"
    overall_ok = gate_ok and ((not args.render) or (render_status in ("RENDER_OK", "SKIPPED_NO_RENDERER")))

    g_saved = read_json(gate_out) if gate_out.is_file() else {"status": gate_rep.get("status", "ERROR")}
    g_saved.update({
        "slide_id": target_sid,
        "input_sha256": compute_page_input_hash(ws, script_path, extra_bytes=json.dumps(spec, sort_keys=True, ensure_ascii=False).encode("utf-8")),
        "render_status": render_status,
        "revise_mode": revise_mode,
    })
    write_json(gate_out, g_saved)

    if ext_record:
        revs_list.append(ext_record)
    out_sha = file_sha256(out_pptx)
    revs_list.append({
        "revision_id": rev_id, "parent_revision_id": parent_rev_id, "slide_id": target_sid, "page": page,
        "operation": revise_mode, "status": "completed" if overall_ok else "failed",
        "source": str(src_path), "source_sha256": file_sha256(src_path),
        "output": str(out_pptx), "output_sha256": out_sha, "render_status": render_status,
        "verified": overall_ok,
        "diff_summary": {"modified_pages": diff_rep["modified_pages"], "unchanged_pages": diff_rep["unchanged_pages"], "moved_pages": diff_rep["moved_pages"]},
    })
    meta["slide_registry"] = reg
    meta["last_revision"] = {"revision_id": rev_id, "page": page, "slide_id": target_sid, "mode": revise_mode, "output_pptx": str(out_pptx), "render_status": render_status}
    if overall_ok:
        mark_superseded_off_branch(revs_list, rev_id)
        meta.update({
            "head_revision_id": rev_id, "head_pptx": str(out_pptx), "head_sha256": out_sha,
            "latest_revised_pptx": str(out_pptx),
            "revision_requested": [p for p in meta.get("revision_requested", []) if p != page],
        })
    meta["revisions"] = revs_list
    write_json(mp, meta)
    save_progress(ws)
    return {
        "status": "PASS" if overall_ok else "FAIL", "revision_id": rev_id, "parent_revision_id": parent_rev_id,
        "mode": revise_mode, "revised_page": page, "slide_id": target_sid,
        "preserved_other_pages": [i for i in range(1, total + 1) if i != page], "total_pages": total,
        "source_pptx": str(src_path), "output_pptx": str(out_pptx), "detail": rev_detail,
        "diff_summary": {"modified_pages": diff_rep["modified_pages"], "unchanged_pages": diff_rep["unchanged_pages"]},
        "gate_status": gate_rep.get("status"), "render_status": render_status,
        "hard_error_count": gate_rep.get("hard_error_count", -1),
        "hard_errors": gate_rep.get("hard_errors", []), "advisories": gate_rep.get("advisories", []),
        "render": render_rep,
    }, (0 if overall_ok else 1)
