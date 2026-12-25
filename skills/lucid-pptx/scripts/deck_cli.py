#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# /// script
# requires-python = ">=3.10"
# dependencies = [
#   "python-pptx>=1.0.2",
#   "lxml>=5.0.0",
#   "Pillow>=10.0.0",
#   "matplotlib>=3.9.0",
#   "numpy>=1.26.0",
# ]
# ///
"""
deck_cli.py — lucid-pptx v3.8 薄入口 CLI（核心逻辑拆入内部 scripts/_core/ 模块）。

11 个子命令完全向后兼容：
  init | set-color | status | approve | decision | mark-revision |
  plan | build-page | revise-page | assemble | diff
"""

from __future__ import annotations

import argparse
import json
import pathlib
import subprocess
import sys
from typing import Any

_SCRIPT_DIR = pathlib.Path(__file__).resolve().parent
if str(_SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(_SCRIPT_DIR))

from _core.cli_helpers import (  # noqa: E402
    load_page_module as _load_page_module,
    load_patch_spec as _load_patch_spec,
    load_style_overrides as _load_style_overrides,
    new_prs as _new_prs,
    resolve_color_choice as _resolve_color_choice,
    sync_theme_accents_in_zip as _sync_theme_accents_in_zip,
)
from _core.decision_ledger import (  # noqa: E402
    VALID_DECISION_KINDS,
    capture_slide_baseline_hash,
    derive_decision_kind,
    resolve_target_slide,
)
from _core.errors import make_error  # noqa: E402
from _core.io_utils import (  # noqa: E402
    compute_page_input_hash as _compute_page_input_hash,
    derive_task_profile as _derive_task_profile,
    file_sha256 as _file_sha256,
    load_manifest as _load_manifest,
    page_to_entry as _page_to_entry,
    parse_int_list as _parse_int_list,
    read_json as _read_json,
    resolve_slide_registry as _resolve_slide_registry,
    scan_slide_scripts as _scan_slide_scripts,
    write_json as _write_json,
)
from _core.operation_guard import (  # noqa: E402
    build_dry_run_report,
    validate_assembly_plan as _validate_assembly_plan_core,
    validate_keep_order,
    validate_operation,
)
from _core.revise_exec import execute_restructure, execute_single_page_revision  # noqa: E402
from _core.revision_engine import (  # noqa: E402
    mark_superseded_off_branch,
    resolve_revision_source,
)
from _core.workspace_state import (  # noqa: E402
    compute_workspace_status as _compute_workspace_status,
    save_progress as _save_progress,
)
from inspect_template import (  # noqa: E402
    diff_presentations,
    inspect_template,
    open_presentation_or_template,
    parse_cSld_lucid_meta,
)
from lucid_kit import (  # noqa: E402
    VALID_SLIDE_TYPES,
    SlideCanvas,
    apply_surgical_patch_text,
    apply_surgical_replace_asset,
    apply_surgical_restyle,
    apply_surgical_update_chart,
    stamp_existing_slide_id,
)
from palette_engine import (  # noqa: E402
    generate_theme_tokens,
    suggest_color_directions,
)


def _emit(payload: dict[str, Any], rc: int = 0) -> int:
    print(json.dumps(payload, ensure_ascii=False, indent=2))
    return rc


def _run_gate(
    pptx_path: pathlib.Path,
    *,
    out_json: pathlib.Path | None = None,
    relaxed: bool = False,
    slide_type: str = "",
    logical_page: int = 0,
    rhythm_role: str = "",
    manifest_path: pathlib.Path | None = None,
    theme_path: pathlib.Path | None = None,
    facts_path: pathlib.Path | None = None,
    only_page: int = 0,
    academic_check: bool = False,
) -> dict[str, Any]:
    cmd = [sys.executable, "-B", "-X", "utf8", str(_SCRIPT_DIR / "layout_gate.py"), str(pptx_path)]
    if out_json:
        cmd.extend(["--out", str(out_json)])
    if relaxed:
        cmd.append("--relaxed")
    if slide_type:
        cmd.extend(["--slide-type", slide_type])
    if logical_page > 0:
        cmd.extend(["--logical-page", str(logical_page)])
    if rhythm_role:
        cmd.extend(["--rhythm-role", rhythm_role])
    if manifest_path and manifest_path.is_file():
        cmd.extend(["--manifest", str(manifest_path)])
    if theme_path and theme_path.is_file():
        cmd.extend(["--theme", str(theme_path)])
    if facts_path and facts_path.is_file():
        cmd.extend(["--facts", str(facts_path)])
    if only_page > 0:
        cmd.extend(["--only-page", str(only_page)])
    if academic_check:
        cmd.append("--academic-check")
    proc = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace")
    try:
        rep = json.loads(proc.stdout)
    except json.JSONDecodeError:
        rep = {"status": "ERROR", "raw_stdout": proc.stdout[:500], "raw_stderr": proc.stderr[:500]}
    rep["_rc"] = proc.returncode
    return rep


def _run_render(
    pptx_path: pathlib.Path,
    out_dir: pathlib.Path,
    *,
    page: int | None = None,
    out_file: pathlib.Path | None = None,
    renderer: str = "auto",
    contact_sheet: pathlib.Path | None = None,
    labels: list[str] | None = None,
    contact_cols: int = 3,
) -> dict[str, Any]:
    cmd = [
        sys.executable, "-B", "-X", "utf8", str(_SCRIPT_DIR / "render_qa.py"),
        str(pptx_path), "--out-dir", str(out_dir), "--renderer", renderer,
    ]
    if page is not None:
        cmd.extend(["--page", str(page)])
    if out_file is not None:
        cmd.extend(["--out-file", str(out_file)])
    if contact_sheet is not None:
        cmd.extend(["--contact-sheet", str(contact_sheet), "--contact-cols", str(contact_cols)])
    if labels:
        cmd.extend(["--labels-json", json.dumps(labels, ensure_ascii=False)])
    proc = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace")
    try:
        rep = json.loads(proc.stdout)
    except json.JSONDecodeError:
        rep = {"status": "RENDER_FAILED", "raw_stdout": proc.stdout[:500], "raw_stderr": proc.stderr[:500]}
    rep["_rc"] = proc.returncode
    return rep


def cmd_status(args: argparse.Namespace) -> int:
    return _emit(_save_progress(pathlib.Path(args.workspace).resolve()), 0)


def cmd_approve(args: argparse.Namespace) -> int:
    ws = pathlib.Path(args.workspace).resolve()
    mp = ws / "deck_meta.json"
    meta = _read_json(mp)
    if args.target in ("outline", "all"):
        meta["approved_outline"] = True
        if (ws / "01_outline.md").is_file():
            meta["approved_outline_sha256"] = _file_sha256(ws / "01_outline.md")
        _write_json(mp, meta)
    if args.target in ("storyboard", "all"):
        man_p = ws / "manifest.json"
        if not man_p.is_file():
            return _emit(make_error("MANIFEST_MISSING", "No manifest.json found to approve."), 1)
        man = _read_json(man_p)
        man["storyboard_confirmed"] = True
        for s in man.get("slides", []):
            s["confirmed"] = True
        _write_json(man_p, man)
    return _emit({"status": "APPROVED", "target": args.target, **_save_progress(ws)}, 0)


def cmd_decision(args: argparse.Namespace) -> int:
    ws = pathlib.Path(args.workspace).resolve()
    mp = ws / "deck_meta.json"
    meta = _read_json(mp)
    reg = _resolve_slide_registry(ws, meta, _load_manifest(ws))
    decisions: list[dict[str, Any]] = list(meta.get("decisions", []))
    action = args.action

    if action == "list":
        return _emit({"status": "OK", "workspace": str(ws), "decisions": decisions, "slide_registry": reg}, 0)

    if action == "add":
        if not args.rule.strip():
            return _emit(make_error("RULE_REQUIRED", "--rule is required for action=add."), 1)
        new_id = args.decision_id.strip() or f"D{len(decisions) + 1:02d}"
        scope_val = args.scope.strip() or "deck"
        sid, ent = resolve_target_slide(reg, scope_val, getattr(args, "slide_id", "").strip())
        kind, eff_status = derive_decision_kind(getattr(args, "kind", ""), args.decision_status, args.source, scope_val)
        entry: dict[str, Any] = {
            "id": new_id,
            "kind": kind,
            "scope": scope_val,
            "slide_id": sid,
            "rule": args.rule.strip(),
            "note": args.note.strip(),
            "source": args.source,
            "status": eff_status,
            "superseded_by": None,
        }
        if sid:
            scr_rel = ent.get("script", "") if ent else ""
            orig_pg = int(ent["page"]) if ent else 0
            bhash = capture_slide_baseline_hash(ws, meta, sid, orig_pg, scr_rel)
            if eff_status == "locked":
                entry["locked_script"] = scr_rel
                entry["origin_page"] = orig_pg
                entry["locked_input_sha256"] = bhash
            elif kind == "local_approval" and bhash:
                entry["approved_input_sha256"] = bhash
        decisions.append(entry)
        meta["decisions"] = decisions
        _write_json(mp, meta)
        snap = _save_progress(ws)
        return _emit({"status": "DECISION_ADDED", "decision": entry, "locked_pages": snap["locked_pages"], "locked_slide_ids": snap["locked_slide_ids"]}, 0)

    # supersede
    did = args.decision_id.strip()
    scope_match = args.scope.strip()
    resolved_sid, _ = resolve_target_slide(reg, scope_match, getattr(args, "slide_id", "").strip())
    replacement = None
    if args.rule.strip():
        kind, eff_status = derive_decision_kind(getattr(args, "kind", ""), args.decision_status, args.source, scope_match or "deck")
        replacement = {
            "id": f"D{len(decisions) + 1:02d}",
            "kind": kind,
            "scope": scope_match or (resolved_sid or "deck"),
            "slide_id": resolved_sid,
            "rule": args.rule.strip(),
            "note": args.note.strip(),
            "source": args.source,
            "status": eff_status,
            "superseded_by": None,
        }
    changed = []
    for d in decisions:
        if d.get("status") == "superseded":
            continue
        if (did and d.get("id") == did) or ((not did) and resolved_sid and d.get("slide_id") == resolved_sid) or ((not did) and scope_match and d.get("scope") == scope_match):
            d["status"] = "superseded"
            if replacement is not None:
                d["superseded_by"] = replacement["id"]
            changed.append(str(d.get("id")))
    if not changed:
        return _emit(make_error("DECISION_NOT_FOUND", "No matching active/locked decision found.", decision_id=did, scope=scope_match, slide_id=resolved_sid), 1)
    if replacement is not None:
        decisions.append(replacement)
    meta["decisions"] = decisions
    _write_json(mp, meta)
    snap = _save_progress(ws)
    return _emit({"status": "DECISION_SUPERSEDED", "superseded_ids": changed, "replacement": replacement, "locked_pages": snap["locked_pages"], "locked_slide_ids": snap["locked_slide_ids"]}, 0)


def cmd_mark_revision(args: argparse.Namespace) -> int:
    ws = pathlib.Path(args.workspace).resolve()
    mp = ws / "deck_meta.json"
    meta = _read_json(mp)
    pages = _parse_int_list(args.pages)
    meta["revision_requested"] = [] if args.clear else sorted(set(meta.get("revision_requested", [])) | set(pages))
    if args.reason:
        meta.setdefault("revision_log", []).append({"pages": pages, "reason": args.reason})
    _write_json(mp, meta)
    return _emit({"status": "UPDATED", **_save_progress(ws)}, 0)


def cmd_init(args: argparse.Namespace) -> int:
    ws = pathlib.Path(args.workspace).resolve()
    for sub_d in ("slides", "build", "renders"):
        (ws / sub_d).mkdir(parents=True, exist_ok=True)
    tpl_p = pathlib.Path(args.template).resolve() if args.template else None
    src_p = pathlib.Path(args.source_pptx).resolve() if args.source_pptx else None
    if src_p and not src_p.is_file():
        return _emit(make_error("SOURCE_PPTX_REQUIRED", f"Source presentation not found: {src_p}"), 1)
    overrides = _load_style_overrides(args.style_overrides, ws)
    target_pages = _parse_int_list(args.target_pages)
    allowed_pages = _parse_int_list(getattr(args, "allowed_pages", ""))
    allow_del_flag = True if getattr(args, "allow_delete", False) else None

    profile, constraints = _derive_task_profile(
        task_type=args.task_type,
        style=args.style,
        execution_mode=args.execution_mode,
        has_template=bool(tpl_p),
        has_source_pptx=bool(src_p),
        operation_override=getattr(args, "operation", ""),
        content_source=args.content_source,
        design_source=args.design_source,
        scope=args.scope,
        preserve_outline=bool(args.preserve_outline),
        no_restructure=bool(args.no_restructure),
        target_pages=target_pages,
        allowed_pages=allowed_pages,
        allow_delete=allow_del_flag,
    )
    src_sha = _file_sha256(src_p) if src_p else ""
    meta: dict[str, Any] = {
        "title": args.title,
        "footer": args.footer,
        "task_type": args.task_type,
        "task_profile": profile,
        "constraints": constraints,
        "style": args.style,
        "mode": args.mode,
        "execution_mode": args.execution_mode,
        "academic_mode": bool(args.academic or args.style == "academic"),
        "template_path": str(tpl_p) if tpl_p else None,
        "source_pptx": str(src_p) if src_p else None,
        "base_source_sha256": src_sha,
        "head_revision_id": None,
        "head_pptx": None,
        "head_sha256": src_sha,
        "latest_revised_pptx": None,
        "latin_font": args.latin_font,
        "ea_font": args.ea_font,
        "approved_outline": bool(args.approve_outline or args.preserve_outline or args.execution_mode == "autonomous"),
        "approved_outline_sha256": _file_sha256(ws / "01_outline.md") if (args.approve_outline and (ws / "01_outline.md").is_file()) else "",
        "revision_requested": target_pages if (profile["operation"] == "revise" and target_pages) else [],
        "revisions": [],
        "slide_builds": {},
        "slide_registry": [],
        "decisions": [],
        "state": "PENDING_COLOR_SELECTION",
    }
    if tpl_p:
        _write_json(ws / "template_map.json", inspect_template(tpl_p))
    if src_p:
        src_info = inspect_template(src_p, include_slides=True)
        _write_json(ws / "source_map.json", src_info)
        meta["slide_registry"] = [
            {"slide_id": it["slide_id"], "page": int(it["page"]), "title": str(it.get("title", "")), "script": ""}
            for it in src_info.get("slides_inventory", [])
        ]
        if constraints["allowed_pages"]:
            constraints["allowed_slide_ids"] = [
                e["slide_id"] for e in meta["slide_registry"] if int(e["page"]) in constraints["allowed_pages"]
            ]

    prim, color_source, color_rationale = _resolve_color_choice(
        primary=args.primary,
        from_image=args.from_image,
        template_path=tpl_p or src_p,
        allow_auto_color=bool(args.allow_auto_color),
        auto_topic=(args.auto_topic or args.title),
        style=args.style,
    )
    if (profile["operation"] == "plan" or profile["scope"] == "outline_only") and not prim:
        meta["state"] = "PLAN_NO_COLOR_REQUIRED"
        _write_json(ws / "deck_meta.json", meta)
        snap = _save_progress(ws)
        return _emit({
            "status": "INITIALIZED_PLAN_ONLY", "workspace": str(ws), "task_type": args.task_type,
            "task_profile": profile, "constraints": constraints, "next_action": snap["next_action"],
            "message": "仅策划模式无需锁定主题色，可直接撰写 01_outline.md。",
        }, 0)
    if not prim:
        _write_json(ws / "deck_meta.json", meta)
        _save_progress(ws)
        return _emit({
            "status": "PENDING_COLOR_SELECTION", "workspace": str(ws), "task_type": args.task_type,
            "task_profile": profile, "constraints": constraints, "style": args.style,
            "mode": args.mode, "execution_mode": args.execution_mode,
            "reason": "未指定主题色且未授权自动选色（已禁用固定默认蓝色回退）。",
            "suggested_directions": suggest_color_directions(args.auto_topic or args.title, args.style),
        }, 2)

    theme = generate_theme_tokens(
        prim, mode=args.mode, style=args.style, secondary_hex=(args.secondary.strip() or None),
        latin_font=args.latin_font, ea_font=args.ea_font, color_source=color_source,
        color_rationale=color_rationale, style_overrides=overrides,
    )
    meta["state"] = "READY"
    meta["color_source"] = color_source
    _write_json(ws / "theme.json", theme)
    _write_json(ws / "deck_meta.json", meta)
    _save_progress(ws)
    return _emit({
        "status": "INITIALIZED", "workspace": str(ws), "task_type": args.task_type,
        "task_profile": profile, "constraints": constraints, "style": args.style,
        "mode": args.mode, "execution_mode": args.execution_mode, "academic_mode": meta["academic_mode"],
        "color_source": color_source, "color_rationale": color_rationale, "accent": theme["accent"],
        "bg": theme["bg"], "surface_inverse": theme["surface_inverse"],
        "on_surface_inverse": theme["on_surface_inverse"], "wcag_aa_pass": theme["contrast_audit"]["all_aa_pass"],
        "template_mode": bool(meta["template_path"]), "revise_mode": bool(meta["source_pptx"]),
    }, 0)


def cmd_set_color(args: argparse.Namespace) -> int:
    ws = pathlib.Path(args.workspace).resolve()
    mp = ws / "deck_meta.json"
    if not mp.is_file():
        raise FileNotFoundError(f"Workspace not initialized: {ws}")
    meta = _read_json(mp)
    mode = args.mode or meta.get("mode", "light")
    style = args.style or meta.get("style", "editorial")
    tpl_p = pathlib.Path(meta["template_path"]) if meta.get("template_path") else (pathlib.Path(meta["source_pptx"]) if meta.get("source_pptx") else None)
    overrides = _load_style_overrides(args.style_overrides, ws)
    prim, color_source, color_rationale = _resolve_color_choice(
        primary=args.primary, from_image=args.from_image, template_path=tpl_p,
        allow_auto_color=bool(args.allow_auto_color), auto_topic=(args.auto_topic or meta.get("title", "")), style=style,
    )
    if not prim:
        return _emit({"status": "PENDING_COLOR_SELECTION", "suggested_directions": suggest_color_directions(meta.get("title", ""), style)}, 2)
    theme = generate_theme_tokens(
        prim, mode=mode, style=style, secondary_hex=(args.secondary.strip() or None),
        latin_font=meta.get("latin_font", "Calibri"), ea_font=meta.get("ea_font", "Microsoft YaHei"),
        color_source=color_source, color_rationale=color_rationale, style_overrides=overrides,
    )
    meta.update({"mode": mode, "style": style, "state": "READY", "color_source": color_source})
    _write_json(ws / "theme.json", theme)
    _write_json(mp, meta)
    _save_progress(ws)
    return _emit({"status": "COLOR_LOCKED", "style": style, "color_source": color_source, "accent": theme["accent"], "bg": theme["bg"], "wcag_aa_pass": theme["contrast_audit"]["all_aa_pass"]}, 0)


def cmd_plan(args: argparse.Namespace) -> int:
    ws = pathlib.Path(args.workspace).resolve()
    mp = ws / "deck_meta.json"
    meta = _read_json(mp)
    old_manifest = _load_manifest(ws)
    old_reg = _resolve_slide_registry(ws, meta, old_manifest)
    script_to_old_sid = {(ws / e["script"]).resolve(): e["slide_id"] for e in old_reg if e.get("script")}
    spec_path = pathlib.Path(args.spec)
    data = json.loads(spec_path.read_text(encoding="utf-8-sig") if spec_path.is_file() else args.spec)
    slides_in = data["slides"] if isinstance(data, dict) else data

    normalized, seen_ids, seen_scripts = [], set(), {}
    for i, item in enumerate(slides_in, start=1):
        p_num = int(item.get("page", i))
        script_rel = str(item.get("script", f"slides/slide_{p_num:02d}.py"))
        allow_reuse = bool(item.get("allow_reuse", False))
        sp_abs = (ws / script_rel).resolve()
        if "slide_id" in item and str(item["slide_id"]).strip():
            sid = str(item["slide_id"]).strip()
        elif (not allow_reuse) and sp_abs in script_to_old_sid:
            sid = script_to_old_sid[sp_abs]
        else:
            sid = f"s{p_num:02d}"
        if sid in seen_ids:
            return _emit(make_error("MANIFEST_DUPLICATE_ID", f"Duplicate slide_id in manifest: {sid}", affected_slides=[sid]), 1)
        seen_ids.add(sid)
        stype = str(item.get("slide_type", "content"))
        if stype not in VALID_SLIDE_TYPES:
            return _emit(make_error("SLIDE_TYPE_MISMATCH", f"Invalid slide_type '{stype}' for page {p_num}", affected_slides=[sid]), 1)
        if sp_abs in seen_scripts and not allow_reuse:
            return _emit(make_error("MANIFEST_DUPLICATE_SCRIPT", f"Script '{script_rel}' is mapped to multiple pages ({seen_scripts[sp_abs]} and {p_num}).", script=script_rel, pages=[seen_scripts[sp_abs], p_num]), 1)
        seen_scripts[sp_abs] = p_num
        normalized.append({
            "page": p_num, "slide_id": sid, "title": str(item.get("title", "")), "slide_type": stype,
            "rhythm_role": str(item.get("rhythm_role", "")), "script": script_rel,
            "allow_reuse": allow_reuse, "confirmed": bool(args.confirm or item.get("confirmed", False)),
        })
    normalized.sort(key=lambda x: x["page"])

    if getattr(args, "dry_run", False):
        dr = build_dry_run_report(ws, meta, old_manifest, operation="plan", new_slides=normalized)
        return _emit(dr, 0 if dr["would_succeed"] else 1)

    v_err = validate_operation(ws, meta, old_manifest, operation="plan", requested_changes={"new_slides": normalized})
    if v_err is not None:
        return _emit(v_err, 1)

    pages = [x["page"] for x in normalized]
    expected = list(range(1, len(normalized) + 1))
    if not normalized or sorted(pages) != expected or len(set(pages)) != len(pages):
        missing = [x for x in range(1, max(pages + [len(normalized)]) + 1) if x not in pages]
        return _emit(make_error("MANIFEST_INVALID_SEQUENCE", f"Manifest pages must be contiguous 1..{len(normalized)}; got {pages} (missing {missing}).", expected_pages=expected, manifest_pages=pages, missing_pages=missing), 1)

    norm_by_script = {str(x["script"]).replace("\\", "/").strip(): x for x in normalized}
    for d in meta.get("decisions", []):
        if d.get("status") == "locked" and d.get("locked_script"):
            lscr = str(d["locked_script"]).replace("\\", "/").strip()
            if lscr in norm_by_script:
                d["slide_id"] = norm_by_script[lscr]["slide_id"]

    manifest = {
        "schema": "lucid-pptx.manifest.v3.8", "execution_mode": meta.get("execution_mode", "guided"),
        "academic_mode": bool(meta.get("academic_mode", False)), "total_pages": len(normalized),
        "storyboard_confirmed": bool(args.confirm or (isinstance(data, dict) and data.get("storyboard_confirmed", False))),
        "slides": normalized,
    }
    man_p = ws / "manifest.json"
    _write_json(man_p, manifest)
    meta["slide_registry"] = [{"slide_id": x["slide_id"], "page": x["page"], "title": x["title"], "script": x["script"]} for x in normalized]
    if args.confirm:
        meta["approved_outline"] = True
        if (ws / "01_outline.md").is_file():
            meta["approved_outline_sha256"] = _file_sha256(ws / "01_outline.md")
    _write_json(mp, meta)
    _save_progress(ws)
    return _emit({"status": "MANIFEST_SAVED", "manifest": str(man_p), "total_pages": len(normalized), "confirmed": manifest["storyboard_confirmed"]}, 0)


def cmd_build_page(args: argparse.Namespace) -> int:
    ws = pathlib.Path(args.workspace).resolve()
    mp = ws / "deck_meta.json"
    meta = _read_json(mp)
    manifest = _load_manifest(ws)
    reg = _resolve_slide_registry(ws, meta, manifest)
    page = int(args.page)
    man_entry = next((x for x in (manifest or {}).get("slides", []) if int(x["page"]) == page), None)
    reg_entry = _page_to_entry(reg, page)
    slide_id = man_entry["slide_id"] if man_entry else (reg_entry["slide_id"] if reg_entry else f"s{page:02d}")
    script_path = pathlib.Path(args.script).resolve() if args.script else ((ws / man_entry["script"]).resolve() if man_entry else (ws / "slides" / f"slide_{page:02d}.py"))
    aff = [{"page": page, "slide_id": slide_id, "script_path": script_path, "script": man_entry["script"] if man_entry else ""}]

    if getattr(args, "dry_run", False):
        dr = build_dry_run_report(ws, meta, manifest, operation="build_page", affected_slides=aff, unlock=bool(getattr(args, "unlock", False)))
        return _emit(dr, 0 if dr["would_succeed"] else 1)

    v_err = validate_operation(ws, meta, manifest, operation="build_page", affected_slides=aff, unlock=bool(getattr(args, "unlock", False)))
    if v_err is not None:
        return _emit(v_err, 1)
    if meta.get("state") in ("PENDING_COLOR_SELECTION", "PLAN_NO_COLOR_REQUIRED") or not (ws / "theme.json").is_file():
        return _emit(make_error("PENDING_COLOR_SELECTION", "工作区尚未锁定主题色，请先执行 deck_cli.py set-color。"), 2)

    theme = _read_json(ws / "theme.json")
    if not script_path.is_file():
        raise FileNotFoundError(f"Slide script not found: {script_path}")
    mod = _load_page_module(script_path)
    mod_type, mod_rhythm = getattr(mod, "SLIDE_TYPE", ""), getattr(mod, "RHYTHM_ROLE", "")
    if man_entry and mod_type and mod_type != man_entry["slide_type"]:
        return _emit(make_error("SLIDE_TYPE_MISMATCH", f"Page {page} SLIDE_TYPE mismatch.", page=page, manifest_slide_type=man_entry["slide_type"], script_SLIDE_TYPE=mod_type, affected_slides=[slide_id]), 1)

    slide_type = args.slide_type or (man_entry["slide_type"] if man_entry else "") or mod_type or "content"
    rhythm_role = args.rhythm_role or (man_entry["rhythm_role"] if man_entry else "") or mod_rhythm
    total = int(args.total) if args.total else (int(manifest["total_pages"]) if manifest else max(page, len(_scan_slide_scripts(ws))))

    prs, is_tpl = _new_prs(meta)
    canvas = SlideCanvas(prs, theme, page_num=page, total_pages=total, slide_id=slide_id, slide_type=slide_type, rhythm_role=rhythm_role, workspace_dir=ws, is_template_mode=is_tpl, default_footer=meta.get("footer", ""))
    mod.build(canvas)
    canvas.finalize()

    out_pptx = ws / "build" / f"page_{page:02d}.pptx"
    out_pptx.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_pptx))
    if not is_tpl:
        _sync_theme_accents_in_zip(out_pptx, theme)

    gate_out = ws / "build" / f"page_{page:02d}_gate.json"
    facts_path = pathlib.Path(args.facts).resolve() if getattr(args, "facts", "") else (ws / "facts.json")
    gate_rep = _run_gate(out_pptx, out_json=gate_out, relaxed=args.relaxed, slide_type=slide_type, logical_page=page, rhythm_role=rhythm_role, theme_path=ws / "theme.json", facts_path=facts_path if facts_path.is_file() else None, academic_check=bool(args.academic_check or meta.get("academic_mode", False)))
    render_rep = _run_render(out_pptx, ws / "renders", page=1, out_file=ws / "renders" / f"slide_{page:02d}.png", renderer=args.renderer) if args.render else None

    gate_ok = gate_rep.get("_rc", 1) == 0
    render_status = render_rep.get("status", "RENDER_FAILED") if render_rep else "NOT_REQUESTED"
    overall_ok = gate_ok and ((not args.render) or (render_status in ("RENDER_OK", "SKIPPED_NO_RENDERER")))

    g_saved = _read_json(gate_out) if gate_out.is_file() else {"status": gate_rep.get("status", "ERROR")}
    cur_hash = _compute_page_input_hash(ws, script_path)
    g_saved.update({"slide_id": slide_id, "input_sha256": cur_hash, "render_status": render_status})
    _write_json(gate_out, g_saved)

    meta_now = _read_json(mp)
    meta_now.setdefault("slide_builds", {})[slide_id] = {"page": page, "script": str(man_entry["script"]) if man_entry else f"slides/slide_{page:02d}.py", "status": gate_rep.get("status", "ERROR"), "render_status": render_status, "input_sha256": cur_hash}
    if overall_ok and page in meta_now.get("revision_requested", []):
        meta_now["revision_requested"] = [p for p in meta_now["revision_requested"] if p != page]
    _write_json(mp, meta_now)
    _save_progress(ws)
    return _emit({"status": "PASS" if overall_ok else "FAIL", "page": page, "slide_id": slide_id, "slide_type": slide_type, "rhythm_role": rhythm_role, "script": str(script_path), "pptx": str(out_pptx), "gate_status": gate_rep.get("status"), "render_status": render_status, "hard_error_count": gate_rep.get("hard_error_count", -1), "advisory_count": gate_rep.get("advisory_count", -1), "hard_errors": gate_rep.get("hard_errors", []), "advisories": gate_rep.get("advisories", []), "render": render_rep}, 0 if overall_ok else 1)


def _validate_assembly_plan(ws: pathlib.Path, manifest: dict[str, Any] | None, meta: dict[str, Any], *, require_manifest: bool, allow_unconfirmed: bool) -> tuple[list[dict[str, Any]] | None, dict[str, Any] | None]:
    return _validate_assembly_plan_core(ws, manifest, meta, require_manifest=require_manifest, allow_unconfirmed=allow_unconfirmed)


def cmd_assemble(args: argparse.Namespace) -> int:
    ws = pathlib.Path(args.workspace).resolve()
    mp = ws / "deck_meta.json"
    meta = _read_json(mp)
    manifest = _load_manifest(ws)

    v_plan_err = validate_operation(ws, meta, manifest, operation="assemble", unlock=bool(getattr(args, "unlock", False)))
    if v_plan_err is not None and v_plan_err.get("error_code") == "PLAN_OPERATION_FORBIDDEN":
        return _emit(v_plan_err, 1)
    if meta.get("state") in ("PENDING_COLOR_SELECTION", "PLAN_NO_COLOR_REQUIRED") or not (ws / "theme.json").is_file():
        return _emit(make_error("PENDING_COLOR_SELECTION", "Run set-color before assemble."), 2)

    plan_items, err = _validate_assembly_plan(ws, manifest, meta, require_manifest=bool(args.require_manifest), allow_unconfirmed=bool(args.allow_unconfirmed))
    if err is not None or plan_items is None:
        return _emit(err or make_error("MANIFEST_EMPTY", "Empty assembly plan."), 1)

    if getattr(args, "dry_run", False):
        dr = build_dry_run_report(ws, meta, manifest, operation="assemble", affected_slides=plan_items, unlock=bool(getattr(args, "unlock", False)))
        return _emit(dr, 0 if dr["would_succeed"] else 1)

    v_err = validate_operation(ws, meta, manifest, operation="assemble", affected_slides=plan_items, unlock=bool(getattr(args, "unlock", False)))
    if v_err is not None:
        return _emit(v_err, 1)

    out_pptx = pathlib.Path(args.out).resolve()
    last_asm = meta.get("last_assembly") or {}
    if out_pptx.is_file() and last_asm.get("output_pptx") == str(out_pptx) and last_asm.get("output_sha256"):
        if _file_sha256(out_pptx) != last_asm["output_sha256"] and not getattr(args, "accept_external_edits", False):
            return _emit(make_error("OUTPUT_EXTERNALLY_MODIFIED", f"Target output '{out_pptx.name}' was modified externally since last assembly. Inspect changes with diff or pass --accept-external-edits.", output_pptx=str(out_pptx)), 1)

    theme = _read_json(ws / "theme.json")
    prs, is_tpl = _new_prs(meta)
    total = len(plan_items)
    thumb_labels: list[str] = []
    for item in plan_items:
        mod = _load_page_module(item["script_path"])
        mod_type, mod_rhythm = getattr(mod, "SLIDE_TYPE", ""), getattr(mod, "RHYTHM_ROLE", "")
        if item["slide_type"] and mod_type and mod_type != item["slide_type"]:
            return _emit(make_error("SLIDE_TYPE_MISMATCH", f"Slide {item['page']} SLIDE_TYPE mismatch.", page=item["page"], manifest_slide_type=item["slide_type"], script_SLIDE_TYPE=mod_type), 1)
        stype = item["slide_type"] or mod_type or "content"
        rrole = item["rhythm_role"] or mod_rhythm
        thumb_labels.append(f"#{item['page']:02d} · {stype}" + (f" · {rrole}" if rrole else ""))
        canvas = SlideCanvas(prs, theme, page_num=item["page"], total_pages=total, slide_id=item["slide_id"], slide_type=stype, rhythm_role=rrole, workspace_dir=ws, is_template_mode=is_tpl, default_footer=meta.get("footer", ""))
        mod.build(canvas)
        canvas.finalize()

    out_pptx.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_pptx))
    if not is_tpl:
        _sync_theme_accents_in_zip(out_pptx, theme)

    facts_path = pathlib.Path(args.facts).resolve() if getattr(args, "facts", "") else (ws / "facts.json")
    gate_rep = _run_gate(out_pptx, out_json=out_pptx.with_name(out_pptx.stem + "_gate.json"), relaxed=args.relaxed, manifest_path=(ws / "manifest.json") if manifest else None, theme_path=ws / "theme.json", facts_path=facts_path if facts_path.is_file() else None, academic_check=bool(args.academic_check or meta.get("academic_mode", False)))
    render_rep = _run_render(out_pptx, ws / "renders_final", page=None, renderer=args.renderer, contact_sheet=ws / "renders_final" / "contact_sheet.png", labels=thumb_labels, contact_cols=args.contact_cols) if args.render_all else None

    gate_ok = gate_rep.get("_rc", 1) == 0
    render_status = render_rep.get("status", "RENDER_FAILED") if render_rep else "NOT_REQUESTED"
    render_ok = (not args.render_all) or (render_status in ("RENDER_OK", "SKIPPED_NO_RENDERER"))
    overall_ok = gate_ok and render_ok

    meta_now = _read_json(mp)
    meta_now["last_assembly"] = {
        "output_pptx": str(out_pptx), "output_sha256": _file_sha256(out_pptx),
        "gate_status": gate_rep.get("status"), "gate_ok": gate_ok,
        "render_status": render_status, "render_ok": render_ok, "overall_ok": overall_ok,
        "manifest_sha256": _file_sha256(ws / "manifest.json"),
        "page_hashes": {str(it["page"]): _compute_page_input_hash(ws, it["script_path"]) for it in plan_items},
        "slide_id_hashes": {it["slide_id"]: _compute_page_input_hash(ws, it["script_path"]) for it in plan_items},
    }
    _write_json(mp, meta_now)
    _save_progress(ws)
    return _emit({"status": "PASS" if overall_ok else "FAIL", "gate_status": gate_rep.get("status"), "render_status": render_status, "output_pptx": str(out_pptx), "bytes": out_pptx.stat().st_size, "page_count": total, "hard_error_count": gate_rep.get("hard_error_count", -1), "advisory_count": gate_rep.get("advisory_count", -1), "hard_errors": gate_rep.get("hard_errors", []), "advisories": gate_rep.get("advisories", []), "render": render_rep}, 0 if overall_ok else 1)


def cmd_revise_page(args: argparse.Namespace) -> int:
    ws = pathlib.Path(args.workspace).resolve()
    mp = ws / "deck_meta.json"
    meta = _read_json(mp)
    manifest = _load_manifest(ws)
    revise_mode = str(getattr(args, "revise_mode", "") or "").strip() or ("patch_text" if getattr(args, "patch_spec", "").strip() else "rebuild_page")
    unlock = bool(getattr(args, "unlock", False))
    dry_run = bool(getattr(args, "dry_run", False))

    v_plan_err = validate_operation(ws, meta, manifest, operation="revise_page", unlock=unlock)
    if v_plan_err is not None and v_plan_err.get("error_code") == "PLAN_OPERATION_FORBIDDEN":
        return _emit(v_plan_err, 1)
    if meta.get("state") in ("PENDING_COLOR_SELECTION", "PLAN_NO_COLOR_REQUIRED") or not (ws / "theme.json").is_file():
        return _emit(make_error("PENDING_COLOR_SELECTION", "Run set-color before revise-page."), 2)

    src_path, parent_rev_id, ext_record, src_err = resolve_revision_source(
        meta, str(getattr(args, "source_pptx", "") or ""),
        allow_branch_from_old=bool(getattr(args, "allow_branch_from_old", False)),
        accept_external_edits=bool(getattr(args, "accept_external_edits", False)),
    )
    if src_err is not None or src_path is None:
        return _emit(src_err or make_error("SOURCE_PPTX_REQUIRED", "Missing source pptx."), 1)

    prs = open_presentation_or_template(src_path)
    total = len(prs.slides)
    page = int(getattr(args, "page", 0) or 0)
    spec = _load_patch_spec(getattr(args, "patch_spec", ""))
    theme = _read_json(ws / "theme.json")

    reg = _resolve_slide_registry(ws, meta, manifest)
    if len(reg) != total:
        src_inv = inspect_template(src_path, include_slides=True).get("slides_inventory", [])
        reg = [{"slide_id": it["slide_id"], "page": int(it["page"]), "title": it.get("title", ""), "script": ""} for it in src_inv]
    else:
        for idx, sl in enumerate(prs.slides, start=1):
            lmeta = parse_cSld_lucid_meta(sl)
            if lmeta.get("id"):
                reg[idx - 1]["slide_id"] = lmeta["id"]
                reg[idx - 1]["page"] = idx
    meta_eff = dict(meta)
    meta_eff["slide_registry"] = reg

    revs_list = list(meta.get("revisions", []))
    rev_num = len(revs_list) + (2 if ext_record else 1)
    rev_id = f"R{rev_num:03d}"

    out_pptx = pathlib.Path(args.out).resolve()
    if revise_mode == "restructure":
        res, rc = execute_restructure(
            ws, mp, meta, meta_eff, manifest, prs, reg, src_path, out_pptx, spec,
            rev_id=rev_id, parent_rev_id=parent_rev_id, ext_record=ext_record, revs_list=revs_list,
            unlock=unlock, dry_run=dry_run, render_flag=bool(args.render), renderer=args.renderer,
            stamp_fn=stamp_existing_slide_id, diff_fn=diff_presentations, gate_fn=_run_gate, render_fn=_run_render,
        )
        return _emit(res, rc)

    res, rc = execute_single_page_revision(
        ws, mp, meta, meta_eff, manifest, prs, reg, theme, src_path, out_pptx, page, revise_mode, spec,
        args=args, rev_id=rev_id, parent_rev_id=parent_rev_id, ext_record=ext_record, revs_list=revs_list,
        unlock=unlock, dry_run=dry_run,
        surgical_fns={
            "patch_text": apply_surgical_patch_text,
            "replace_asset": apply_surgical_replace_asset,
            "update_chart": apply_surgical_update_chart,
            "restyle": apply_surgical_restyle,
        },
        load_mod_fn=_load_page_module, canvas_cls=SlideCanvas,
        stamp_fn=stamp_existing_slide_id, diff_fn=diff_presentations, gate_fn=_run_gate, render_fn=_run_render,
    )
    return _emit(res, rc)


def cmd_diff(args: argparse.Namespace) -> int:
    rep = diff_presentations(pathlib.Path(args.before).resolve(), pathlib.Path(args.after).resolve())
    if args.out:
        _write_json(pathlib.Path(args.out).resolve(), rep)
    return _emit(rep, 0)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="lucid-pptx v3.8 lifecycle, lineage & modular slide CLI.")
    sub = parser.add_subparsers(dest="cmd", required=True)

    p_init = sub.add_parser("init", help="Initialize workspace (orthogonal profile, enforced scope, lineage tracking).")
    p_init.add_argument("--workspace", required=True)
    p_init.add_argument("--title", default="Untitled Presentation")
    p_init.add_argument("--footer", default="")
    p_init.add_argument("--task-type", default="create", choices=("create", "transform", "template", "revise", "resume", "plan"))
    p_init.add_argument("--operation", default="", choices=("", "create", "revise", "plan"))
    p_init.add_argument("--content-source", default="", choices=("", "scratch", "document", "existing_deck"))
    p_init.add_argument("--design-source", default="", choices=("", "preset", "custom", "template", "existing_deck"))
    p_init.add_argument("--scope", default="", choices=("", "full_deck", "selected_slides", "outline_only"))
    p_init.add_argument("--preserve-outline", action="store_true")
    p_init.add_argument("--no-restructure", action="store_true")
    p_init.add_argument("--target-pages", default="")
    p_init.add_argument("--allowed-pages", default="")
    p_init.add_argument("--allow-delete", action="store_true")
    p_init.add_argument("--approve-outline", action="store_true")
    p_init.add_argument("--style", default="editorial", choices=("editorial", "academic", "consulting", "keynote", "custom"))
    p_init.add_argument("--style-overrides", default="")
    p_init.add_argument("--mode", default="light", choices=("light", "paper", "dark"))
    p_init.add_argument("--execution-mode", default="guided", choices=("guided", "fast", "autonomous"))
    p_init.add_argument("--academic", action="store_true")
    p_init.add_argument("--primary", default="")
    p_init.add_argument("--secondary", default="")
    p_init.add_argument("--from-image", default="")
    p_init.add_argument("--template", default="")
    p_init.add_argument("--source-pptx", default="")
    p_init.add_argument("--allow-auto-color", action="store_true")
    p_init.add_argument("--auto-topic", default="")
    p_init.add_argument("--latin-font", default="Calibri")
    p_init.add_argument("--ea-font", default="Microsoft YaHei")

    p_sc = sub.add_parser("set-color", help="Lock semantic theme.json.")
    p_sc.add_argument("--workspace", required=True)
    p_sc.add_argument("--primary", default="")
    p_sc.add_argument("--secondary", default="")
    p_sc.add_argument("--from-image", default="")
    p_sc.add_argument("--mode", default="")
    p_sc.add_argument("--style", default="", choices=("", "editorial", "academic", "consulting", "keynote", "custom"))
    p_sc.add_argument("--style-overrides", default="")
    p_sc.add_argument("--allow-auto-color", action="store_true")
    p_sc.add_argument("--auto-topic", default="")

    p_st = sub.add_parser("status", help="Inspect workspace state, lineage, artifact integrity & dependencies.")
    p_st.add_argument("--workspace", required=True)

    p_ap = sub.add_parser("approve", help="Approve outline, storyboard, or both.")
    p_ap.add_argument("--workspace", required=True)
    p_ap.add_argument("--target", required=True, choices=("outline", "storyboard", "all"))

    p_dc = sub.add_parser("decision", help="Manage multi-turn decision ledger bound to stable slide_id.")
    p_dc.add_argument("--workspace", required=True)
    p_dc.add_argument("--action", default="list", choices=("add", "supersede", "list"))
    p_dc.add_argument("--scope", default="deck")
    p_dc.add_argument("--slide-id", default="")
    p_dc.add_argument("--kind", default="", choices=("", *VALID_DECISION_KINDS))
    p_dc.add_argument("--rule", default="")
    p_dc.add_argument("--note", default="")
    p_dc.add_argument("--source", default="user_explicit", choices=("user_explicit", "user_approved", "model_inferred", "model_temporary"))
    p_dc.add_argument("--decision-status", default="active", choices=("active", "locked"))
    p_dc.add_argument("--decision-id", default="")

    p_mr = sub.add_parser("mark-revision", help="Mark or clear pages needing rebuild.")
    p_mr.add_argument("--workspace", required=True)
    p_mr.add_argument("--pages", default="")
    p_mr.add_argument("--reason", default="")
    p_mr.add_argument("--clear", action="store_true")

    p_pl = sub.add_parser("plan", help="Validate sequence/constraints and save manifest.json.")
    p_pl.add_argument("--workspace", required=True)
    p_pl.add_argument("--spec", required=True)
    p_pl.add_argument("--confirm", action="store_true")
    p_pl.add_argument("--dry-run", action="store_true")

    p_bp = sub.add_parser("build-page", help="Build, gate-check, and optionally render one slide.")
    p_bp.add_argument("--workspace", required=True)
    p_bp.add_argument("--page", required=True, type=int)
    p_bp.add_argument("--script", default="")
    p_bp.add_argument("--total", type=int, default=0)
    p_bp.add_argument("--slide-type", default="", choices=("", *VALID_SLIDE_TYPES))
    p_bp.add_argument("--rhythm-role", default="")
    p_bp.add_argument("--render", action="store_true")
    p_bp.add_argument("--renderer", default="auto", choices=("auto", "com", "libreoffice", "none"))
    p_bp.add_argument("--relaxed", action="store_true")
    p_bp.add_argument("--academic-check", action="store_true")
    p_bp.add_argument("--facts", default="")
    p_bp.add_argument("--unlock", action="store_true")
    p_bp.add_argument("--dry-run", action="store_true")

    p_rv = sub.add_parser("revise-page", help="6-mode revision with lineage DAG, scope/delete guard & --dry-run.")
    p_rv.add_argument("--workspace", required=True)
    p_rv.add_argument("--page", type=int, default=0)
    p_rv.add_argument("--revise-mode", default="", choices=("", "patch_text", "replace_asset", "update_chart", "restyle", "rebuild_page", "restructure"))
    p_rv.add_argument("--patch-spec", default="")
    p_rv.add_argument("--script", default="")
    p_rv.add_argument("--source-pptx", default="")
    p_rv.add_argument("--out", required=True)
    p_rv.add_argument("--slide-type", default="", choices=("", *VALID_SLIDE_TYPES))
    p_rv.add_argument("--rhythm-role", default="")
    p_rv.add_argument("--render", action="store_true")
    p_rv.add_argument("--renderer", default="auto", choices=("auto", "com", "libreoffice", "none"))
    p_rv.add_argument("--relaxed", action="store_true")
    p_rv.add_argument("--academic-check", action="store_true")
    p_rv.add_argument("--unlock", action="store_true")
    p_rv.add_argument("--dry-run", action="store_true")
    p_rv.add_argument("--allow-branch-from-old", action="store_true")
    p_rv.add_argument("--accept-external-edits", action="store_true")

    p_asm = sub.add_parser("assemble", help="Validate manifest/locks/external edits and assemble final .pptx.")
    p_asm.add_argument("--workspace", required=True)
    p_asm.add_argument("--out", required=True)
    p_asm.add_argument("--render-all", action="store_true")
    p_asm.add_argument("--renderer", default="auto", choices=("auto", "com", "libreoffice", "none"))
    p_asm.add_argument("--contact-cols", type=int, default=3)
    p_asm.add_argument("--relaxed", action="store_true")
    p_asm.add_argument("--academic-check", action="store_true")
    p_asm.add_argument("--facts", default="")
    p_asm.add_argument("--require-manifest", action="store_true")
    p_asm.add_argument("--allow-unconfirmed", action="store_true")
    p_asm.add_argument("--unlock", action="store_true")
    p_asm.add_argument("--dry-run", action="store_true")
    p_asm.add_argument("--accept-external-edits", action="store_true")

    p_df = sub.add_parser("diff", help="Multi-dimensional content/layout/style diff between two .pptx files.")
    p_df.add_argument("--before", required=True)
    p_df.add_argument("--after", required=True)
    p_df.add_argument("--out", default="")

    args = parser.parse_args(argv)
    dispatch = {
        "init": cmd_init, "set-color": cmd_set_color, "status": cmd_status,
        "approve": cmd_approve, "decision": cmd_decision, "mark-revision": cmd_mark_revision,
        "plan": cmd_plan, "build-page": cmd_build_page, "revise-page": cmd_revise_page,
        "diff": cmd_diff, "assemble": cmd_assemble,
    }
    return dispatch[args.cmd](args)


if __name__ == "__main__":
    raise SystemExit(main())
