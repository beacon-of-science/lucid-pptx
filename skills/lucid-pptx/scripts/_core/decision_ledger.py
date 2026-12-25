# -*- coding: utf-8 -*-
"""Decision kinds & stable slide_id binding helpers (lucid-pptx v3.8)."""

from __future__ import annotations

import pathlib
import re
from typing import Any

from .io_utils import compute_page_input_hash, read_json

VALID_DECISION_KINDS = (
    "preference",
    "project_constraint",
    "local_approval",
    "hard_lock",
    "temporary_trial",
)


def derive_decision_kind(kind_arg: str, decision_status: str, source: str, scope: str) -> tuple[str, str]:
    """区分用户偏好/项目约束/局部认可/硬锁定/临时方案，防止一次性认可自动升级为硬锁。"""
    k = kind_arg.strip()
    st = decision_status.strip() or "active"
    if k == "hard_lock":
        return "hard_lock", "locked"
    if k in ("preference", "project_constraint", "local_approval", "temporary_trial"):
        return k, ("locked" if st == "locked" else "active")
    if st == "locked":
        return "hard_lock", "locked"
    if source == "model_temporary":
        return "temporary_trial", "active"
    if source == "user_approved":
        return "local_approval", "active"
    if scope == "deck":
        return "project_constraint", "active"
    return "preference", "active"


def resolve_target_slide(reg: list[dict[str, Any]], scope_val: str, slide_id_arg: str) -> tuple[str | None, dict[str, Any] | None]:
    if slide_id_arg:
        ent = next((e for e in reg if str(e["slide_id"]) == str(slide_id_arg)), None)
        return slide_id_arg, ent
    m = re.match(r"^slide_(\d+)$", scope_val)
    if m:
        pg = int(m.group(1))
        ent = next((e for e in reg if int(e["page"]) == pg), None)
        return (ent["slide_id"] if ent else f"s{pg:02d}"), ent
    ent = next((e for e in reg if str(e["slide_id"]) == scope_val), None)
    if ent:
        return ent["slide_id"], ent
    return None, None


def get_locks_for_slide(
    meta: dict[str, Any],
    *,
    slide_id: str = "",
    page: int = 0,
    script_rel: str = "",
) -> list[dict[str, Any]]:
    norm_scr = script_rel.replace("\\", "/").strip()
    locked: list[dict[str, Any]] = []
    for d in meta.get("decisions", []):
        if d.get("status") != "locked":
            continue
        scope = str(d.get("scope", "")).strip()
        if scope == "all_slides":
            locked.append(d)
            continue
        d_sid = str(d.get("slide_id", "") or "").strip()
        d_scr = str(d.get("locked_script", "") or "").replace("\\", "/").strip()
        if d_sid:
            if (slide_id and d_sid == slide_id) or (d_scr and norm_scr and d_scr == norm_scr):
                locked.append(d)
        elif scope and page > 0 and scope in (f"slide_{page:02d}", f"slide_{page}"):
            locked.append(d)
    return locked


def capture_slide_baseline_hash(ws: pathlib.Path, meta: dict[str, Any], sid: str, orig_pg: int, scr_rel: str) -> str:
    sb = (meta.get("slide_builds") or {}).get(sid)
    if isinstance(sb, dict) and sb.get("input_sha256"):
        return str(sb["input_sha256"])
    if orig_pg > 0 and (ws / "build" / f"page_{orig_pg:02d}_gate.json").is_file():
        try:
            val = str(read_json(ws / "build" / f"page_{orig_pg:02d}_gate.json").get("input_sha256", "") or "")
            if val:
                return val
        except Exception:
            pass
    if scr_rel:
        sp_abs = (ws / scr_rel).resolve()
        if sp_abs.is_file():
            return compute_page_input_hash(ws, sp_abs)
    return ""
