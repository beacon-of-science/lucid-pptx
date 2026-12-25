# -*- coding: utf-8 -*-
"""Unified machine-readable error protocol for lucid-pptx v3.8 CLI."""

from __future__ import annotations

from typing import Any

# (recoverable, requires_user_input, default_next_action)
_ERROR_DEFAULTS: dict[str, tuple[bool, bool, str]] = {
    "DUPLICATE_SLIDE_INDEX": (True, False, "provide_unique_keep_order"),
    "INVALID_SLIDE_INDEX": (True, False, "check_total_pages_and_provide_valid_indices"),
    "KEEP_ORDER_REQUIRED": (True, False, "provide_keep_order_in_patch_spec"),
    "PAGE_REQUIRED": (True, False, "pass_valid_1_based_page"),
    "SOURCE_VERSION_CONFLICT": (True, False, "omit_source_pptx_or_use_head_revision"),
    "MANIFEST_INVALID_SEQUENCE": (True, False, "fix_contiguous_1_to_n_pages_in_spec"),
    "MANIFEST_DUPLICATE_SCRIPT": (True, False, "assign_unique_script_per_page"),
    "MANIFEST_DUPLICATE_ID": (True, False, "assign_unique_slide_id_per_page"),
    "MANIFEST_MISSING_PAGES": (True, False, "sync_manifest_and_slide_scripts"),
    "MANIFEST_EMPTY": (True, False, "populate_manifest_slides"),
    "MANIFEST_REQUIRED": (True, False, "run_plan_before_assemble"),
    "UNTRACKED_SLIDE_SCRIPT": (True, False, "sync_manifest_and_slide_scripts"),
    "NO_SLIDE_SCRIPTS": (True, False, "create_slide_scripts_or_plan_manifest"),
    "MISSING_SLIDE_SEQUENCE": (True, False, "restore_missing_slide_scripts"),
    "SLIDE_TYPE_MISMATCH": (True, False, "align_script_SLIDE_TYPE_with_manifest"),
    "PATCH_TARGET_NOT_FOUND": (True, False, "inspect_source_map_or_shape_names"),
    "SOURCE_PPTX_REQUIRED": (True, False, "provide_source_pptx_or_reinit_revise"),
    "RULE_REQUIRED": (True, False, "provide_decision_rule"),
    "DECISION_NOT_FOUND": (True, False, "list_decisions_and_check_id_or_scope"),
    "MANIFEST_MISSING": (True, False, "run_plan_before_approve_storyboard"),
    "PENDING_COLOR_SELECTION": (False, True, "ask_or_set_color"),
    "UNCONFIRMED_SLIDES": (False, True, "confirm_storyboard_with_user"),
    "DECISION_LOCKED_SLIDE": (False, True, "respect_lock_or_request_user_supersede"),
    "LOCKED_SLIDE_CHANGED": (False, True, "revert_locked_slide_or_request_user_supersede"),
    "CONSTRAINT_OUT_OF_SCOPE": (False, True, "restrict_edits_to_allowed_pages"),
    "CONSTRAINT_RESTRUCTURE_FORBIDDEN": (False, True, "preserve_existing_slide_order_and_count"),
    "PLAN_OPERATION_FORBIDDEN": (False, True, "deliver_plan_only_without_pptx_compilation"),
    "OUTPUT_EXTERNALLY_MODIFIED": (False, True, "inspect_external_edits_with_diff_before_overwriting"),
    "OUTPUT_ARTIFACT_MISSING": (False, True, "restore_missing_revision_or_branch_from_source"),
}


def make_error(
    error_code: str,
    message: str,
    *,
    recoverable: bool | None = None,
    requires_user_input: bool | None = None,
    affected_slides: list[str] | None = None,
    next_action: str = "",
    **extra: Any,
) -> dict[str, Any]:
    """构建统一机器可读错误字典，帮助 Agent 判断能否自主恢复或需停下问用户。"""
    def_rec, def_user, def_next = _ERROR_DEFAULTS.get(error_code, (False, True, "inspect_error_and_report"))
    payload: dict[str, Any] = {
        "status": "FAIL",
        "error_code": error_code,
        "recoverable": def_rec if recoverable is None else bool(recoverable),
        "requires_user_input": def_user if requires_user_input is None else bool(requires_user_input),
        "affected_slides": list(affected_slides or []),
        "next_action": next_action or def_next,
        "message": message,
    }
    payload.update(extra)
    return payload
