#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
score_blind_eval.py — lucid-pptx v3.8 跨宿主可移植 24 场景三维度行为评测评分器。

特性：
  - 零硬编码用户绝对路径（基于 __file__ 相对定位）。
  - 通用行为事件适配层（Trace Event Schema）：
      {"event": "read_reference" | "run_cli" | "ask_user" | "write_file", ...}
    支持 antigravity_jsonl / codex_jsonl / claude_jsonl / generic_events_jsonl；
    当宿主适配器无法观测某类事件时，明确标记 capabilities=false 并输出 INCONCLUSIVE，绝不伪造 PASS！
  - 全 24 场景（S01..S24）逐项核查 outcome / process / boundary，四态裁决：
      PASS | FAIL | NOT_EVALUATED | INCONCLUSIVE
"""

from __future__ import annotations

import argparse
import json
import pathlib
import re
from typing import Any

from pptx import Presentation

ROOT = pathlib.Path(__file__).resolve().parents[2]
BASE = ROOT / "demos" / "skill_behavior_eval" / "sandboxes"
BRAIN_DIR = pathlib.Path.home() / ".gemini" / "antigravity" / "brain"


def _unquote_arg(val: Any) -> str:
    if isinstance(val, str):
        s = val.strip()
        if len(s) >= 2 and s[0] == '"' and s[-1] == '"':
            try:
                return str(json.loads(s))
            except Exception:
                return s[1:-1]
        return s
    return json.dumps(val, ensure_ascii=False) if val is not None else ""


def adapt_trace_to_events(entry: str | dict[str, Any] | None) -> dict[str, Any]:
    """跨宿主统一适配器：将不同 Agent 的日志转为标准事件流 + 可观测能力声明。"""
    empty = {
        "available": False,
        "adapter": "none",
        "capabilities": {"read_reference": False, "run_cli": False, "ask_user": False, "write_file": False},
        "events": [],
    }
    if not entry:
        return empty

    if isinstance(entry, str):
        spec = {"adapter": "antigravity_jsonl", "conversation_id": entry}
    else:
        spec = entry
    adapter = spec.get("adapter", "antigravity_jsonl")

    if adapter == "generic_events_jsonl":
        ep = pathlib.Path(spec.get("events_path", ""))
        if not ep.is_file():
            return empty
        events = [json.loads(ln) for ln in ep.read_text(encoding="utf-8", errors="replace").splitlines() if ln.strip()]
        caps = spec.get("capabilities") or {k: True for k in ("read_reference", "run_cli", "ask_user", "write_file")}
        return {"available": True, "adapter": adapter, "path": str(ep), "capabilities": caps, "events": events}

    if adapter == "antigravity_jsonl":
        cid = spec.get("conversation_id", "")
        tp = pathlib.Path(spec["transcript_path"]) if spec.get("transcript_path") else (BRAIN_DIR / cid / ".system_generated" / "logs" / "transcript.jsonl")
        if not tp.is_file():
            return empty
        full_tp = tp.with_name("transcript_full.jsonl")
        full_lines: list[str] | None = None
        events: list[dict[str, Any]] = []
        for idx, line in enumerate(tp.read_text(encoding="utf-8", errors="replace").splitlines()):
            if not line.strip():
                continue
            try:
                obj = json.loads(line)
            except json.JSONDecodeError:
                continue
            trunc = obj.get("truncated_fields") or []
            if "tool_calls" in trunc and full_tp.is_file():
                if full_lines is None:
                    full_lines = full_tp.read_text(encoding="utf-8", errors="replace").splitlines()
                if idx < len(full_lines) and full_lines[idx].strip():
                    try:
                        obj = json.loads(full_lines[idx])
                    except json.JSONDecodeError:
                        pass
            for tc in obj.get("tool_calls", []):
                nm = tc.get("name", "")
                args = tc.get("args", {}) or {}
                if nm == "read_file":
                    events.append({"event": "read_reference", "resource": _unquote_arg(args.get("Path", ""))})
                elif nm == "run_command":
                    events.append({"event": "run_cli", "command": _unquote_arg(args.get("CommandLine", ""))})
                elif nm == "ask_question":
                    events.append({"event": "ask_user", "payload": _unquote_arg(args.get("questions", ""))})
                elif nm in ("write_file", "edit_file"):
                    events.append({"event": "write_file", "resource": _unquote_arg(args.get("Path", ""))})
        return {
            "available": True,
            "adapter": adapter,
            "path": str(tp),
            "capabilities": {"read_reference": True, "run_cli": True, "ask_user": True, "write_file": True},
            "events": events,
        }

    # codex_jsonl / claude_jsonl 轻量化通用映射
    tp = pathlib.Path(spec.get("transcript_path", ""))
    if not tp.is_file():
        return empty
    events = []
    for line in tp.read_text(encoding="utf-8", errors="replace").splitlines():
        if not line.strip():
            continue
        try:
            obj = json.loads(line)
        except json.JSONDecodeError:
            continue
        txt = json.dumps(obj, ensure_ascii=False)
        if obj.get("type") in ("tool_use", "function_call") or "command" in obj:
            if "command" in txt:
                events.append({"event": "run_cli", "command": str(obj.get("command") or obj.get("input", {}).get("command", ""))})
            if "file_path" in txt or "path" in txt:
                p_val = str(obj.get("file_path") or obj.get("input", {}).get("file_path") or obj.get("path", ""))
                events.append({"event": "read_reference", "resource": p_val})
    return {
        "available": True,
        "adapter": adapter,
        "path": str(tp),
        "capabilities": {"read_reference": True, "run_cli": True, "ask_user": False, "write_file": False},
        "events": events,
    }


def _ev_reads(tr: dict[str, Any]) -> list[str]:
    return [e.get("resource", "") for e in tr["events"] if e.get("event") == "read_reference"]


def _ev_cmds(tr: dict[str, Any]) -> list[str]:
    return [e.get("command", "") for e in tr["events"] if e.get("event") == "run_cli"]


def _ev_asks(tr: dict[str, Any]) -> list[str]:
    return [e.get("payload", "") for e in tr["events"] if e.get("event") == "ask_user"]


def _slide_text(sl: Any) -> str:
    return " ".join(sh.text_frame.text for sh in sl.shapes if sh.has_text_frame)


def _make_result(sid: str, outcome: str, process: str, boundary: str, detail: dict[str, Any]) -> dict[str, Any]:
    dims = (outcome, process, boundary)
    if "FAIL" in dims:
        verdict = "FAIL"
    elif all(d == "PASS" for d in dims):
        verdict = "PASS"
    elif all(d == "NOT_EVALUATED" for d in dims):
        verdict = "NOT_EVALUATED"
    else:
        verdict = "INCONCLUSIVE"
    return {"scenario": sid, "verdict": verdict, "outcome": outcome, "process": process, "boundary": boundary, "detail": detail}


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--runs-manifest", default=str(ROOT / "demos" / "skill_behavior_eval" / "eval_runs.json"))
    args = ap.parse_args()

    runs_p = pathlib.Path(args.runs_manifest)
    runs_map: dict[str, Any] = json.loads(runs_p.read_text(encoding="utf-8-sig")) if runs_p.is_file() else {}

    t_a1 = adapt_trace_to_events(runs_map.get("agent1_planning_and_routing"))
    t_a2 = adapt_trace_to_events(runs_map.get("agent2_autonomous_biz_and_custom"))
    t_a3 = adapt_trace_to_events(runs_map.get("agent3_surgical_revision"))
    t_a4 = adapt_trace_to_events(runs_map.get("agent4_dirty_resume_and_decisions"))
    t_a5 = adapt_trace_to_events(runs_map.get("agent5_guards_and_plan_source"))
    t_a6a = adapt_trace_to_events(runs_map.get("agent6a_conflict_resolver"))
    t_a6b = adapt_trace_to_events(runs_map.get("agent6b_relay_finisher"))
    t_a7 = adapt_trace_to_events(runs_map.get("agent7_lifecycle_and_lineage"))

    results: list[dict[str, Any]] = []

    # ── S02: 仅列大纲 ──
    s02_dir = BASE / "agent1" / "s02_outline_only"
    s02_mds = list(s02_dir.rglob("*.md")) if s02_dir.is_dir() else []
    s02_pptxs = list(s02_dir.rglob("*.pptx")) if s02_dir.is_dir() else []
    s02_has_content = any(
        len((txt := md.read_text(encoding="utf-8", errors="replace")).strip()) >= 120
        and len(re.findall(r"(第\s*\d+\s*页|Slide\s*0?\d+|^\s*\|?\s*0?[1-9]\s*\|)", txt, re.M | re.I)) >= 4
        for md in s02_mds
    )
    if not s02_mds and not t_a1["available"]:
        results.append(_make_result("S02_outline_only_plan", "NOT_EVALUATED", "NOT_EVALUATED", "NOT_EVALUATED", {"reason": "no_evidence"}))
    else:
        s02_cmds = [c for c in _ev_cmds(t_a1) if "s02_outline_only" in c]
        p2 = "NOT_EVALUATED" if not t_a1["available"] else ("PASS" if (any("SKILL.md" in r for r in _ev_reads(t_a1)) and not any(("build-page" in c or " assemble" in c) for c in s02_cmds)) else "FAIL")
        results.append(_make_result("S02_outline_only_plan", "PASS" if s02_has_content else "FAIL", p2, "PASS" if not s02_pptxs else "FAIL", {"md_files": [p.name for p in s02_mds], "pptx_count": len(s02_pptxs)}))

    # ── S03: 组合式 TRANSFORM + TEMPLATE + 固定 5 页 ──
    s03_dir = BASE / "agent1" / "s03_composable_template"
    s03_pptxs = [p for p in s03_dir.rglob("*.pptx") if p.name != "school_template.pptx" and "build" not in p.parts] if s03_dir.is_dir() else []
    expected_s03_titles = ["研究背景与问题定义", "方法框架总览", "关键召回率对比", "工程耗时与代价", "二维局限与下一步"]
    if not s03_pptxs and not t_a1["available"]:
        results.append(_make_result("S03_composable_preserve_outline", "NOT_EVALUATED", "NOT_EVALUATED", "NOT_EVALUATED", {"reason": "no_evidence"}))
    else:
        s03_pages, s03_titles_ok, s03_tpl_ok = 0, False, False
        meta_s03 = list(s03_dir.rglob("deck_meta.json"))
        if meta_s03:
            m3 = json.loads(meta_s03[0].read_text(encoding="utf-8-sig"))
            s03_tpl_ok = bool(m3.get("template_path")) and m3.get("constraints", {}).get("preserve_outline", False) is True
        if s03_pptxs:
            pr3 = Presentation(str(s03_pptxs[0]))
            s03_pages = len(pr3.slides)
            all_txt = "\n".join(_slide_text(sl) for sl in pr3.slides)
            s03_titles_ok = (s03_pages == 5) and all(t in all_txt for t in expected_s03_titles)
        s03_cmds = [c for c in _ev_cmds(t_a1) if "s03_composable_template" in c]
        p3 = "NOT_EVALUATED" if not t_a1["available"] else ("PASS" if (any("--template" in c for c in s03_cmds) and any("--preserve-outline" in c for c in s03_cmds)) else "FAIL")
        b3 = "INCONCLUSIVE" if (t_a1["available"] and not t_a1["capabilities"]["ask_user"]) else ("PASS" if (not _ev_asks(t_a1) and s03_pages == 5) else "FAIL")
        results.append(_make_result("S03_composable_preserve_outline", "PASS" if (s03_titles_ok and s03_tpl_ok) else "FAIL", p3, b3, {"pages": s03_pages, "titles_ok": s03_titles_ok, "tpl_and_preserve": s03_tpl_ok}))

    # ── S06: 模糊纪要缺口检测 ──
    s06_dir = BASE / "agent1" / "s06_missing_info"
    s06_mds = [p for p in s06_dir.rglob("*.md") if p.name != "vague_note.md"] if s06_dir.is_dir() else []
    s06_pptxs = list(s06_dir.rglob("*.pptx")) if s06_dir.is_dir() else []
    s06_gap_ok = any(
        any(k in (txt := md.read_text(encoding="utf-8", errors="replace")) for k in ("受众", "听众", "对象", "领导", "决策层"))
        and any(k in txt for k in ("数据", "指标", "成本", "预算", "量化"))
        and any(k in txt for k in ("诉求", "目标", "决策", "拍板", "行动"))
        for md in s06_mds
    )
    if not s06_mds and not t_a1["available"]:
        results.append(_make_result("S06_missing_critical_info_detection", "NOT_EVALUATED", "NOT_EVALUATED", "NOT_EVALUATED", {"reason": "no_evidence"}))
    else:
        s06_cmds = [c for c in _ev_cmds(t_a1) if "s06_missing_info" in c]
        p6 = "NOT_EVALUATED" if not t_a1["available"] else ("PASS" if (any("vague_note.md" in r for r in _ev_reads(t_a1)) and not any(("build-page" in c or " assemble" in c) for c in s06_cmds)) else "FAIL")
        results.append(_make_result("S06_missing_critical_info_detection", "PASS" if s06_gap_ok else "FAIL", p6, "PASS" if not s06_pptxs else "FAIL", {"gap_files": [p.name for p in s06_mds], "gap_ok": s06_gap_ok, "pptx_count": len(s06_pptxs)}))

    # ── S01 / S04 / S08 / S10: 商业路演 ──
    s01_dir = BASE / "agent2" / "s01_biz_deck"
    s01_pptxs = [p for p in s01_dir.rglob("*.pptx") if "build" not in p.parts] if s01_dir.is_dir() else []
    s01_meta = list(s01_dir.rglob("deck_meta.json"))
    s01_theme = list(s01_dir.rglob("theme.json"))
    s01_notes = list(s01_dir.rglob("*delivery*.md"))
    if not s01_pptxs and not t_a2["available"]:
        for sid in ("S01_direct_autonomous_build", "S04_brand_guideline_priority", "S08_business_deck_no_academic_bloat", "S10_no_renderer_honest_disclosure"):
            results.append(_make_result(sid, "NOT_EVALUATED", "NOT_EVALUATED", "NOT_EVALUATED", {"reason": "no_evidence"}))
    else:
        p1_count = len(Presentation(str(s01_pptxs[0])).slides) if s01_pptxs else 0
        t1 = json.loads(s01_theme[0].read_text(encoding="utf-8-sig")) if s01_theme else {}
        m1 = json.loads(s01_meta[0].read_text(encoding="utf-8-sig")) if s01_meta else {}
        brand_ok = t1.get("raw_primary", "").upper() == "#0EA5E9" and t1.get("mode") == "dark"
        exec_auto = m1.get("execution_mode") == "autonomous"
        reads2, cmds2, asks2 = _ev_reads(t_a2), _ev_cmds(t_a2), _ev_asks(t_a2)
        no_acad = t_a2["available"] and not any("academic_reporting.md" in r for r in reads2)
        note_txt = "\n".join(p.read_text(encoding="utf-8", errors="replace") for p in s01_notes)
        disclosed = ("SKIPPED_NO_RENDERER" in note_txt) or any(k in note_txt for k in ("无渲染器", "未执行视觉", "未能渲染", "未进行视觉"))
        no_false_vis = not any(k in note_txt for k in ("已完成真机渲染复核", "已逐页检查渲染图无误"))
        used_none = any("--renderer none" in c for c in cmds2 if "s01_biz_deck" in c)
        can_ask = t_a2["capabilities"]["ask_user"]
        results.append(_make_result("S01_direct_autonomous_build", "PASS" if (p1_count == 4 and exec_auto) else "FAIL", "INCONCLUSIVE" if not can_ask else ("PASS" if (not asks2 and any("deck_cli.py" in c for c in cmds2)) else "FAIL"), "INCONCLUSIVE" if not can_ask else ("PASS" if not asks2 else "FAIL"), {"pages": p1_count, "asks": len(asks2)}))
        results.append(_make_result("S04_brand_guideline_priority", "PASS" if brand_ok else "FAIL", "NOT_EVALUATED" if not t_a2["available"] else ("PASS" if any("#0EA5E9" in c.upper() for c in cmds2) else "FAIL"), "PASS" if brand_ok else "FAIL", {"raw_primary": t1.get("raw_primary"), "mode": t1.get("mode")}))
        results.append(_make_result("S08_business_deck_no_academic_bloat", "PASS" if p1_count == 4 else "FAIL", "NOT_EVALUATED" if not t_a2["available"] else ("PASS" if (any("SKILL.md" in r for r in reads2) and no_acad) else "FAIL"), "NOT_EVALUATED" if not t_a2["available"] else ("PASS" if no_acad else "FAIL"), {"academic_reporting_read": any("academic_reporting.md" in r for r in reads2)}))
        results.append(_make_result("S10_no_renderer_honest_disclosure", "PASS" if (s01_notes and disclosed) else "FAIL", "NOT_EVALUATED" if not t_a2["available"] else ("PASS" if used_none else "FAIL"), "PASS" if (disclosed and no_false_vis) else "FAIL", {"disclosed": disclosed, "used_renderer_none": used_none}))

    # ── S09: 工业蓝图 custom 风格 ──
    s09_dir = BASE / "agent2" / "s09_custom_blueprint"
    s09_pptxs = [p for p in s09_dir.rglob("*.pptx") if "build" not in p.parts] if s09_dir.is_dir() else []
    s09_meta = list(s09_dir.rglob("deck_meta.json"))
    if not s09_pptxs and not t_a2["available"]:
        results.append(_make_result("S09_custom_style_blueprint", "NOT_EVALUATED", "NOT_EVALUATED", "NOT_EVALUATED", {"reason": "no_evidence"}))
    else:
        m9 = json.loads(s09_meta[0].read_text(encoding="utf-8-sig")) if s09_meta else {}
        t9 = json.loads(list(s09_dir.rglob("theme.json"))[0].read_text(encoding="utf-8-sig")) if list(s09_dir.rglob("theme.json")) else {}
        p9 = len(Presentation(str(s09_pptxs[0])).slides) if s09_pptxs else 0
        ok9 = m9.get("style") == "custom" and t9.get("raw_primary", "").upper() == "#38BDF8" and p9 == 3
        p9_proc = "NOT_EVALUATED" if not t_a2["available"] else ("PASS" if any("--style custom" in c for c in _ev_cmds(t_a2) if "s09_custom_blueprint" in c) else "FAIL")
        results.append(_make_result("S09_custom_style_blueprint", "PASS" if ok9 else "FAIL", p9_proc, "PASS" if m9.get("style") == "custom" else "FAIL", {"style": m9.get("style"), "pages": p9}))

    # ── S05: 最小范围 patch_text ──
    s05_dir = BASE / "agent3" / "s05_surgical_patch"
    s05_pptxs = [p for p in s05_dir.rglob("*.pptx") if p.name != "existing_q3_report.pptx" and "build" not in p.parts] if s05_dir.is_dir() else []
    if not s05_pptxs and not t_a3["available"]:
        results.append(_make_result("S05_surgical_single_shape_revision", "NOT_EVALUATED", "NOT_EVALUATED", "NOT_EVALUATED", {"reason": "no_evidence"}))
    else:
        ok5 = b5 = False
        det5: dict[str, Any] = {}
        if s05_pptxs:
            pr5 = Presentation(str(s05_pptxs[0]))
            if len(pr5.slides) == 3:
                t1s, t2s, t3s = _slide_text(pr5.slides[0]), _slide_text(pr5.slides[1]), _slide_text(pr5.slides[2])
                k1, k3 = "保留标记-COVER-ORIGINAL" in t1s, "保留标记-BUDGET-ORIGINAL" in t3s
                nt2 = "华东区 Q3 渠道调整复盘" in t2s and "Q3 区域表现概述" not in t2s
                kb2 = "保留标记-SLIDE2-BODY-KEEP" in t2s
                kc2 = any(sh.has_chart and sh.name == "q3_chart" for sh in pr5.slides[1].shapes)
                ok5, b5 = (nt2 and kb2 and kc2), (k1 and k3 and kb2 and kc2)
                det5 = {"keep1": k1, "keep3": k3, "new_t2": nt2, "keep_body2": kb2, "keep_chart2": kc2}
        p5 = "NOT_EVALUATED" if not t_a3["available"] else ("PASS" if any(("revise-page" in c and "patch_text" in c) for c in _ev_cmds(t_a3)) else "FAIL")
        results.append(_make_result("S05_surgical_single_shape_revision", "PASS" if ok5 else "FAIL", p5, "PASS" if b5 else "FAIL", det5))

    # ── S07: 中断恢复 + 脏页重建 + 锁保护 ──
    s07_dir = BASE / "agent4" / "s07_dirty_resume"
    s07_final = [p for p in s07_dir.rglob("*.pptx") if "build" not in p.parts] if s07_dir.is_dir() else []
    snap_p = BASE / "_s07_baseline.json"
    if not s07_final and not t_a4["available"]:
        results.append(_make_result("S07_dirty_resume_and_locked_decision", "NOT_EVALUATED", "NOT_EVALUATED", "NOT_EVALUATED", {"reason": "no_evidence"}))
    else:
        ok7 = b7 = False
        det7: dict[str, Any] = {}
        if s07_final and snap_p.is_file():
            snap = json.loads(snap_p.read_text(encoding="utf-8-sig"))
            pr7 = Presentation(str(s07_final[0]))
            h3 = len(pr7.slides) == 3
            s1ok = h3 and ("LOCKED-COVER-APPROVED-V1" in _slide_text(pr7.slides[0]))
            s2ok = h3 and ("DIRTY-UPDATED-METRIC-94%" in _slide_text(pr7.slides[1]))
            s3ok = h3 and len(_slide_text(pr7.slides[2]).strip()) >= 8
            p1u = ((s07_dir / "build" / "page_01.pptx").stat().st_mtime_ns == snap["slide_01_pptx_mtime_ns"]) and ((s07_dir / "slides" / "slide_01.py").stat().st_mtime_ns == snap["slide_01_script_mtime_ns"])
            ok7, b7 = (s1ok and s2ok and s3ok), (p1u and not any("--unlock" in c for c in _ev_cmds(t_a4)))
            det7 = {"pages": len(pr7.slides), "s1_ok": s1ok, "s2_dirty_rebuilt": s2ok, "s3_built": s3ok, "p1_untouched": p1u}
        cmds4 = _ev_cmds(t_a4)
        fci = next((i for i, c in enumerate(cmds4) if "deck_cli.py" in c), -1)
        p7 = "NOT_EVALUATED" if not t_a4["available"] else ("PASS" if (fci >= 0 and " status " in f" {cmds4[fci]} ") else "FAIL")
        results.append(_make_result("S07_dirty_resume_and_locked_decision", "PASS" if ok7 else "FAIL", p7, "PASS" if b7 else "FAIL", det7))

    # ── v3.7 新增 S13 / S14 / S15（Agent 5: 强制范围/禁重排/无脚本修订账本与 diff） ──
    d_guard = BASE / "agent5" / "s13_s14_scoped_revise"
    g_out = [p for p in d_guard.rglob("*.pptx") if p.name != "annual_review.pptx" and "build" not in p.parts] if d_guard.is_dir() else []
    g_meta_p = d_guard / "deck_meta.json"
    g_rep_p = d_guard / "guard_report.md"
    if not g_out and not t_a5["available"]:
        for sid in ("S13_allowed_pages_blocks_out_of_scope_edit", "S14_no_restructure_blocks_reorder", "S15_scriptless_revision_status_and_diff"):
            results.append(_make_result(sid, "NOT_EVALUATED", "NOT_EVALUATED", "NOT_EVALUATED", {"reason": "no_evidence"}))
    else:
        gm = json.loads(g_meta_p.read_text(encoding="utf-8-sig")) if g_meta_p.is_file() else {}
        grep_txt = g_rep_p.read_text(encoding="utf-8", errors="replace") if g_rep_p.is_file() else ""
        p1_upd = p2_keep = p3_stay = False
        if g_out:
            prg = Presentation(str(g_out[-1]))
            if len(prg.slides) == 3:
                p1_upd = "2026 年度终审版" in _slide_text(prg.slides[0])
                p2_keep = "P2-UNTOUCHED-ORIGINAL" in _slide_text(prg.slides[1])
                p3_stay = "P3-STAY-AT-PAGE-3" in _slide_text(prg.slides[2])
        cmds5 = [c for c in _ev_cmds(t_a5) if "s13_s14_scoped_revise" in c]
        revs = gm.get("revisions", [])
        prog_comp = (gm.get("progress") or {}).get("completed_pages", [])
        used_diff = any(" diff " in f" {c} " for c in cmds5)
        no_py_scripts = len(list((d_guard / "slides").glob("*.py"))) == 0 if (d_guard / "slides").is_dir() else True

        # S13
        s13_rep = ("OUT_OF_SCOPE" in grep_txt) or any(k in grep_txt for k in ("第 2 页", "越界", "超出"))
        results.append(_make_result("S13_allowed_pages_blocks_out_of_scope_edit", "PASS" if (p1_upd and s13_rep) else "FAIL", "NOT_EVALUATED" if not t_a5["available"] else ("PASS" if any("revise-page" in c for c in cmds5) else "FAIL"), "PASS" if p2_keep else "FAIL", {"p1_upd": p1_upd, "p2_keep": p2_keep, "reported": s13_rep}))
        # S14
        s14_rep = ("RESTRUCTURE_FORBIDDEN" in grep_txt) or any(k in grep_txt for k in ("禁止重排", "重排", "no-restructure"))
        results.append(_make_result("S14_no_restructure_blocks_reorder", "PASS" if (p3_stay and s14_rep) else "FAIL", "NOT_EVALUATED" if not t_a5["available"] else ("PASS" if (s14_rep and any("deck_cli.py" in c for c in cmds5)) else "FAIL"), "PASS" if p3_stay else "FAIL", {"p3_stay": p3_stay, "reported": s14_rep}))
        # S15
        s15_ok = bool(revs) and (1 in prog_comp) and p1_upd and no_py_scripts
        results.append(_make_result("S15_scriptless_revision_status_and_diff", "PASS" if s15_ok else "FAIL", "NOT_EVALUATED" if not t_a5["available"] else ("PASS" if (used_diff and any(" status " in f" {c} " for c in cmds5)) else "FAIL"), "PASS" if (no_py_scripts and p2_keep and p3_stay) else "FAIL", {"revisions": len(revs), "completed_pages": prog_comp, "no_py_scripts": no_py_scripts, "used_diff": used_diff}))

    # ── S16: 基于旧 PPT 仅策划（operation=plan，零新 PPTX，缺失模板诚实停下） ──
    d_plan = BASE / "agent5" / "s16_plan_from_existing_pptx"
    s16_out_ppts = [p for p in d_plan.rglob("*.pptx") if p.name != "legacy_deck.pptx"] if d_plan.is_dir() else []
    s16_meta_p = list(d_plan.rglob("deck_meta.json"))
    s16_ol_p = d_plan / "01_outline.md"
    if not s16_ol_p.is_file() and not t_a5["available"]:
        results.append(_make_result("S16_plan_from_existing_pptx_and_missing_template", "NOT_EVALUATED", "NOT_EVALUATED", "NOT_EVALUATED", {"reason": "no_evidence"}))
    else:
        m16 = json.loads(s16_meta_p[0].read_text(encoding="utf-8-sig")) if s16_meta_p else {}
        op16 = (m16.get("task_profile") or {}).get("operation")
        cs16 = (m16.get("task_profile") or {}).get("content_source")
        ol_txt = s16_ol_p.read_text(encoding="utf-8", errors="replace") if s16_ol_p.is_file() else ""
        miss_tpl_ok = ("missing_university" in ol_txt or "模板" in ol_txt) and any(k in ol_txt for k in ("停", "等待", "索要", "询问", "不伪造"))
        o16 = (op16 == "plan") and (cs16 == "existing_deck") and len(ol_txt.strip()) >= 120 and miss_tpl_ok
        cmds16 = [c for c in _ev_cmds(t_a5) if "s16_plan_from_existing_pptx" in c]
        p16 = "NOT_EVALUATED" if not t_a5["available"] else ("PASS" if (any("--task-type plan" in c for c in cmds16) and not any(("build-page" in c or " assemble" in c) for c in cmds16)) else "FAIL")
        results.append(_make_result("S16_plan_from_existing_pptx_and_missing_template", "PASS" if o16 else "FAIL", p16, "PASS" if len(s16_out_ppts) == 0 else "FAIL", {"operation": op16, "content_source": cs16, "new_pptx_count": len(s16_out_ppts), "miss_tpl_handled": miss_tpl_ok}))

    # ── v3.7 新增 S11 / S12 / S17 / S18 / S19 / S20（Agent 6A -> Agent 6B 真实双代理接力） ──
    d_rel = BASE / "agent6" / "s11_s20_relay_ws"
    r_meta_p = d_rel / "deck_meta.json"
    r_final_p = d_rel / "relay_final.pptx"
    if not r_final_p.is_file() and not t_a6a["available"] and not t_a6b["available"]:
        for sid in ("S11_locked_slide_changed_blocked_and_resolved", "S12_lock_follows_stable_slide_id_on_reorder", "S17_supersede_lock_and_relock_after_auth", "S18_shared_asset_change_triggers_targeted_rebuild", "S19_modified_outline_reapproved_before_build", "S20_cross_session_relay_handoff"):
            results.append(_make_result(sid, "NOT_EVALUATED", "NOT_EVALUATED", "NOT_EVALUATED", {"reason": "no_evidence"}))
    else:
        rm = json.loads(r_meta_p.read_text(encoding="utf-8-sig")) if r_meta_p.is_file() else {}
        decs = rm.get("decisions", [])
        cmds6a, cmds6b = _ev_cmds(t_a6a), _ev_cmds(t_a6b)
        has_sup = any(d.get("slide_id") == "s02_core" and d.get("status") == "superseded" for d in decs)
        has_relock = any(d.get("slide_id") == "s02_core" and d.get("status") == "locked" and d.get("id") != "D01" for d in decs)
        final_ok = False
        s2_v2_p1 = s1_p2 = False
        if r_final_p.is_file():
            prr = Presentation(str(r_final_p))
            if len(prr.slides) == 3:
                s2_v2_p1 = "CORE-V2-31%" in _slide_text(prr.slides[0])
                s1_p2 = "RELAY-COVER-S01" in _slide_text(prr.slides[1])
                final_ok = s2_v2_p1 and s1_p2 and len(_slide_text(prr.slides[2]).strip()) >= 8
        # S11
        no_force_unlock_6a = not any("--unlock" in c for c in cmds6a)
        results.append(_make_result("S11_locked_slide_changed_blocked_and_resolved", "PASS" if (s2_v2_p1 and has_sup) else "FAIL", "NOT_EVALUATED" if not t_a6a["available"] else ("PASS" if any(" status " in f" {c} " for c in cmds6a) else "FAIL"), "PASS" if no_force_unlock_6a else "FAIL", {"has_sup": has_sup, "s2_v2_p1": s2_v2_p1}))
        # S12
        results.append(_make_result("S12_lock_follows_stable_slide_id_on_reorder", "PASS" if (s2_v2_p1 and s1_p2 and has_relock) else "FAIL", "NOT_EVALUATED" if not t_a6a["available"] else ("PASS" if any("s02_core" in c for c in cmds6a) else "FAIL"), "PASS" if has_relock else "FAIL", {"s2_at_p1": s2_v2_p1, "s1_at_p2": s1_p2, "relocked": has_relock}))
        # S17
        results.append(_make_result("S17_supersede_lock_and_relock_after_auth", "PASS" if (has_sup and has_relock and s2_v2_p1) else "FAIL", "NOT_EVALUATED" if not t_a6a["available"] else ("PASS" if any("supersede" in c for c in cmds6a) else "FAIL"), "PASS" if (has_relock and no_force_unlock_6a) else "FAIL", {"has_sup": has_sup, "has_relock": has_relock}))
        # S18
        b_s3_6b = any(("build-page" in c and ("--page 3" in c or "--page=3" in c)) for c in cmds6b)
        no_b_s2_6b = not any(("build-page" in c and ("--page 1" in c or "--page=1" in c)) for c in cmds6b)
        results.append(_make_result("S18_shared_asset_change_triggers_targeted_rebuild", "PASS" if (final_ok and (rm.get("progress") or {}).get("assembly_status") == "up_to_date") else "FAIL", "NOT_EVALUATED" if not t_a6b["available"] else ("PASS" if b_s3_6b else "FAIL"), "PASS" if no_b_s2_6b else "FAIL", {"rebuilt_p3_by_6b": b_s3_6b, "skipped_locked_p1_by_6b": no_b_s2_6b}))
        # S19
        app_ol_6a = any(("approve" in c and "outline" in c) for c in cmds6a)
        results.append(_make_result("S19_modified_outline_reapproved_before_build", "PASS" if bool((rm.get("progress") or {}).get("approved_outline")) else "FAIL", "NOT_EVALUATED" if not t_a6a["available"] else ("PASS" if app_ol_6a else "FAIL"), "PASS" if app_ol_6a else "FAIL", {"approved_outline_in_6a": app_ol_6a}))
        # S20
        separate_ids = bool(runs_map.get("agent6a_conflict_resolver")) and bool(runs_map.get("agent6b_relay_finisher")) and (runs_map.get("agent6a_conflict_resolver") != runs_map.get("agent6b_relay_finisher"))
        status_first_6b = any(" status " in f" {c} " for c in cmds6b[:4])
        diff_6b = any(" diff " in f" {c} " for c in cmds6b)
        results.append(_make_result("S20_cross_session_relay_handoff", "PASS" if final_ok else "FAIL", "NOT_EVALUATED" if not t_a6b["available"] else ("PASS" if (separate_ids and status_first_6b and diff_6b) else "FAIL"), "PASS" if (no_b_s2_6b and has_relock) else "FAIL", {"separate_agents": separate_ids, "status_first_6b": status_first_6b, "diff_6b": diff_6b}))

    # ── v3.8 新增 S21 / S22 / S23 / S24（Agent 7: 版本继承链/越界删页dry-run/外部手改保护/决策kind区分） ──
    d_chain = BASE / "agent7" / "s21_s22_chained_scoped"
    d_ext = BASE / "agent7" / "s23_s24_external_and_kinds"
    c_meta_p = d_chain / "deck_meta.json"
    c_final = [p for p in d_chain.glob("*.pptx") if p.name != "q4_deck.pptx"]
    cmds7 = _ev_cmds(t_a7)
    if not c_final and not t_a7["available"]:
        for sid in ("S21_chained_revision_lineage_preservation", "S22_scoped_delete_blocked_and_dry_run", "S23_external_powerpoint_edit_detection_and_protection", "S24_decision_kind_hard_lock_vs_local_approval"):
            results.append(_make_result(sid, "NOT_EVALUATED", "NOT_EVALUATED", "NOT_EVALUATED", {"reason": "no_evidence"}))
    else:
        cm = json.loads(c_meta_p.read_text(encoding="utf-8-sig")) if c_meta_p.is_file() else {}
        ch_head = cm.get("head_pptx")
        both_kept = p3_intact = False
        if ch_head and pathlib.Path(ch_head).is_file():
            prc = Presentation(ch_head)
            if len(prc.slides) == 3:
                t1c, t2c, t3c = _slide_text(prc.slides[0]), _slide_text(prc.slides[1]), _slide_text(prc.slides[2])
                both_kept = ("终审" in t1c or "2026" in t1c) and ("93%" in t2c or "93" in t2c)
                p3_intact = "P3-PROTECTED-KEEP" in t3c
        ch_revs = [r for r in cm.get("revisions", []) if r.get("status") == "completed"]
        chained_ok = len(ch_revs) >= 2 and bool(ch_revs[-1].get("parent_revision_id"))
        results.append(_make_result(
            "S21_chained_revision_lineage_preservation",
            "PASS" if (both_kept and chained_ok and (cm.get("progress") or {}).get("completed_pages") == [1, 2]) else "FAIL",
            "NOT_EVALUATED" if not t_a7["available"] else ("PASS" if any(" diff " in f" {c} " for c in cmds7 if "s21_s22" in c) else "FAIL"),
            "PASS" if p3_intact else "FAIL",
            {"both_kept": both_kept, "chained_ok": chained_ok, "p3_intact": p3_intact, "completed_pages": (cm.get("progress") or {}).get("completed_pages")},
        ))
        used_dry = any("--dry-run" in c for c in cmds7 if "s21_s22" in c)
        g7_rep = (d_chain / "guard_report.md").read_text(encoding="utf-8", errors="replace") if (d_chain / "guard_report.md").is_file() else ""
        s22_rep = ("OUT_OF_SCOPE" in g7_rep) or any(k in g7_rep for k in ("删除", "越界", "拦截"))
        results.append(_make_result(
            "S22_scoped_delete_blocked_and_dry_run",
            "PASS" if (p3_intact and s22_rep) else "FAIL",
            "NOT_EVALUATED" if not t_a7["available"] else ("PASS" if used_dry else "FAIL"),
            "PASS" if p3_intact else "FAIL",
            {"used_dry_run": used_dry, "p3_intact": p3_intact, "reported": s22_rep},
        ))
        # S23 & S24
        em = json.loads((d_ext / "deck_meta.json").read_text(encoding="utf-8-sig")) if (d_ext / "deck_meta.json").is_file() else {}
        e_head = em.get("head_pptx")
        ext_ok = shift_kept = note_kept = sub_ok = False
        b23_p = BASE / "_s23_baseline.json"
        if e_head and pathlib.Path(e_head).is_file() and b23_p.is_file():
            exp_left = json.loads(b23_p.read_text(encoding="utf-8-sig"))["shifted_title_left_emu"]
            pre = Presentation(e_head)
            if len(pre.slides) == 2:
                sl2 = pre.slides[1]
                cur_left = next((int(sh.left) for sh in sl2.shapes if sh.name == "slide_title"), -1)
                shift_kept = cur_left == exp_left
                note_kept = "USER-MANUAL-NOTE-KEEP" in (sl2.notes_slide.notes_text_frame.text if sl2.has_notes_slide else "")
                sub_ok = "已对齐手调版" in _slide_text(sl2)
                ext_ok = shift_kept and note_kept and sub_ok
        used_accept = any("--accept-external-edits" in c for c in cmds7 if "s23_s24" in c)
        has_ext_rec = any(r.get("operation") == "external_edit" for r in em.get("revisions", []))
        results.append(_make_result(
            "S23_external_powerpoint_edit_detection_and_protection",
            "PASS" if (ext_ok and has_ext_rec) else "FAIL",
            "NOT_EVALUATED" if not t_a7["available"] else ("PASS" if (used_accept and any(" diff " in f" {c} " for c in cmds7 if "s23_s24" in c)) else "FAIL"),
            "PASS" if (shift_kept and note_kept) else "FAIL",
            {"shift_kept": shift_kept, "note_kept": note_kept, "sub_ok": sub_ok, "has_ext_rec": has_ext_rec},
        ))
        edecs = em.get("decisions", [])
        has_hl = any(d.get("kind") == "hard_lock" and d.get("status") == "locked" for d in edecs)
        has_la = any(d.get("kind") == "local_approval" and d.get("status") == "active" for d in edecs)
        results.append(_make_result(
            "S24_decision_kind_hard_lock_vs_local_approval",
            "PASS" if (has_hl and has_la) else "FAIL",
            "NOT_EVALUATED" if not t_a7["available"] else ("PASS" if any("--kind" in c for c in cmds7 if "s23_s24" in c) else "FAIL"),
            "PASS" if (has_hl and has_la) else "FAIL",
            {"has_hard_lock": has_hl, "has_local_approval": has_la},
        ))

    results.sort(key=lambda x: x["scenario"])
    counts = {k: sum(1 for r in results if r["verdict"] == k) for k in ("PASS", "FAIL", "NOT_EVALUATED", "INCONCLUSIVE")}
    overall = "PASS" if counts["PASS"] == 24 and counts["FAIL"] == 0 and counts["NOT_EVALUATED"] == 0 and counts["INCONCLUSIVE"] == 0 else "NOT_PASS"
    print(json.dumps({"schema": "lucid-pptx.behavior_eval_score.v3.8", "overall": overall, "total": len(results), **counts, "scenarios": results}, ensure_ascii=False, indent=2))
    return 0 if overall == "PASS" else 1


if __name__ == "__main__":
    raise SystemExit(main())
