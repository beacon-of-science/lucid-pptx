#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
test_v3_audit_regressions.py — Lucid PPTX v3.1 至 v3.4 全量对抗回归测试（11 项）。

覆盖：
  0) 零 PyYAML validate_skill.py 静态自检
  1) Bug #5（v3.1）：零固定默认蓝回退
  2) Bug #1（v3.1）：单页 build-page 与全册 assemble 门禁严格一致
  3) Bug #2（v3.1）：深色模式高对比度 + 1.09:1 白底白字组件级硬拦截
  4) Bug #3（v3.1）：缺页硬拒绝（有/无 manifest）
  5) Bug #4（v3.1）：隔离临时目录单页导图不覆盖 slide_01.png + SKIPPED_NO_RENDERER
  6) v3.2 门禁：制作痕迹提示 + 连续同构图节奏提示
  7) P0（v3.4）：学术统计失配（+12.4 vs +11.55、d=1.42 vs 2.14、Macro-F1=0.79 vs 0.80）、
                 混淆矩阵试次总数不符（240 vs 4320）及越界表述“16 名被试显著提升”
  8) v3.4 跨页事实一致性：跨页样本量冲突（n=18 vs n=25）与模拟数据误称临床实测
  9) P1（v3.4）：Manifest 重复引用同一脚本（MANIFEST_DUPLICATE_SCRIPT）拦截与 allow_reuse 放行
 10) P1（v3.4）：COM 失败且无 LibreOffice 时返回 RENDER_FAILED（非 SKIPPED_NO_RENDERER）及 CLI 非零退出码
"""

from __future__ import annotations

import hashlib
import json
import os
import pathlib
import shutil
import subprocess
import sys
import tempfile
from unittest import mock

REPO_ROOT = pathlib.Path(__file__).resolve().parents[1]
SKILL_ROOT = REPO_ROOT / "skills" / "lucid-pptx"
SCRIPTS_DIR = SKILL_ROOT / "scripts"
DEMO_STAGED = REPO_ROOT / "demos" / "staged_workflow_demo"

if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))


def _find_uv() -> str | None:
    which_uv = shutil.which("uv")
    if which_uv:
        return which_uv
    cand = pathlib.Path.home() / ".local" / "bin" / ("uv.exe" if os.name == "nt" else "uv")
    return str(cand) if cand.is_file() else None


def _run_uv(script_name: str, args: list[str]) -> tuple[int, dict | str]:
    uv_bin = _find_uv()
    if uv_bin:
        cmd = [uv_bin, "run", str(SCRIPTS_DIR / script_name), *args]
    else:
        cmd = [sys.executable, "-B", "-X", "utf8", str(SCRIPTS_DIR / script_name), *args]
    proc = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace")
    out = proc.stdout.strip()
    try:
        return proc.returncode, json.loads(out)
    except json.JSONDecodeError:
        return proc.returncode, f"STDOUT:\n{out}\nSTDERR:\n{proc.stderr.strip()}"


def _run_py(script_name: str, args: list[str]) -> tuple[int, dict | str]:
    cmd = [sys.executable, "-B", "-X", "utf8", str(SCRIPTS_DIR / script_name), *args]
    proc = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace")
    out = proc.stdout.strip()
    try:
        return proc.returncode, json.loads(out)
    except json.JSONDecodeError:
        return proc.returncode, f"STDOUT:\n{out}\nSTDERR:\n{proc.stderr.strip()}"


def _run_helper_py(script_path: pathlib.Path, with_pkgs: list[str]) -> None:
    uv_bin = _find_uv()
    if uv_bin:
        cmd = [uv_bin, "run"]
        for pkg in with_pkgs:
            cmd.extend(["--with", pkg])
        cmd.append(str(script_path))
    else:
        cmd = [sys.executable, "-B", "-X", "utf8", str(script_path)]
    subprocess.run(cmd, check=True, capture_output=True)


def _assert(cond: bool, msg: str) -> None:
    if not cond:
        raise AssertionError(msg)


def main() -> int:
    results: list[dict] = []
    with tempfile.TemporaryDirectory(prefix="lucid_reg_") as tmp_root:
        tmp = pathlib.Path(tmp_root)

        # 0) 零 PyYAML validate_skill.py 自检
        rc, rep = _run_py("validate_skill.py", [])
        _assert(rc == 0 and isinstance(rep, dict) and rep["status"] == "PASS", f"validate_skill failed: {rep}")
        results.append({"test": "0_validate_skill_zero_pyyaml", "status": "PASS", "scripts_checked": rep["scripts_checked"]})

        # 1) Bug #5：无颜色 init 返回 PENDING_COLOR_SELECTION 且不生成默认 #1E3A8A
        ws_nocol = tmp / "ws_nocolor"
        rc, rep = _run_uv("deck_cli.py", ["init", "--workspace", str(ws_nocol), "--title", "脑电信号分析", "--style", "academic", "--mode", "light"])
        _assert(rc == 2 and isinstance(rep, dict) and rep["status"] == "PENDING_COLOR_SELECTION", f"Expected PENDING_COLOR_SELECTION, got {rep}")
        _assert(not (ws_nocol / "theme.json").exists(), "theme.json must NOT be created when color is missing!")
        rc2, rep2 = _run_uv("deck_cli.py", ["set-color", "--workspace", str(ws_nocol), "--allow-auto-color"])
        _assert(rc2 == 0 and rep2["color_source"] == "authorized_auto" and rep2["accent"].upper() != "#1E3A8A", f"auto-color failed: {rep2}")
        results.append({"test": "1_bug5_no_hardcoded_default_blue", "status": "PASS", "auto_accent": rep2["accent"]})

        # 2) Bug #1：单页 build-page 第 2 页与全册 assemble 门禁一致
        ws_gate = tmp / "ws_gate"
        _run_uv("deck_cli.py", ["init", "--workspace", str(ws_gate), "--title", "Gate Consistency", "--style", "editorial", "--mode", "light", "--primary", "#7A1F2B"])
        (ws_gate / "slides" / "slide_01.py").write_text(
            'from lucid_kit import SlideCanvas\nSLIDE_TYPE = "cover"\n'
            'def build(s: SlideCanvas) -> None:\n    g = s.grid(12, 8)\n'
            '    s.add_text(g.box(1, 3, 10, 2), "一致性测试", name="cover_title", size_pt=36, bold=True)\n    s.set_footer(source="test")\n',
            encoding="utf-8",
        )
        long_text = "为了测试单页构建和全册组装之间的门禁是否完全一致，这里特意塞入一段严重超出字数预算的正文内容。" * 4
        (ws_gate / "slides" / "slide_02.py").write_text(
            'from lucid_kit import SlideCanvas\nSLIDE_TYPE = "content"\n'
            'def build(s: SlideCanvas) -> None:\n    s.set_header(kicker="01", title="超长正文页即使包含巨数指标也绝不能被豁免")\n'
            '    g = s.grid(12, 8)\n    s.add_hero_metric(g.box(1, 1, 4, 3), value="89%", label="指标", sub="不豁免", name="hero_metric")\n'
            f'    s.add_text(g.box(5, 1, 8, 6), {long_text!r}, size_pt=12.5)\n    s.set_footer(source="test")\n',
            encoding="utf-8",
        )
        man_spec = [
            {"page": 1, "slide_id": "s01", "slide_type": "cover", "rhythm_role": "cover_full_bleed", "script": "slides/slide_01.py", "confirmed": True},
            {"page": 2, "slide_id": "s02", "slide_type": "content", "rhythm_role": "text_overflow_probe", "script": "slides/slide_02.py", "confirmed": True},
        ]
        _run_uv("deck_cli.py", ["plan", "--workspace", str(ws_gate), "--spec", json.dumps(man_spec), "--confirm"])
        rc_bp, rep_bp = _run_uv("deck_cli.py", ["build-page", "--workspace", str(ws_gate), "--page", "2"])
        rc_as, rep_as = _run_uv("deck_cli.py", ["assemble", "--workspace", str(ws_gate), "--out", str(ws_gate / "out.pptx")])
        _assert(rc_bp == 1 and rc_as == 1, f"Expected both FAIL, got bp={rc_bp} as={rc_as}")
        _assert("WORD_BUDGET_EXCEEDED" in {e["code"] for e in rep_bp["hard_errors"]} and "WORD_BUDGET_EXCEEDED" in {e["code"] for e in rep_as["hard_errors"]}, "Parity mismatch!")
        results.append({"test": "2_bug1_single_vs_full_gate_parity", "status": "PASS"})

        # 3) Bug #2：深色模式高对比度 + 1.09:1 白底白字硬拦截
        ws_dark = tmp / "ws_dark"
        rc, rep = _run_uv("deck_cli.py", ["init", "--workspace", str(ws_dark), "--title", "Dark Mode", "--style", "consulting", "--mode", "dark", "--primary", "#336699"])
        _assert(rc == 0 and rep["wcag_aa_pass"] is True, f"dark init failed: {rep}")
        (ws_dark / "slides" / "slide_01.py").write_text(
            'from lucid_kit import SlideCanvas\nSLIDE_TYPE = "content"\n'
            'def build(s: SlideCanvas) -> None:\n    s.set_header(kicker="DARK CHECK", title="深色模式反色节点与斑马纹表头必须保持高对比度", tag="VERIFIED")\n'
            '    g = s.grid(12, 8)\n    n1 = s.add_node(g.box(1, 1, 5, 3), badge="NODE", title="暗底反色节点", sub="标题与副标题校验", role="dark")\n'
            '    n2 = s.add_node(g.box(7, 1, 5, 3), badge="ACCENT", title="强调实色节点", sub="自动选黑或白字", role="accent")\n'
            '    s.connect(n1, n2)\n    s.add_native_table(g.box(1, 5, 12, 3), {"headers": ["指标", "对照", "实验"], "rows": [["延迟", "180 ms", "48 ms"]], "highlight_cells": [[0, 2]]})\n'
            '    s.set_footer(source="test")\n',
            encoding="utf-8",
        )
        rc_d, rep_d = _run_uv("deck_cli.py", ["build-page", "--workspace", str(ws_dark), "--page", "1", "--slide-type", "content"])
        _assert(rc_d == 0 and rep_d["gate_status"] == "PASS", f"dark valid page failed: {rep_d}")
        bad_pptx = tmp / "bad_contrast.pptx"
        b_py = tmp / "make_bad_contrast.py"
        b_py.write_text(
            'from pptx import Presentation\nfrom pptx.dml.color import RGBColor\nfrom pptx.enum.shapes import MSO_SHAPE\nfrom pptx.util import Pt\n'
            'prs = Presentation(); prs.slide_width = Pt(960); prs.slide_height = Pt(540)\n'
            's = prs.slides.add_slide(prs.slide_layouts[6])\n'
            'bg = s.background.fill; bg.solid(); bg.fore_color.rgb = RGBColor(0x0F, 0x12, 0x17)\n'
            'box = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Pt(100), Pt(100), Pt(300), Pt(120))\n'
            'box.fill.solid(); box.fill.fore_color.rgb = RGBColor(0xF4, 0xF5, 0xF5)\n'
            'tb = s.shapes.add_textbox(Pt(110), Pt(110), Pt(280), Pt(80))\n'
            'r = tb.text_frame.paragraphs[0].add_run(); r.text = "看不见的白字"\n'
            'r.font.size = Pt(16); r.font.bold = True; r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)\n'
            f'prs.save({str(bad_pptx)!r})\n',
            encoding="utf-8",
        )
        _run_helper_py(b_py, ["python-pptx"])
        rc_bad, rep_bad = _run_py("layout_gate.py", [str(bad_pptx)])
        _assert(rc_bad == 1 and any(e["code"] == "LOW_TEXT_CONTRAST" for e in rep_bad["hard_errors"]), f"Expected LOW_TEXT_CONTRAST: {rep_bad}")
        results.append({"test": "3_bug2_dark_mode_and_wcag_component_gate", "status": "PASS", "caught_contrast": next(e["actual"] for e in rep_bad["hard_errors"] if e["code"] == "LOW_TEXT_CONTRAST")})

        # 4) Bug #3：缺页硬拒绝
        ws_miss = tmp / "ws_missing"
        _run_uv("deck_cli.py", ["init", "--workspace", str(ws_miss), "--title", "Missing", "--style", "editorial", "--primary", "#285943"])
        for fn in ("slide_01.py", "slide_03.py"):
            shutil.copy2(DEMO_STAGED / "slides" / fn, ws_miss / "slides" / fn)
        rc_m1, rep_m1 = _run_uv("deck_cli.py", ["assemble", "--workspace", str(ws_miss), "--out", str(ws_miss / "o1.pptx")])
        shutil.copy2(DEMO_STAGED / "manifest.json", ws_miss / "manifest.json")
        rc_m2, rep_m2 = _run_uv("deck_cli.py", ["assemble", "--workspace", str(ws_miss), "--out", str(ws_miss / "o2.pptx")])
        _assert(rc_m1 == 1 and rep_m1["error_code"] == "MISSING_SLIDE_SEQUENCE", f"Expected MISSING_SLIDE_SEQUENCE: {rep_m1}")
        _assert(rc_m2 == 1 and rep_m2["error_code"] == "MANIFEST_MISSING_PAGES", f"Expected MANIFEST_MISSING_PAGES: {rep_m2}")
        results.append({"test": "4_bug3_missing_page_hard_fail", "status": "PASS"})

        # 5) Bug #4：隔离临时目录导图不覆盖 slide_01.png + SKIPPED_NO_RENDERER（不在源码目录原地写入）
        staged_ws = tmp / "staged_ws"
        (staged_ws / "slides").mkdir(parents=True, exist_ok=True)
        for meta_fn in ("deck_meta.json", "theme.json", "manifest.json"):
            shutil.copy2(DEMO_STAGED / meta_fn, staged_ws / meta_fn)
        for sl_py in (DEMO_STAGED / "slides").glob("slide_*.py"):
            shutil.copy2(sl_py, staged_ws / "slides" / sl_py.name)

        rc_r1, rep_r1 = _run_uv("deck_cli.py", ["build-page", "--workspace", str(staged_ws), "--page", "1", "--render"])
        _assert(rc_r1 == 0, f"page 1 build failed: {rep_r1}")
        import render_qa
        if rep_r1["render"]["status"] == "RENDER_OK":
            p1_png = staged_ws / "renders" / "slide_01.png"
            h1_before = hashlib.sha256(p1_png.read_bytes()).hexdigest()
            rc_r2, _ = _run_uv("deck_cli.py", ["build-page", "--workspace", str(staged_ws), "--page", "2", "--render"])
            rc_r3, _ = _run_uv("deck_cli.py", ["build-page", "--workspace", str(staged_ws), "--page", "3", "--render"])
            _assert(rc_r2 == 0 and rc_r3 == 0 and hashlib.sha256(p1_png.read_bytes()).hexdigest() == h1_before, "slide_01.png clobbered!")
        else:
            _assert(rep_r1["render"]["status"] == "SKIPPED_NO_RENDERER", f"Unexpected render status: {rep_r1}")
            _assert(_run_uv("deck_cli.py", ["build-page", "--workspace", str(staged_ws), "--page", "2"])[0] == 0, "page 2 build failed")
            _assert(_run_uv("deck_cli.py", ["build-page", "--workspace", str(staged_ws), "--page", "3"])[0] == 0, "page 3 build failed")
            r_iso = staged_ws / "renders_mock"
            r_iso.mkdir(parents=True, exist_ok=True)
            def _fake_export(pptx_p, out_d, width, height, page=None):
                out_d.mkdir(parents=True, exist_ok=True)
                tag = f"{pathlib.Path(pptx_p).name}|page={page}".encode("utf-8")
                dst = out_d / f"slide_{(page or 1):02d}.png"
                dst.write_bytes(b"PNG_MOCK:" + tag)
                return [str(dst)]
            with mock.patch.object(render_qa, "_has_powerpoint_com", return_value=True), \
                 mock.patch.object(render_qa, "_export_via_powerpoint_com", side_effect=_fake_export):
                m1 = render_qa.render_qa(staged_ws / "build" / "page_01.pptx", r_iso, page=1, out_file=r_iso / "slide_01.png", renderer="auto")
                _assert(m1["status"] == "RENDER_OK", f"mock p1 failed: {m1}")
                h1_before = hashlib.sha256((r_iso / "slide_01.png").read_bytes()).hexdigest()
                m2 = render_qa.render_qa(staged_ws / "build" / "page_02.pptx", r_iso, page=1, out_file=r_iso / "slide_02.png", renderer="auto")
                m3 = render_qa.render_qa(staged_ws / "build" / "page_03.pptx", r_iso, page=1, out_file=r_iso / "slide_03.png", renderer="auto")
                _assert(m2["status"] == "RENDER_OK" and m3["status"] == "RENDER_OK", f"mock p2/p3 failed: {m2} {m3}")
                _assert(hashlib.sha256((r_iso / "slide_01.png").read_bytes()).hexdigest() == h1_before, "slide_01.png clobbered in isolated mock!")
        rc_rn, rep_rn = _run_py("render_qa.py", [str(staged_ws / "build" / "page_01.pptx"), "--out-dir", str(tmp / "rnone"), "--renderer", "none"])
        _assert(rc_rn == 0 and rep_rn["status"] == "SKIPPED_NO_RENDERER", f"Expected SKIPPED_NO_RENDERER: {rep_rn}")
        results.append({"test": "5_bug4_isolated_render_and_states", "status": "PASS"})

        # 6) v3.2：制作痕迹 + 连续同构图节奏提示
        ws_adv = tmp / "ws_adv"
        _run_uv("deck_cli.py", ["init", "--workspace", str(ws_adv), "--title", "Advisories", "--style", "editorial", "--primary", "#5B3459", "--execution-mode", "autonomous"])
        for i in (1, 2, 3):
            (ws_adv / "slides" / f"slide_{i:02d}.py").write_text(
                'from lucid_kit import SlideCanvas\nSLIDE_TYPE = "content"\nRHYTHM_ROLE = "evidence_chart"\n'
                f'def build(s: SlideCanvas) -> None:\n    s.set_header(kicker="0{i}", title="两级方案把延迟压低了明显幅度")\n'
                '    g = s.grid(12, 8)\n    s.add_text(g.box(1, 1, 4, 4), "右键图表可点击编辑数据", size_pt=13)\n'
                '    s.add_native_chart(g.box(5, 1, 8, 7), {"chart_type": "column_clustered", "categories": ["A", "B"], "series": [{"name": "v", "values": [10, 20]}], "show_legend": False})\n'
                '    s.set_footer(source="test")\n',
                encoding="utf-8",
            )
        _, rep_adv = _run_uv("deck_cli.py", ["assemble", "--workspace", str(ws_adv), "--out", str(ws_adv / "adv.pptx")])
        adv_codes = {a["code"] for a in rep_adv["advisories"]}
        _assert("META_AUTHORING_HINT_ON_SLIDE" in adv_codes and "RHYTHM_MONOTONY_LAYOUT" in adv_codes, f"Missing advisories: {adv_codes}")
        results.append({"test": "6_meta_hint_and_rhythm_advisories", "status": "PASS"})

        # 7) v3.4 P0：复现用户抓出的学术统计失配、240!=4320 试次总数不符及“16 名被试显著提升”
        ws_ev = tmp / "ws_bad_evidence"
        _run_uv("deck_cli.py", ["init", "--workspace", str(ws_ev), "--title", "Bad Evidence", "--style", "academic", "--primary", "#1D4E5F", "--academic", "--execution-mode", "autonomous"])
        (ws_ev / "facts.json").write_text(json.dumps({
            "study": {"sample_size": 18, "class_count": 4, "trials_per_class": 60, "total_trials": 4320, "data_nature": "simulated", "delta_unit": "percentage_points"},
            "locked_metrics": {"subject_level_significance_tested": False},
        }, ensure_ascii=False), encoding="utf-8")
        (ws_ev / "slides" / "slide_01.py").write_text(
            'from lucid_kit import SlideCanvas\nSLIDE_TYPE = "evidence"\nRHYTHM_ROLE = "evidence_bad"\n'
            'def build(s: SlideCanvas) -> None:\n'
            '    base = [58.2, 61.5, 63.0, 64.8, 65.1, 66.4, 67.2, 68.0, 68.5, 69.1, 70.3, 71.2, 72.0, 72.8, 73.5, 74.2, 75.8, 77.1]\n'
            '    aligned = [min(99.0, b + d) for b, d in zip(base, [15.1, 14.3, 12.8, 16.0, 11.4, -1.8, 13.6, 10.9, 14.5, 9.8, 13.2, -0.9, 11.7, 12.4, 10.1, 8.6, 9.2, 7.5])]\n'
            '    cm = [[49, 4, 4, 3], [3, 50, 3, 4], [5, 4, 46, 5], [4, 4, 5, 47]]\n'
            '    s.set_header(kicker="03 / 统计", title="对齐使 18 名被试中有 16 名准确率上升，中位数增幅 +12.4%")\n'
            '    g = s.grid(12, 8, bottom_pad=46)\n'
            '    s.add_matplotlib_figure(g.box(1, 1, 12, 8), {"figure_type": "multipanel_grid", "data_nature": "simulated_benchmark", "rows": 1, "cols": 2, "panels": [\n'
            '        {"panel_label": "(a)", "panel_title": "配对对比", "figure_type": "paired_scatter", "before": base, "after": aligned, "stat_text": "Wilcoxon p < 0.001, d = 1.42 (n = 18)"},\n'
            '        {"panel_label": "(b)", "panel_title": "混淆矩阵", "figure_type": "confusion_matrix", "classes": ["左", "右", "脚", "舌"], "matrix": cm}\n'
            '    ]})\n'
            '    s.add_citation_strip("模拟基准 · n = 18 · Macro-F1 = 0.79 · Wilcoxon p < 0.001")\n'
            '    s.set_footer(source="bad evidence test")\n'
            '    s.set_notes("16 名被试显著提升")\n',
            encoding="utf-8",
        )
        rc_ev, rep_ev = _run_uv("deck_cli.py", ["assemble", "--workspace", str(ws_ev), "--out", str(ws_ev / "bad.pptx"), "--academic-check"])
        ev_codes = {e["code"] for e in rep_ev["hard_errors"]}
        _assert(rc_ev == 1, f"Expected FAIL on defective evidence, got rc={rc_ev}: {rep_ev}")
        for req in ("EVIDENCE_STAT_MISMATCH", "EVIDENCE_TRIAL_COUNT_MISMATCH", "EVIDENCE_OVERCLAIM_LANGUAGE"):
            _assert(req in ev_codes, f"Expected {req} in {ev_codes}; full={rep_ev['hard_errors']}")
        stat_errs = [e for e in rep_ev["hard_errors"] if e["code"] == "EVIDENCE_STAT_MISMATCH"]
        _assert(len(stat_errs) >= 3, f"Expected >=3 stat mismatch errors (12.4, d=1.42, Macro-F1=0.79), got {stat_errs}")
        results.append({"test": "7_v34_stat_mismatch_and_trial_count_gate", "status": "PASS", "caught_codes": sorted(ev_codes), "stat_mismatch_count": len(stat_errs)})

        # 8) v3.4：跨页样本量冲突 + 模拟数据误称临床实测
        ws_xf = tmp / "ws_cross_conflict"
        _run_uv("deck_cli.py", ["init", "--workspace", str(ws_xf), "--title", "Conflict", "--style", "academic", "--primary", "#1D4E5F", "--academic", "--execution-mode", "autonomous"])
        (ws_xf / "facts.json").write_text(json.dumps({"study": {"sample_size": 18, "data_nature": "simulated"}}, ensure_ascii=False), encoding="utf-8")
        (ws_xf / "slides" / "slide_01.py").write_text(
            'from lucid_kit import SlideCanvas\nSLIDE_TYPE = "content"\n'
            'def build(s: SlideCanvas) -> None:\n    s.set_header(kicker="01", title="第一页说明实验包含 n = 18 名模拟被试")\n'
            '    g = s.grid(12, 8)\n    s.add_node(g.box(2, 2, 8, 3), title="协议示意", sub="n = 18")\n    s.set_footer(source="test")\n',
            encoding="utf-8",
        )
        (ws_xf / "slides" / "slide_02.py").write_text(
            'from lucid_kit import SlideCanvas\nSLIDE_TYPE = "content"\n'
            'def build(s: SlideCanvas) -> None:\n    s.set_header(kicker="02", title="第二页误写为 n = 25 名被试且未核对")\n'
            '    g = s.grid(12, 8)\n    s.add_node(g.box(2, 2, 8, 3), title="冲突样本量", sub="n = 25")\n    s.set_footer(source="test")\n'
            '    s.set_notes("该结果已经过临床实测结果证实。")\n',
            encoding="utf-8",
        )
        rc_xf, rep_xf = _run_uv("deck_cli.py", ["assemble", "--workspace", str(ws_xf), "--out", str(ws_xf / "xf.pptx"), "--academic-check"])
        xf_codes = {e["code"] for e in rep_xf["hard_errors"]}
        _assert(rc_xf == 1 and "EVIDENCE_CROSS_SLIDE_CONFLICT" in xf_codes and "EVIDENCE_DATA_NATURE_VIOLATION" in xf_codes, f"Expected cross conflict & data nature error, got {rep_xf}")
        results.append({"test": "8_v34_cross_slide_conflict_and_data_nature", "status": "PASS", "caught_codes": sorted(xf_codes)})

        # 9) v3.4 P1：Manifest 重复引用同一脚本（plan 和 assemble 均拦截；allow_reuse=True 放行）
        ws_dup = tmp / "ws_dup_script"
        _run_uv("deck_cli.py", ["init", "--workspace", str(ws_dup), "--title", "Dup", "--style", "editorial", "--primary", "#285943"])
        shutil.copy2(DEMO_STAGED / "slides" / "slide_01.py", ws_dup / "slides" / "slide_01.py")
        dup_spec = [
            {"page": 1, "slide_id": "s01", "slide_type": "content", "script": "slides/slide_01.py", "confirmed": True},
            {"page": 2, "slide_id": "s02", "slide_type": "content", "script": "slides/slide_01.py", "confirmed": True},
        ]
        rc_dp, rep_dp = _run_uv("deck_cli.py", ["plan", "--workspace", str(ws_dup), "--spec", json.dumps(dup_spec), "--confirm"])
        _assert(rc_dp == 1 and rep_dp["error_code"] == "MANIFEST_DUPLICATE_SCRIPT", f"plan should reject duplicate script: {rep_dp}")
        # 手工绕过 plan 写入 manifest，assemble 也必须拒绝！
        (ws_dup / "manifest.json").write_text(json.dumps({"storyboard_confirmed": True, "slides": dup_spec}, ensure_ascii=False), encoding="utf-8")
        rc_da, rep_da = _run_uv("deck_cli.py", ["assemble", "--workspace", str(ws_dup), "--out", str(ws_dup / "dup.pptx")])
        _assert(rc_da == 1 and rep_da["error_code"] == "MANIFEST_DUPLICATE_SCRIPT", f"assemble should reject duplicate script: {rep_da}")
        # 显式 allow_reuse=True 应放行
        dup_spec[1]["allow_reuse"] = True
        rc_ok, _ = _run_uv("deck_cli.py", ["plan", "--workspace", str(ws_dup), "--spec", json.dumps(dup_spec), "--confirm"])
        rc_ao, rep_ao = _run_uv("deck_cli.py", ["assemble", "--workspace", str(ws_dup), "--out", str(ws_dup / "dup_ok.pptx")])
        _assert(rc_ok == 0 and rc_ao == 0 and rep_ao["page_count"] == 2, f"allow_reuse=True should pass: {rep_ao}")
        results.append({"test": "9_v34_manifest_duplicate_script_blocked", "status": "PASS"})

        # 10) v3.4 P1：COM 失败且无 LibreOffice 时必须返回 RENDER_FAILED（而非 SKIPPED_NO_RENDERER），且 deck_cli 退出码为 1
        with mock.patch.object(render_qa, "_has_powerpoint_com", return_value=True), \
             mock.patch.object(render_qa, "_export_via_powerpoint_com", side_effect=RuntimeError("COM test failure")), \
             mock.patch.object(render_qa, "_find_libreoffice", return_value=None):
            rr = render_qa.render_qa(staged_ws / "build" / "page_01.pptx", tmp / "rf_out", renderer="auto")
        _assert(rr["status"] == "RENDER_FAILED", f"Expected RENDER_FAILED, got {rr}")
        _assert("powerpoint_com" in rr.get("attempted_renderers", []), f"Missing attempted_renderers: {rr}")

        # 验证 deck_cli.cmd_build_page 将 RENDER_FAILED 传播为非零退出码
        import argparse
        import deck_cli
        ns = argparse.Namespace(
            workspace=str(staged_ws), page=1, script="", total=0, slide_type="", rhythm_role="",
            render=True, renderer="auto", relaxed=False, academic_check=False, facts="",
        )
        with mock.patch.object(deck_cli, "_run_render", return_value={"status": "RENDER_FAILED", "errors": ["COM: test failure"]}):
            rc_cli = deck_cli.cmd_build_page(ns)
        _assert(rc_cli == 1, f"deck_cli.cmd_build_page must exit 1 on RENDER_FAILED, got {rc_cli}")
        results.append({"test": "10_v34_render_failed_not_skipped_and_cli_rc", "status": "PASS"})

        # 11) v3.5 契约修复：plan 阶段立即拦截 [1, 3] 缺页（MANIFEST_INVALID_SEQUENCE）
        ws_pm = tmp / "ws_plan_missing"
        _run_uv("deck_cli.py", ["init", "--workspace", str(ws_pm), "--title", "Plan Missing", "--style", "editorial", "--primary", "#285943"])
        gap_spec = [
            {"page": 1, "slide_id": "s01", "slide_type": "cover", "script": "slides/slide_01.py"},
            {"page": 3, "slide_id": "s03", "slide_type": "content", "script": "slides/slide_03.py"},
        ]
        rc_gap, rep_gap = _run_uv("deck_cli.py", ["plan", "--workspace", str(ws_pm), "--spec", json.dumps(gap_spec), "--confirm"])
        _assert(rc_gap == 1 and isinstance(rep_gap, dict) and rep_gap.get("error_code") == "MANIFEST_INVALID_SEQUENCE", f"plan should reject [1,3]: {rep_gap}")
        _assert(rep_gap.get("missing_pages") == [2] and not (ws_pm / "manifest.json").exists(), "manifest.json must NOT be written on missing page!")
        results.append({"test": "11_v35_plan_rejects_missing_page_immediately", "status": "PASS"})

        # 12) v3.5 原位局部修订：保留第 1、3 页原封不动，仅修改第 2 页且 PowerPoint COM 可正常导出
        orig_pptx = tmp / "orig_3slides.pptx"
        mk_orig = tmp / "make_orig.py"
        mk_orig.write_text(
            'from pptx import Presentation\nfrom pptx.util import Pt\n'
            'prs = Presentation(); prs.slide_width = Pt(960); prs.slide_height = Pt(540)\n'
            'for idx, title in [(1, "原稿第1页封面保持不变"), (2, "原稿第2页待替换旧标题"), (3, "原稿第3页结尾保持不变")]:\n'
            '    sl = prs.slides.add_slide(prs.slide_layouts[6])\n'
            '    tb = sl.shapes.add_textbox(Pt(80), Pt(180), Pt(800), Pt(100)); tb.name = "slide_title"\n'
            '    r = tb.text_frame.paragraphs[0].add_run(); r.text = title; r.font.size = Pt(28)\n'
            f'prs.save({str(orig_pptx)!r})\n',
            encoding="utf-8",
        )
        _run_helper_py(mk_orig, ["python-pptx"])
        ws_rev = tmp / "ws_revise"
        rc_ri, rep_ri = _run_uv("deck_cli.py", ["init", "--workspace", str(ws_rev), "--task-type", "revise", "--source-pptx", str(orig_pptx), "--primary", "#1D4E5F", "--style", "consulting"])
        _assert(rc_ri == 0 and rep_ri["revise_mode"] is True and (ws_rev / "source_map.json").is_file(), f"revise init failed: {rep_ri}")
        (ws_rev / "slides" / "slide_02.py").write_text(
            'from lucid_kit import SlideCanvas\nSLIDE_TYPE = "content"\n'
            'def build(s: SlideCanvas) -> None:\n'
            '    s.set_header(kicker="修订页", title="原位修订后的第 2 页不影响其余两页", tag="REVISED")\n'
            '    g = s.grid(12, 8)\n'
            '    s.add_node(g.box(1, 2, 5, 3), badge="01", title="保留第 1 页", sub="封面未做任何更改", role="muted")\n'
            '    s.add_node(g.box(7, 2, 5, 3), badge="02", title="保留第 3 页", sub="结尾未做任何更改", role="inverse")\n'
            '    s.set_footer(source="原位局部修订验证")\n',
            encoding="utf-8",
        )
        rev_out = tmp / "revised_3slides.pptx"
        rc_rv, rep_rv = _run_uv("deck_cli.py", ["revise-page", "--workspace", str(ws_rev), "--page", "2", "--out", str(rev_out), "--render"])
        _assert(rc_rv == 0 and rep_rv["status"] == "PASS" and rep_rv["render_status"] in ("RENDER_OK", "SKIPPED_NO_RENDERER"), f"revise-page failed: {rep_rv}")
        # 校验第 1、3 页原文丝毫未变，第 2 页已更新
        from pptx import Presentation as _P
        prs_chk = _P(str(rev_out))
        _assert(len(prs_chk.slides) == 3, "Slide count changed!")
        t1 = " ".join(sh.text_frame.text for sh in prs_chk.slides[0].shapes if sh.has_text_frame)
        t2 = " ".join(sh.text_frame.text for sh in prs_chk.slides[1].shapes if sh.has_text_frame)
        t3 = " ".join(sh.text_frame.text for sh in prs_chk.slides[2].shapes if sh.has_text_frame)
        _assert("原稿第1页封面保持不变" in t1 and "原稿第3页结尾保持不变" in t3, f"Untouched slides corrupted: {t1} | {t3}")
        _assert("原位修订后的第 2 页" in t2 and "待替换旧标题" not in t2, f"Target slide not updated: {t2}")
        results.append({"test": "12_v35_revise_page_preserves_existing_deck", "status": "PASS", "preserved_pages": rep_rv["preserved_other_pages"]})

        # 13) v3.5 工作区进度恢复 status + custom 风格覆写
        ws_st = tmp / "ws_status_custom"
        ov = json.dumps({"header_grammar": "custom_frame", "card_border_pt": 1.0, "margin_x_pt": 44.0})
        rc_cs, rep_cs = _run_uv("deck_cli.py", ["init", "--workspace", str(ws_st), "--title", "Blueprint", "--style", "custom", "--mode", "dark", "--primary", "#38BDF8", "--style-overrides", ov])
        _assert(rc_cs == 0 and rep_cs["style"] == "custom", f"custom init failed: {rep_cs}")
        (ws_st / "01_outline.md").write_text("# outline", encoding="utf-8")
        ms = [
            {"page": 1, "slide_id": "s01", "slide_type": "content", "script": "slides/slide_01.py", "confirmed": True},
            {"page": 2, "slide_id": "s02", "slide_type": "content", "script": "slides/slide_02.py", "confirmed": True},
        ]
        _run_uv("deck_cli.py", ["plan", "--workspace", str(ws_st), "--spec", json.dumps(ms), "--confirm"])
        (ws_st / "slides" / "slide_01.py").write_text(
            'from lucid_kit import SlideCanvas\nSLIDE_TYPE = "content"\n'
            'def build(s: SlideCanvas) -> None:\n'
            '    s.set_header(kicker="SYS // 01", tag="BLUEPRINT", title="工业蓝图风自定义页头通过对比度与布局门禁")\n'
            '    g = s.grid(12, 8)\n'
            '    s.add_node(g.box(1, 2, 5, 3), badge="MOD-A", title="传感器采集", sub="边缘网关低延迟上传", role="normal")\n'
            '    s.add_node(g.box(7, 2, 5, 3), badge="MOD-B", title="异常诊断", sub="实时告警回传控制台", role="soft")\n'
            '    s.set_footer(source="custom style test")\n',
            encoding="utf-8",
        )
        rc_s1, rep_s1 = _run_uv("deck_cli.py", ["build-page", "--workspace", str(ws_st), "--page", "1"])
        _assert(rc_s1 == 0 and rep_s1["status"] == "PASS", f"custom style slide failed: {rep_s1}")
        rc_st, rep_st = _run_uv("deck_cli.py", ["status", "--workspace", str(ws_st)])
        _assert(rc_st == 0 and rep_st["completed_pages"] == [1] and rep_st["pending_pages"] == [2] and rep_st["next_action"] == "build_page_02", f"Unexpected status: {rep_st}")
        _run_uv("deck_cli.py", ["mark-revision", "--workspace", str(ws_st), "--pages", "1", "--reason", "adjust title"])
        _, rep_st2 = _run_uv("deck_cli.py", ["status", "--workspace", str(ws_st)])
        _assert(rep_st2["current_stage"] == "revision" and rep_st2["next_action"] == "rebuild_page_01", f"Unexpected revision status: {rep_st2}")
        results.append({"test": "13_v35_workspace_status_and_custom_style", "status": "PASS"})

        # 14) v3.6 P0：status 恢复状态机全部 6 个边界用例
        # 14a: PLAN 无颜色不卡 set_color
        ws_plan = tmp / "ws_v36_plan"
        rc_p0, rep_p0 = _run_uv("deck_cli.py", ["init", "--workspace", str(ws_plan), "--task-type", "plan", "--title", "Solid State Battery"])
        _assert(rc_p0 == 0 and rep_p0["status"] == "INITIALIZED_PLAN_ONLY", f"plan init should pass without color: {rep_p0}")
        _, st_p0 = _run_uv("deck_cli.py", ["status", "--workspace", str(ws_plan)])
        _assert(st_p0["next_action"] == "draft_outline" and st_p0["blocking_reason"] is None, f"PLAN status wrong: {st_p0}")

        # 14b & 14c: guided 模式未确认分镜 -> 不得返回 build_page_01 或 assemble_deck
        ws_sm = tmp / "ws_v36_state_machine"
        rc_sm, _ = _run_uv("deck_cli.py", ["init", "--workspace", str(ws_sm), "--title", "SM Test", "--style", "consulting", "--primary", "#1D4E5F", "--execution-mode", "guided"])
        _assert(rc_sm == 0, "state machine init failed")
        (ws_sm / "01_outline.md").write_text("# Outline\n", encoding="utf-8")
        spec_2p = [
            {"page": 1, "slide_id": "s01", "slide_type": "content", "script": "slides/slide_01.py"},
            {"page": 2, "slide_id": "s02", "slide_type": "content", "script": "slides/slide_02.py"},
        ]
        rc_plu, _ = _run_uv("deck_cli.py", ["plan", "--workspace", str(ws_sm), "--spec", json.dumps(spec_2p)])
        _assert(rc_plu == 0, "unconfirmed plan failed")
        _, st_unc1 = _run_uv("deck_cli.py", ["status", "--workspace", str(ws_sm)])
        _assert(st_unc1["pending_approval"] is True and st_unc1["blocking_reason"] == "AWAITING_STORYBOARD_APPROVAL" and st_unc1["next_action"] == "confirm_storyboard", f"Unconfirmed storyboard status wrong: {st_unc1}")

        for p_idx, tag_txt in [(1, "第一页初始内容"), (2, "第二页初始内容")]:
            (ws_sm / "slides" / f"slide_{p_idx:02d}.py").write_text(
                f'from lucid_kit import SlideCanvas\nSLIDE_TYPE = "content"\n'
                f'def build(s: SlideCanvas) -> None:\n'
                f'    s.set_header(kicker="SM", title="{tag_txt}完整结论句", tag="OK")\n'
                f'    s.add_text(s.grid(12, 8).box(1, 2, 10, 2), "验证数据：{tag_txt}", name="body_txt", size_pt=16)\n'
                f'    s.set_footer(source="state machine test")\n'
                f'    s.set_notes("test note")\n',
                encoding="utf-8",
            )
            rc_b, rep_b = _run_uv("deck_cli.py", ["build-page", "--workspace", str(ws_sm), "--page", str(p_idx)])
            _assert(rc_b == 0, f"build page {p_idx} failed: {rep_b}")

        # 页面已构建但分镜未确认 -> status 必须与 assemble 的 UNCONFIRMED_SLIDES 一致
        _, st_unc2 = _run_uv("deck_cli.py", ["status", "--workspace", str(ws_sm)])
        rc_asm_blk, rep_asm_blk = _run_uv("deck_cli.py", ["assemble", "--workspace", str(ws_sm), "--out", str(ws_sm / "out.pptx")])
        _assert(st_unc2["blocking_reason"] == "AWAITING_STORYBOARD_APPROVAL" and st_unc2["next_action"] == "confirm_storyboard", f"Built+unconfirmed status mismatch: {st_unc2}")
        _assert(rc_asm_blk == 1 and rep_asm_blk["error_code"] == "UNCONFIRMED_SLIDES", f"Expected UNCONFIRMED_SLIDES: {rep_asm_blk}")

        # 14d: approve 后流转到 assemble_deck
        rc_app, st_app = _run_uv("deck_cli.py", ["approve", "--workspace", str(ws_sm), "--target", "storyboard"])
        _assert(rc_app == 0 and st_app["next_action"] == "assemble_deck", f"Expected assemble_deck after approve: {st_app}")

        # 14e: 模拟最终渲染失败 RENDER_FAILED -> status 绝不能返回 deliver_or_revise
        import deck_cli as _dcli
        ns_asm = argparse.Namespace(
            workspace=str(ws_sm), out=str(ws_sm / "sm_final.pptx"), render_all=True,
            renderer="auto", contact_cols=3, relaxed=False, academic_check=False,
            facts="", require_manifest=False, allow_unconfirmed=False,
        )
        with mock.patch.object(_dcli, "_run_render", return_value={"status": "RENDER_FAILED", "errors": ["mock render error"]}):
            rc_rf = _dcli.cmd_assemble(ns_asm)
        _assert(rc_rf == 1, f"assemble must return 1 on RENDER_FAILED, got {rc_rf}")
        _, st_rf = _run_uv("deck_cli.py", ["status", "--workspace", str(ws_sm)])
        _assert(st_rf["render_status"] == "failed" and st_rf["blocking_reason"] == "RENDER_FAILED" and st_rf["next_action"] == "fix_or_disclose_render_failure", f"RENDER_FAILED status wrong: {st_rf}")

        # 14f: 修改已通过的 slide_02.py -> SHA-256 自动检测 dirty_pages=[2] 与 assembly_status=outdated
        (ws_sm / "slides" / "slide_02.py").write_text(
            'from lucid_kit import SlideCanvas\nSLIDE_TYPE = "content"\n'
            'def build(s: SlideCanvas) -> None:\n'
            '    s.set_header(kicker="SM", title="第二页已被改动需要重建", tag="DIRTY")\n'
            '    s.add_text(s.grid(12, 8).box(1, 2, 10, 2), "新内容 99%", name="body_txt", size_pt=16)\n'
            '    s.set_footer(source="dirty check")\n'
            '    s.set_notes("updated note")\n',
            encoding="utf-8",
        )
        _, st_dirty = _run_uv("deck_cli.py", ["status", "--workspace", str(ws_sm)])
        _assert(st_dirty["dirty_pages"] == [2] and st_dirty["assembly_status"] == "outdated" and st_dirty["next_action"] == "rebuild_page_02", f"SHA-256 dirty detection failed: {st_dirty}")
        results.append({"test": "14_v36_status_recovery_all_6_edge_cases", "status": "PASS"})

        # 15) v3.6 P0：6 模式最小范围原位修订（保留同页兄弟文本/原生图/图片及 Z-order）
        ws_surg = tmp / "ws_v36_surgical"
        orig_surg = tmp / "orig_surgical_3p.pptx"
        img_a = tmp / "img_red.png"
        img_b = tmp / "img_blue.png"
        mk_surg = tmp / "make_surg.py"
        mk_surg.write_text(
            'from PIL import Image\n'
            'from pptx import Presentation\n'
            'from pptx.chart.data import CategoryChartData\n'
            'from pptx.enum.chart import XL_CHART_TYPE\n'
            'from pptx.dml.color import RGBColor\n'
            'from pptx.util import Pt\n'
            f'Image.new("RGB", (1200, 750), (220, 60, 60)).save({str(img_a)!r})\n'
            f'Image.new("RGB", (1200, 750), (40, 120, 210)).save({str(img_b)!r})\n'
            'prs = Presentation(); prs.slide_width = Pt(960); prs.slide_height = Pt(540)\n'
            's1 = prs.slides.add_slide(prs.slide_layouts[6])\n'
            'tb1 = s1.shapes.add_textbox(Pt(60), Pt(200), Pt(800), Pt(80)); tb1.name = "p1_keep"; tb1.text_frame.text = "保留第一页原文"\n'
            's2 = prs.slides.add_slide(prs.slide_layouts[6])\n'
            't2 = s2.shapes.add_textbox(Pt(48), Pt(36), Pt(820), Pt(50)); t2.name = "slide_title"\n'
            'r2 = t2.text_frame.paragraphs[0].add_run(); r2.text = "旧的第二页标题"; r2.font.size = Pt(24); r2.font.bold = True; r2.font.color.rgb = RGBColor(0x11, 0x22, 0x33)\n'
            'b2 = s2.shapes.add_textbox(Pt(48), Pt(100), Pt(400), Pt(60)); b2.name = "keep_body"; b2.text_frame.text = "保留同页正文标记-KEEP"\n'
            'cd = CategoryChartData(); cd.categories = ["A", "B", "C"]; cd.add_series("S1", (10, 20, 30))\n'
            'ch = s2.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Pt(48), Pt(180), Pt(420), Pt(280), cd); ch.name = "keep_chart"\n'
            f'pic = s2.shapes.add_picture({str(img_a)!r}, Pt(520), Pt(180), width=Pt(360), height=Pt(225)); pic.name = "swap_pic"\n'
            's3 = prs.slides.add_slide(prs.slide_layouts[6])\n'
            'tb3 = s3.shapes.add_textbox(Pt(60), Pt(200), Pt(800), Pt(80)); tb3.name = "p3_keep"; tb3.text_frame.text = "保留第三页原文"\n'
            f'prs.save({str(orig_surg)!r})\n',
            encoding="utf-8",
        )
        _run_helper_py(mk_surg, ["python-pptx", "Pillow"])
        _run_uv("deck_cli.py", ["init", "--workspace", str(ws_surg), "--task-type", "revise", "--source-pptx", str(orig_surg), "--primary", "#1D4E5F"])

        # patch_text
        p_patched = tmp / "surg_patched.pptx"
        patch_spec = json.dumps({"edits": [{"target_shape": "slide_title", "new_text": "原位微创更新后的标题"}]})
        rc_pt, rep_pt = _run_uv("deck_cli.py", ["revise-page", "--workspace", str(ws_surg), "--source-pptx", str(orig_surg), "--page", "2", "--revise-mode", "patch_text", "--patch-spec", patch_spec, "--out", str(p_patched)])
        _assert(rc_pt == 0 and rep_pt["status"] == "PASS", f"patch_text failed: {rep_pt}")
        prs_pt = _P(str(p_patched))
        sl2 = prs_pt.slides[1]
        t_sh = next(sh for sh in sl2.shapes if sh.name == "slide_title")
        _assert(t_sh.text_frame.text == "原位微创更新后的标题", f"title mismatch: {t_sh.text_frame.text}")
        _assert(abs(t_sh.text_frame.paragraphs[0].runs[0].font.size.pt - 24.0) < 0.2 and t_sh.text_frame.paragraphs[0].runs[0].font.bold is True, "font size/bold lost on patch_text!")
        _assert(any(sh.name == "keep_body" and "保留同页正文标记-KEEP" in sh.text_frame.text for sh in sl2.shapes if sh.has_text_frame), "sibling textbox wiped!")
        _assert(any(sh.name == "keep_chart" and sh.has_chart for sh in sl2.shapes), "sibling chart wiped!")
        _assert(any(sh.name == "swap_pic" for sh in sl2.shapes), "sibling picture wiped!")

        # replace_asset
        p_asset = tmp / "surg_asset.pptx"
        asset_spec = json.dumps({"target_shape": "swap_pic", "image_path": str(img_b), "focus": [0.5, 0.5]})
        rc_ra, rep_ra = _run_uv("deck_cli.py", ["revise-page", "--workspace", str(ws_surg), "--source-pptx", str(p_patched), "--page", "2", "--revise-mode", "replace_asset", "--patch-spec", asset_spec, "--out", str(p_asset)])
        _assert(rc_ra == 0 and rep_ra["status"] == "PASS", f"replace_asset failed: {rep_ra}")
        prs_ra = _P(str(p_asset))
        sw_pic = next(sh for sh in prs_ra.slides[1].shapes if sh.name == "swap_pic")
        from PIL import Image as _PILImage
        import io as _io
        im_chk = _PILImage.open(_io.BytesIO(sw_pic.image.blob))
        px_mid = im_chk.getpixel((im_chk.width // 2, im_chk.height // 2))
        _assert(px_mid[2] > px_mid[0], f"Expected blue replacement image, got pixel {px_mid}")

        # update_chart
        p_chart = tmp / "surg_chart.pptx"
        ch_spec = json.dumps({"target_shape": "keep_chart", "categories": ["A", "B", "C"], "series": [{"name": "S1", "values": [42, 55, 88]}]})
        rc_uc, rep_uc = _run_uv("deck_cli.py", ["revise-page", "--workspace", str(ws_surg), "--source-pptx", str(p_asset), "--page", "2", "--revise-mode", "update_chart", "--patch-spec", ch_spec, "--out", str(p_chart)])
        _assert(rc_uc == 0 and rep_uc["status"] == "PASS", f"update_chart failed: {rep_uc}")
        prs_uc = _P(str(p_chart))
        vals_uc = list(next(sh for sh in prs_uc.slides[1].shapes if sh.name == "keep_chart").chart.series[0].values)
        _assert(vals_uc == [42.0, 55.0, 88.0], f"chart values mismatch: {vals_uc}")

        # restructure [1, 3, 2]
        p_reord = tmp / "surg_reord.pptx"
        rc_ro, rep_ro = _run_uv("deck_cli.py", ["revise-page", "--workspace", str(ws_surg), "--source-pptx", str(p_chart), "--revise-mode", "restructure", "--patch-spec", json.dumps({"keep_order": [1, 3, 2]}), "--out", str(p_reord)])
        _assert(rc_ro == 0 and rep_ro["total_pages"] == 3, f"restructure failed: {rep_ro}")
        prs_ro = _P(str(p_reord))
        _assert("保留第三页原文" in prs_ro.slides[1].shapes[0].text_frame.text, "Slide order not rearranged to [1,3,2]!")
        results.append({"test": "15_v36_surgical_revise_modes_preserve_sibling_shapes", "status": "PASS"})

        # 16) v3.6 多轮决策账本锁定拦截与 supersede 解锁
        ws_dec = tmp / "ws_v36_decisions"
        _run_uv("deck_cli.py", ["init", "--workspace", str(ws_dec), "--title", "Lock Test", "--style", "editorial", "--primary", "#285943", "--execution-mode", "autonomous"])
        (ws_dec / "slides" / "slide_01.py").write_text(
            'from lucid_kit import SlideCanvas\nSLIDE_TYPE = "cover"\n'
            'def build(s: SlideCanvas) -> None:\n'
            '    s.add_text(s.grid(12, 8).box(1, 2, 10, 2), "Approved Cover V1", name="cover_title", size_pt=36, bold=True)\n'
            '    s.set_notes("cover note")\n',
            encoding="utf-8",
        )
        rc_b1, _ = _run_uv("deck_cli.py", ["build-page", "--workspace", str(ws_dec), "--page", "1"])
        _assert(rc_b1 == 0, "initial cover build failed")
        rc_lk, rep_lk = _run_uv("deck_cli.py", ["decision", "--workspace", str(ws_dec), "--action", "add", "--scope", "slide_01", "--rule", "preserve_approved_cover", "--source", "user_explicit", "--decision-status", "locked"])
        _assert(rc_lk == 0 and rep_lk["locked_pages"] == [1], f"decision lock failed: {rep_lk}")
        # build-page 与 revise-page 均必须拦截
        rc_blk_b, rep_blk_b = _run_uv("deck_cli.py", ["build-page", "--workspace", str(ws_dec), "--page", "1"])
        _assert(rc_blk_b == 1 and rep_blk_b["error_code"] == "DECISION_LOCKED_SLIDE", f"build-page should be locked: {rep_blk_b}")
        rc_blk_r, rep_blk_r = _run_uv("deck_cli.py", ["revise-page", "--workspace", str(ws_dec), "--source-pptx", str(ws_dec / "build" / "page_01.pptx"), "--page", "1", "--revise-mode", "patch_text", "--patch-spec", json.dumps({"edits": [{"target_shape": "cover_title", "new_text": "hack"}]}), "--out", str(ws_dec / "hack.pptx")])
        _assert(rc_blk_r == 1 and rep_blk_r["error_code"] == "DECISION_LOCKED_SLIDE", f"revise-page should be locked: {rep_blk_r}")
        # supersede 后应放行
        rc_sup, rep_sup = _run_uv("deck_cli.py", ["decision", "--workspace", str(ws_dec), "--action", "supersede", "--decision-id", "D01", "--scope", "slide_01", "--rule", "allow_cover_update", "--decision-status", "active"])
        _assert(rc_sup == 0 and rep_sup["locked_pages"] == [], f"supersede failed: {rep_sup}")
        rc_b1_after, _ = _run_uv("deck_cli.py", ["build-page", "--workspace", str(ws_dec), "--page", "1"])
        _assert(rc_b1_after == 0, "build-page should succeed after supersede")
        results.append({"test": "16_v36_decision_ledger_lock_and_supersede", "status": "PASS"})

        # 17) v3.6 组合式任务画像与约束优先级（TRANSFORM + TEMPLATE + --preserve-outline + autonomous）
        ws_comp = tmp / "ws_v36_composable"
        rc_cp, rep_cp = _run_uv("deck_cli.py", [
            "init", "--workspace", str(ws_comp), "--task-type", "transform",
            "--template", str(orig_pptx), "--preserve-outline", "--execution-mode", "autonomous",
        ])
        _assert(rc_cp == 0, f"composable init failed: {rep_cp}")
        tp = rep_cp["task_profile"]
        cs = rep_cp["constraints"]
        _assert(tp["operation"] == "create" and tp["content_source"] == "document" and tp["design_source"] == "template" and tp["execution_mode"] == "autonomous", f"Bad task_profile: {tp}")
        _assert(cs["preserve_outline"] is True and cs["inherit_template"] is True and cs["allow_restructure"] is False, f"Bad constraints: {cs}")
        results.append({"test": "17_v36_composable_task_profile_and_constraints", "status": "PASS"})

        # ── v3.7 跨模块一致性与多轮协作回归测试（18–27，完整复现并验证评审 6 大问题 + S17–S19 + diff） ──

        # 18) P0：锁定第 2 页后修改其源码 -> status 阻断返回 LOCKED_SLIDE_CHANGED 且 assemble 拒绝覆盖
        ws_lk_asm = tmp / "ws_v37_lock_assemble"
        _run_uv("deck_cli.py", ["init", "--workspace", str(ws_lk_asm), "--title", "LockAsm", "--style", "consulting", "--primary", "#1D4E5F", "--execution-mode", "autonomous"])
        sp_2p = [
            {"page": 1, "slide_id": "cover", "slide_type": "cover", "script": "slides/slide_01.py", "confirmed": True},
            {"page": 2, "slide_id": "core_findings", "slide_type": "content", "script": "slides/slide_02.py", "confirmed": True},
        ]
        _run_uv("deck_cli.py", ["plan", "--workspace", str(ws_lk_asm), "--spec", json.dumps(sp_2p), "--confirm"])
        (ws_lk_asm / "slides" / "slide_01.py").write_text(
            'from lucid_kit import SlideCanvas\nSLIDE_TYPE = "cover"\n'
            'def build(s: SlideCanvas) -> None:\n'
            '    s.add_text(s.grid(12, 8).box(1, 2, 10, 2), "封面 V1", name="cover_title", size_pt=36, bold=True)\n'
            '    s.set_notes("cover note")\n',
            encoding="utf-8",
        )
        (ws_lk_asm / "slides" / "slide_02.py").write_text(
            'from lucid_kit import SlideCanvas\nSLIDE_TYPE = "content"\n'
            'def build(s: SlideCanvas) -> None:\n'
            '    s.set_header(kicker="结论", title="已锁定的核心结论 80%", tag="LOCKED")\n'
            '    s.add_text(s.grid(12, 8).box(1, 2, 10, 2), "原锁定数值 80%", name="body_txt", size_pt=18)\n'
            '    s.set_footer(source="test")\n    s.set_notes("note")\n',
            encoding="utf-8",
        )
        _assert(_run_uv("deck_cli.py", ["build-page", "--workspace", str(ws_lk_asm), "--page", "1"])[0] == 0, "b1 fail")
        _assert(_run_uv("deck_cli.py", ["build-page", "--workspace", str(ws_lk_asm), "--page", "2"])[0] == 0, "b2 fail")
        rc_lk2, rep_lk2 = _run_uv("deck_cli.py", ["decision", "--workspace", str(ws_lk_asm), "--action", "add", "--scope", "slide_02", "--rule", "preserve_core_findings", "--decision-status", "locked"])
        _assert(rc_lk2 == 0 and rep_lk2["locked_slide_ids"] == ["core_findings"], f"lock core_findings fail: {rep_lk2}")
        # 修改第 2 页源码
        (ws_lk_asm / "slides" / "slide_02.py").write_text(
            'from lucid_kit import SlideCanvas\nSLIDE_TYPE = "content"\n'
            'def build(s: SlideCanvas) -> None:\n'
            '    s.set_header(kicker="结论", title="未经授权被改写为 99%", tag="TAMPER")\n'
            '    s.add_text(s.grid(12, 8).box(1, 2, 10, 2), "篡改数值 99%", name="body_txt", size_pt=18)\n'
            '    s.set_footer(source="test")\n    s.set_notes("note")\n',
            encoding="utf-8",
        )
        _, st_lk = _run_uv("deck_cli.py", ["status", "--workspace", str(ws_lk_asm)])
        _assert(st_lk["current_stage"] == "blocked" and st_lk["blocking_reason"] == "LOCKED_SLIDE_CHANGED" and st_lk["next_action"] == "resolve_locked_slide_conflict", f"status should block LOCKED_SLIDE_CHANGED: {st_lk}")
        rc_asmb, rep_asmb = _run_uv("deck_cli.py", ["assemble", "--workspace", str(ws_lk_asm), "--out", str(ws_lk_asm / "blocked.pptx")])
        _assert(rc_asmb == 1 and rep_asmb["error_code"] == "LOCKED_SLIDE_CHANGED" and not (ws_lk_asm / "blocked.pptx").exists(), f"assemble must block locked change: {rep_asmb}")
        results.append({"test": "18_v37_locked_slide_modified_blocked_on_assemble_and_status", "status": "PASS"})

        # 24) S17：用户明确推翻旧锁 supersede 后，status / build-page / assemble 恢复正常执行
        rc_sup2, rep_sup2 = _run_uv("deck_cli.py", ["decision", "--workspace", str(ws_lk_asm), "--action", "supersede", "--slide-id", "core_findings", "--rule", "allow_refresh_99", "--decision-status", "active"])
        _assert(rc_sup2 == 0 and rep_sup2["locked_slide_ids"] == [], f"supersede core_findings fail: {rep_sup2}")
        _, st_after_sup = _run_uv("deck_cli.py", ["status", "--workspace", str(ws_lk_asm)])
        _assert(st_after_sup["blocking_reason"] is None and st_after_sup["next_action"] == "rebuild_page_02", f"post-supersede status wrong: {st_after_sup}")
        _assert(_run_uv("deck_cli.py", ["build-page", "--workspace", str(ws_lk_asm), "--page", "2"])[0] == 0, "rebuild after supersede fail")
        rc_asm_ok, rep_asm_ok = _run_uv("deck_cli.py", ["assemble", "--workspace", str(ws_lk_asm), "--out", str(ws_lk_asm / "ok.pptx")])
        _assert(rc_asm_ok == 0 and rep_asm_ok["status"] == "PASS", f"assemble after supersede fail: {rep_asm_ok}")
        results.append({"test": "24_v37_supersede_decision_restores_build_and_assemble", "status": "PASS"})

        # 19) P0：锁定跟随稳定 slide_id（同时测 revise-page restructure 与 plan manifest 重排两种路径）
        # 19a: revise-page restructure [2, 1]
        ws_mv_rev = tmp / "ws_v37_move_revise"
        _run_uv("deck_cli.py", ["init", "--workspace", str(ws_mv_rev), "--task-type", "revise", "--source-pptx", str(orig_surg), "--primary", "#1D4E5F"])
        _run_uv("deck_cli.py", ["decision", "--workspace", str(ws_mv_rev), "--action", "add", "--scope", "slide_02", "--rule", "lock_orig_p2", "--decision-status", "locked"])
        reord_mv = tmp / "moved_213.pptx"
        rc_mv1, rep_mv1 = _run_uv("deck_cli.py", ["revise-page", "--workspace", str(ws_mv_rev), "--source-pptx", str(orig_surg), "--revise-mode", "restructure", "--patch-spec", json.dumps({"keep_order": [2, 1, 3]}), "--out", str(reord_mv)])
        _assert(rc_mv1 == 0, f"restructure [2,1,3] failed: {rep_mv1}")
        # 原第 2 页现位于第 1 页 -> 必须被拦截！原第 1 页现位于第 2 页 -> 必须放行！
        rc_mv_blk, rep_mv_blk = _run_uv("deck_cli.py", ["revise-page", "--workspace", str(ws_mv_rev), "--source-pptx", str(reord_mv), "--page", "1", "--revise-mode", "patch_text", "--patch-spec", json.dumps({"edits": [{"target_shape": "slide_title", "new_text": "bad"}]}), "--out", str(tmp / "mv_bad.pptx")])
        _assert(rc_mv_blk == 1 and rep_mv_blk["error_code"] == "DECISION_LOCKED_SLIDE", f"moved locked slide at p1 must be blocked: {rep_mv_blk}")
        rc_mv_ok, rep_mv_ok = _run_uv("deck_cli.py", ["revise-page", "--workspace", str(ws_mv_rev), "--source-pptx", str(reord_mv), "--page", "2", "--revise-mode", "patch_text", "--patch-spec", json.dumps({"edits": [{"target_shape": "p1_keep", "new_text": "原第一页挪到第2页后可正常修改"}]}), "--out", str(tmp / "mv_ok.pptx")])
        _assert(rc_mv_ok == 0, f"unlocked slide moved to p2 should be editable: {rep_mv_ok}")

        # 19b: plan manifest 重排（即便调用方按位置省略 slide_id 或重写 slide_id，锁仍跟随 slides/slide_02.py）
        ws_mv_pl = tmp / "ws_v37_move_plan"
        _run_uv("deck_cli.py", ["init", "--workspace", str(ws_mv_pl), "--title", "MovePlan", "--style", "consulting", "--primary", "#1D4E5F", "--execution-mode", "autonomous"])
        _run_uv("deck_cli.py", ["plan", "--workspace", str(ws_mv_pl), "--spec", json.dumps([
            {"page": 1, "slide_id": "s01", "slide_type": "cover", "script": "slides/slide_01.py"},
            {"page": 2, "slide_id": "s02", "slide_type": "content", "script": "slides/slide_02.py"},
        ]), "--confirm"])
        (ws_mv_pl / "slides" / "slide_01.py").write_text('from lucid_kit import SlideCanvas\nSLIDE_TYPE="cover"\ndef build(s): s.add_text(s.grid(12,8).box(1,2,10,2), "C1", name="t"); s.set_notes("n")\n', encoding="utf-8")
        (ws_mv_pl / "slides" / "slide_02.py").write_text('from lucid_kit import SlideCanvas\nSLIDE_TYPE="content"\ndef build(s): s.set_header(title="C2 锁定核心结论"); s.set_notes("n")\n', encoding="utf-8")
        _run_uv("deck_cli.py", ["build-page", "--workspace", str(ws_mv_pl), "--page", "1"])
        _run_uv("deck_cli.py", ["build-page", "--workspace", str(ws_mv_pl), "--page", "2"])
        _run_uv("deck_cli.py", ["decision", "--workspace", str(ws_mv_pl), "--action", "add", "--scope", "slide_02", "--rule", "lock_c2", "--decision-status", "locked"])
        # 故意按位置重写 slide_id 并交换脚本
        _run_uv("deck_cli.py", ["plan", "--workspace", str(ws_mv_pl), "--spec", json.dumps([
            {"page": 1, "slide_id": "pos1", "slide_type": "content", "script": "slides/slide_02.py"},
            {"page": 2, "slide_id": "pos2", "slide_type": "cover", "script": "slides/slide_01.py"},
        ]), "--confirm"])
        rc_pl_blk, rep_pl_blk = _run_uv("deck_cli.py", ["build-page", "--workspace", str(ws_mv_pl), "--page", "1"])
        _assert(rc_pl_blk == 1 and rep_pl_blk["error_code"] == "DECISION_LOCKED_SLIDE", f"plan-swapped locked slide at p1 must stay locked: {rep_pl_blk}")
        rc_pl_ok, _ = _run_uv("deck_cli.py", ["build-page", "--workspace", str(ws_mv_pl), "--page", "2"])
        _assert(rc_pl_ok == 0, "unlocked slide swapped to p2 should build freely")
        results.append({"test": "19_v37_lock_follows_stable_slide_id_across_reorder", "status": "PASS"})

        # 20) P0：限定修改范围（--target-pages 1 / --allowed-pages 1）强制拦截越界修改第 2 页
        ws_sc = tmp / "ws_v37_scope"
        _run_uv("deck_cli.py", ["init", "--workspace", str(ws_sc), "--task-type", "revise", "--source-pptx", str(orig_surg), "--target-pages", "1", "--primary", "#1D4E5F"])
        rc_oos, rep_oos = _run_uv("deck_cli.py", ["revise-page", "--workspace", str(ws_sc), "--source-pptx", str(orig_surg), "--page", "2", "--revise-mode", "patch_text", "--patch-spec", json.dumps({"edits": [{"target_shape": "slide_title", "new_text": "out"}]}), "--out", str(tmp / "oos.pptx")])
        _assert(rc_oos == 1 and rep_oos["error_code"] == "CONSTRAINT_OUT_OF_SCOPE", f"expected CONSTRAINT_OUT_OF_SCOPE: {rep_oos}")
        rc_in, rep_in = _run_uv("deck_cli.py", ["revise-page", "--workspace", str(ws_sc), "--source-pptx", str(orig_surg), "--page", "1", "--revise-mode", "patch_text", "--patch-spec", json.dumps({"edits": [{"target_shape": "p1_keep", "new_text": "合法修改第1页"}]}), "--out", str(tmp / "in_scope.pptx")])
        _assert(rc_in == 0 and rep_in["status"] == "PASS", f"in-scope page 1 should succeed: {rep_in}")
        results.append({"test": "20_v37_enforced_allowed_pages_blocks_out_of_scope_edit", "status": "PASS"})

        # 21) P0：--no-restructure 与 --preserve-outline 强制拦截重排与篡改页序
        ws_nr = tmp / "ws_v37_norestruct"
        _run_uv("deck_cli.py", ["init", "--workspace", str(ws_nr), "--task-type", "revise", "--source-pptx", str(orig_surg), "--no-restructure", "--primary", "#1D4E5F"])
        rc_nr, rep_nr = _run_uv("deck_cli.py", ["revise-page", "--workspace", str(ws_nr), "--source-pptx", str(orig_surg), "--revise-mode", "restructure", "--patch-spec", json.dumps({"keep_order": [2, 1, 3]}), "--out", str(tmp / "nr.pptx")])
        _assert(rc_nr == 1 and rep_nr["error_code"] == "CONSTRAINT_RESTRUCTURE_FORBIDDEN", f"restructure should be forbidden: {rep_nr}")
        ws_po = tmp / "ws_v37_pres_out"
        _run_uv("deck_cli.py", ["init", "--workspace", str(ws_po), "--title", "PO", "--preserve-outline", "--primary", "#1D4E5F", "--execution-mode", "autonomous"])
        _run_uv("deck_cli.py", ["plan", "--workspace", str(ws_po), "--spec", json.dumps([
            {"page": 1, "slide_id": "a", "slide_type": "cover", "script": "slides/a.py"},
            {"page": 2, "slide_id": "b", "slide_type": "content", "script": "slides/b.py"},
        ]), "--confirm"])
        rc_po_bad, rep_po_bad = _run_uv("deck_cli.py", ["plan", "--workspace", str(ws_po), "--spec", json.dumps([
            {"page": 1, "slide_id": "b", "slide_type": "content", "script": "slides/b.py"},
            {"page": 2, "slide_id": "a", "slide_type": "cover", "script": "slides/a.py"},
        ]), "--confirm"])
        _assert(rc_po_bad == 1 and rep_po_bad["error_code"] == "CONSTRAINT_RESTRUCTURE_FORBIDDEN", f"preserve_outline should block plan reorder: {rep_po_bad}")
        results.append({"test": "21_v37_enforced_no_restructure_blocks_reorder", "status": "PASS"})

        # 22) P1：无脚本局部改字完成后 status 准确返回 completed_pages 与 revisions 账本
        ws_sl = tmp / "ws_v37_scriptless"
        _run_uv("deck_cli.py", ["init", "--workspace", str(ws_sl), "--task-type", "revise", "--source-pptx", str(orig_surg), "--primary", "#1D4E5F"])
        rc_sl, rep_sl = _run_uv("deck_cli.py", ["revise-page", "--workspace", str(ws_sl), "--source-pptx", str(orig_surg), "--page", "2", "--revise-mode", "patch_text", "--patch-spec", json.dumps({"edits": [{"target_shape": "slide_title", "new_text": "无脚本修订完成标题"}]}), "--out", str(ws_sl / "out_sl.pptx")])
        _assert(rc_sl == 0 and rep_sl["revision_id"] == "R001", f"scriptless patch fail: {rep_sl}")
        _, st_sl = _run_uv("deck_cli.py", ["status", "--workspace", str(ws_sl)])
        _assert(st_sl["completed_pages"] == [2] and st_sl["current_stage"] == "revised" and st_sl["next_action"] == "deliver_or_revise_more" and st_sl["revision_count"] == 1, f"scriptless status wrong: {st_sl}")
        results.append({"test": "22_v37_scriptless_patch_text_persists_completed_pages_in_status", "status": "PASS"})

        # 23) P1：--task-type plan --source-pptx existing.pptx 保持 operation=plan 且禁编 PPTX
        ws_ps = tmp / "ws_v37_plan_src"
        rc_ps, rep_ps = _run_uv("deck_cli.py", ["init", "--workspace", str(ws_ps), "--task-type", "plan", "--source-pptx", str(orig_surg)])
        _assert(rc_ps == 0 and rep_ps["task_profile"]["operation"] == "plan" and rep_ps["task_profile"]["content_source"] == "existing_deck", f"plan+source profile wrong: {rep_ps}")
        _, st_ps = _run_uv("deck_cli.py", ["status", "--workspace", str(ws_ps)])
        _assert(st_ps["current_stage"] == "outline" and st_ps["next_action"] == "draft_outline", f"plan+source status wrong: {st_ps}")
        rc_forb, rep_forb = _run_uv("deck_cli.py", ["build-page", "--workspace", str(ws_ps), "--page", "1"])
        _assert(rc_forb == 1 and rep_forb["error_code"] == "PLAN_OPERATION_FORBIDDEN", f"plan mode must forbid build-page: {rep_forb}")
        results.append({"test": "23_v37_plan_with_source_pptx_keeps_operation_plan", "status": "PASS"})

        # 25) S18：共享素材字节变化只把引用它的第 2 页标脏，第 1 页保持 completed
        ws_as = tmp / "ws_v37_shared_asset"
        _run_uv("deck_cli.py", ["init", "--workspace", str(ws_as), "--title", "AssetDeps", "--style", "consulting", "--primary", "#1D4E5F", "--execution-mode", "autonomous"])
        (ws_as / "assets").mkdir(parents=True, exist_ok=True)
        sh_img = ws_as / "assets" / "shared_diag.png"
        mk_sh = tmp / "mk_sh.py"
        mk_sh.write_text(f'from PIL import Image\nImage.new("RGB", (1200, 750), (30, 80, 120)).save({str(sh_img)!r})\n', encoding="utf-8")
        _run_helper_py(mk_sh, ["Pillow"])
        _run_uv("deck_cli.py", ["plan", "--workspace", str(ws_as), "--spec", json.dumps([
            {"page": 1, "slide_id": "s01", "slide_type": "cover", "script": "slides/slide_01.py"},
            {"page": 2, "slide_id": "s02", "slide_type": "content", "script": "slides/slide_02.py"},
        ]), "--confirm"])
        (ws_as / "slides" / "slide_01.py").write_text('from lucid_kit import SlideCanvas\nSLIDE_TYPE="cover"\ndef build(s): s.add_text(s.grid(12,8).box(1,2,10,2), "No Asset", name="c1"); s.set_notes("n")\n', encoding="utf-8")
        (ws_as / "slides" / "slide_02.py").write_text('from lucid_kit import SlideCanvas\nSLIDE_TYPE="content"\ndef build(s):\n    s.set_header(title="引用共享图第2页")\n    s.add_bleed_image(s.grid(12,8).box(1,2,10,5), "assets/shared_diag.png")\n    s.set_notes("n")\n', encoding="utf-8")
        _assert(_run_uv("deck_cli.py", ["build-page", "--workspace", str(ws_as), "--page", "1"])[0] == 0, "asset p1 fail")
        _assert(_run_uv("deck_cli.py", ["build-page", "--workspace", str(ws_as), "--page", "2"])[0] == 0, "asset p2 fail")
        _assert(_run_uv("deck_cli.py", ["assemble", "--workspace", str(ws_as), "--out", str(ws_as / "a.pptx")])[0] == 0, "asset asm fail")
        # 更新共享图片
        mk_sh.write_text(f'from PIL import Image\nImage.new("RGB", (1200, 750), (180, 50, 50)).save({str(sh_img)!r})\n', encoding="utf-8")
        _run_helper_py(mk_sh, ["Pillow"])
        _, st_as = _run_uv("deck_cli.py", ["status", "--workspace", str(ws_as)])
        _assert(st_as["completed_pages"] == [1] and st_as["dirty_pages"] == [2] and st_as["assembly_status"] == "outdated", f"shared asset dirty tracking failed: {st_as}")
        results.append({"test": "25_v37_shared_asset_change_marks_only_referencing_slide_dirty", "status": "PASS"})

        # 26) S19：已确认大纲发生修改后，status 要求重新确认
        ws_od = tmp / "ws_v37_outline_drift"
        _run_uv("deck_cli.py", ["init", "--workspace", str(ws_od), "--title", "OutlineDrift", "--style", "editorial", "--primary", "#285943", "--execution-mode", "guided"])
        (ws_od / "01_outline.md").write_text("# V1 Outline\n", encoding="utf-8")
        _run_uv("deck_cli.py", ["approve", "--workspace", str(ws_od), "--target", "outline"])
        (ws_od / "01_outline.md").write_text("# V2 Modified Outline\n", encoding="utf-8")
        _, st_od = _run_uv("deck_cli.py", ["status", "--workspace", str(ws_od)])
        _assert(st_od["approved_outline"] is False and st_od["blocking_reason"] == "OUTLINE_MODIFIED_AWAITING_REAPPROVAL" and st_od["next_action"] == "confirm_outline", f"outline drift failed: {st_od}")
        results.append({"test": "26_v37_modified_approved_outline_requires_reapproval", "status": "PASS"})

        # 27) diff 子命令核验最小修改与移动页跟踪
        rc_df1, rep_df1 = _run_uv("deck_cli.py", ["diff", "--before", str(orig_surg), "--after", str(p_patched)])
        _assert(rc_df1 == 0 and rep_df1["unchanged_pages"] == [1, 3] and rep_df1["modified_pages"] == [2], f"diff patch wrong: {rep_df1}")
        p2d = rep_df1["per_page"]["2"]
        _assert(p2d["text_updated"] == ["slide_title"] and p2d["charts_unchanged_count"] == 1 and p2d["pictures_unchanged_count"] == 1, f"per_page diff wrong: {p2d}")
        rc_df2, rep_df2 = _run_uv("deck_cli.py", ["diff", "--before", str(orig_surg), "--after", str(reord_mv)])
        _assert(rc_df2 == 0 and any(m["from_page"] == 2 and m["to_page"] == 1 for m in rep_df2["moved_pages"]), f"diff reorder wrong: {rep_df2}")
        results.append({"test": "27_v37_deck_cli_diff_verifies_surgical_and_moved_slides", "status": "PASS"})

        # ── v3.8 生命周期、版本继承、多维 diff、--dry-run 与决定性质回归测试（28–35） ──
        # 28) P0-1：allowed-pages=1 下禁止通过 restructure 删除第 2 页
        ws_v38_del = tmp / "ws_v38_oos_del"
        _run_uv("deck_cli.py", ["init", "--workspace", str(ws_v38_del), "--task-type", "revise", "--source-pptx", str(orig_surg), "--allowed-pages", "1", "--primary", "#1D4E5F"])
        rc_d28, rep_d28 = _run_uv("deck_cli.py", ["revise-page", "--workspace", str(ws_v38_del), "--revise-mode", "restructure", "--patch-spec", json.dumps({"keep_order": [1]}), "--out", str(ws_v38_del / "d.pptx")])
        _assert(rc_d28 == 1 and rep_d28["error_code"] == "CONSTRAINT_OUT_OF_SCOPE" and rep_d28["requires_user_input"] is True and not (ws_v38_del / "d.pptx").exists(), f"t28 fail: {rep_d28}")
        results.append({"test": "28_v38_scoped_delete_blocked_with_unified_error", "status": "PASS"})

        # 29) P0-2：连续修订自动继承 head 与显式旧版本冲突拦截/分支淘汰
        ws_v38_lin = tmp / "ws_v38_lineage"
        _run_uv("deck_cli.py", ["init", "--workspace", str(ws_v38_lin), "--task-type", "revise", "--source-pptx", str(orig_surg), "--primary", "#1D4E5F"])
        _assert(_run_uv("deck_cli.py", ["revise-page", "--workspace", str(ws_v38_lin), "--page", "1", "--revise-mode", "patch_text", "--patch-spec", json.dumps({"edits": [{"target_shape": "p1_keep", "new_text": "L1"}]}), "--out", str(ws_v38_lin / "r1.pptx")])[0] == 0, "t29 r1 fail")
        rc_29_blk, rep_29_blk = _run_uv("deck_cli.py", ["revise-page", "--workspace", str(ws_v38_lin), "--source-pptx", str(orig_surg), "--page", "2", "--revise-mode", "patch_text", "--patch-spec", json.dumps({"edits": [{"target_shape": "slide_title", "new_text": "L2"}]}), "--out", str(ws_v38_lin / "bad_r2.pptx")])
        _assert(rc_29_blk == 1 and rep_29_blk["error_code"] == "SOURCE_VERSION_CONFLICT" and rep_29_blk["recoverable"] is True, f"t29 stale conflict missed: {rep_29_blk}")
        rc_29_ok, rep_29_ok = _run_uv("deck_cli.py", ["revise-page", "--workspace", str(ws_v38_lin), "--page", "2", "--revise-mode", "patch_text", "--patch-spec", json.dumps({"edits": [{"target_shape": "slide_title", "new_text": "L2"}]}), "--out", str(ws_v38_lin / "r2.pptx")])
        _assert(rc_29_ok == 0 and rep_29_ok["parent_revision_id"] == "R001", f"t29 auto-chain fail: {rep_29_ok}")
        _, st_29 = _run_uv("deck_cli.py", ["status", "--workspace", str(ws_v38_lin)])
        _assert(st_29["completed_pages"] == [1, 2] and st_29["artifact_status"] == "completed", f"t29 status fail: {st_29}")
        results.append({"test": "29_v38_revision_lineage_auto_chain_and_conflict", "status": "PASS"})

        # 30) P1-1：产物丢失与外部修改检测 + --accept-external-edits
        moved_r2 = tmp / "moved_r2.pptx"
        shutil.move(str(ws_v38_lin / "r2.pptx"), str(moved_r2))
        _, st_30m = _run_uv("deck_cli.py", ["status", "--workspace", str(ws_v38_lin)])
        _assert(st_30m["artifact_status"] == "missing" and st_30m["completed_pages"] == [], f"t30 missing fail: {st_30m}")
        shutil.move(str(moved_r2), str(ws_v38_lin / "r2.pptx"))
        pr30 = _P(str(ws_v38_lin / "r2.pptx"))
        pr30.slides[1].shapes[0].left += 914400
        pr30.save(str(ws_v38_lin / "r2.pptx"))
        _, st_30e = _run_uv("deck_cli.py", ["status", "--workspace", str(ws_v38_lin)])
        _assert(st_30e["artifact_status"] == "externally_modified" and st_30e["blocking_reason"] == "OUTPUT_EXTERNALLY_MODIFIED", f"t30 ext fail: {st_30e}")
        results.append({"test": "30_v38_artifact_missing_and_externally_modified", "status": "PASS"})

        # 31) P1-2：diff 正交检测几何位移与样式变更并披露 unchecked_attributes
        moved_geom = tmp / "geom_shift.pptx"
        prg = _P(str(orig_surg))
        for sh in prg.slides[1].shapes:
            if sh.name == "slide_title":
                sh.left += 914400
        prg.save(str(moved_geom))
        rc_31, rep_31 = _run_uv("deck_cli.py", ["diff", "--before", str(orig_surg), "--after", str(moved_geom)])
        _assert(rc_31 == 0 and rep_31["modified_pages"] == [2] and rep_31["per_page"]["2"]["layout_modified"] is True and rep_31["per_page"]["2"]["content_modified"] is False and "animations" in rep_31["unchecked_attributes"], f"t31 fail: {rep_31}")
        results.append({"test": "31_v38_multidim_diff_detects_geometry_and_declares_scope", "status": "PASS"})

        # 32) P1-3：非法重复重排返回结构化 DUPLICATE_SLIDE_INDEX
        rc_32, rep_32 = _run_uv("deck_cli.py", ["revise-page", "--workspace", str(ws_v38_lin), "--accept-external-edits", "--revise-mode", "restructure", "--patch-spec", json.dumps({"keep_order": [2, 1, 2]}), "--out", str(ws_v38_lin / "dup.pptx")])
        _assert(rc_32 == 1 and rep_32["error_code"] == "DUPLICATE_SLIDE_INDEX" and rep_32["duplicate_pages"] == [2] and rep_32["recoverable"] is True, f"t32 fail: {rep_32}")
        results.append({"test": "32_v38_duplicate_keep_order_structured_error", "status": "PASS"})

        # 33) --dry-run 预演零副作用影响分析
        rc_33, rep_33 = _run_uv("deck_cli.py", ["revise-page", "--workspace", str(ws_v38_del), "--revise-mode", "restructure", "--patch-spec", json.dumps({"keep_order": [1]}), "--out", str(ws_v38_del / "dry.pptx"), "--dry-run"])
        _assert(rc_33 == 1 and rep_33["dry_run"] is True and rep_33["status"] == "DRY_RUN_BLOCKED" and 2 in rep_33["deleted_pages"] and not (ws_v38_del / "dry.pptx").exists(), f"t33 fail: {rep_33}")
        results.append({"test": "33_v38_dry_run_preview_zero_side_effect", "status": "PASS"})

        # 34) decision --kind 区分 local_approval（不阻塞）与 hard_lock（阻塞）
        ws_v38_kd = tmp / "ws_v38_kinds"
        _run_uv("deck_cli.py", ["init", "--workspace", str(ws_v38_kd), "--task-type", "revise", "--source-pptx", str(orig_surg), "--primary", "#1D4E5F"])
        _, rep_la = _run_uv("deck_cli.py", ["decision", "--workspace", str(ws_v38_kd), "--action", "add", "--scope", "slide_02", "--kind", "local_approval", "--rule", "looks_good_for_now", "--source", "user_approved"])
        _assert(rep_la["decision"]["status"] == "active" and rep_la["decision"]["kind"] == "local_approval", f"t34 la fail: {rep_la}")
        _assert(_run_uv("deck_cli.py", ["revise-page", "--workspace", str(ws_v38_kd), "--page", "2", "--revise-mode", "patch_text", "--patch-spec", json.dumps({"edits": [{"target_shape": "slide_title", "new_text": "local_approval 可继续微调"}]}), "--out", str(ws_v38_kd / "la_ok.pptx")])[0] == 0, "local_approval should NOT hard-lock!")
        _, rep_hl = _run_uv("deck_cli.py", ["decision", "--workspace", str(ws_v38_kd), "--action", "add", "--scope", "slide_01", "--kind", "hard_lock", "--rule", "never_touch_p1"])
        _assert(rep_hl["decision"]["status"] == "locked" and rep_hl["locked_pages"] == [1], f"t34 hl fail: {rep_hl}")
        rc_hl_blk, rep_hl_blk = _run_uv("deck_cli.py", ["revise-page", "--workspace", str(ws_v38_kd), "--page", "1", "--revise-mode", "patch_text", "--patch-spec", json.dumps({"edits": [{"target_shape": "p1_keep", "new_text": "bad"}]}), "--out", str(ws_v38_kd / "hl_bad.pptx")])
        _assert(rc_hl_blk == 1 and rep_hl_blk["error_code"] == "DECISION_LOCKED_SLIDE", f"hard_lock must block: {rep_hl_blk}")
        results.append({"test": "34_v38_decision_kinds_local_approval_vs_hard_lock", "status": "PASS"})

        # 35) dependency_graph 摘要准确反映上游失效与有效锁定
        _, st_35 = _run_uv("deck_cli.py", ["status", "--workspace", str(ws_as)])
        dg = st_35.get("dependency_graph", {})
        _assert("slide:s02" in dg.get("invalidated_targets", []) and "assembly:outdated" in dg.get("invalidated_targets", []), f"t35 dep graph fail: {dg}")
        results.append({"test": "35_v38_dependency_graph_invalidation_summary", "status": "PASS"})

    print(json.dumps({"overall": "ALL_PASS", "tests_passed": len(results), "results": results}, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
