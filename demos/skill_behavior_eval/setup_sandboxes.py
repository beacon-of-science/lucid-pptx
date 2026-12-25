#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""setup_sandboxes.py — 为 lucid-pptx v3.7 20 场景盲测准备隔离沙盒（支持 --v37-only 保留已验证的 agent1..4）。"""

from __future__ import annotations

import argparse
import json
import os
import pathlib
import shutil
import subprocess
import sys

ROOT = pathlib.Path(__file__).resolve().parents[2]
SKILL_CLI = (
    ROOT / "skills" / "lucid-pptx" / "scripts" / "deck_cli.py"
    if (ROOT / "skills" / "lucid-pptx" / "scripts" / "deck_cli.py").is_file()
    else ROOT / ".agents" / "skills" / "lucid-pptx" / "scripts" / "deck_cli.py"
)
BASE = ROOT / "demos" / "skill_behavior_eval" / "sandboxes"


def _find_uv() -> str | None:
    which_uv = shutil.which("uv")
    if which_uv:
        return which_uv
    cand = pathlib.Path.home() / ".local" / "bin" / ("uv.exe" if os.name == "nt" else "uv")
    return str(cand) if cand.is_file() else None


def _uv_env() -> dict[str, str]:
    env = dict(os.environ)
    env["PYTHONUTF8"] = "1"
    env["PATH"] = str(pathlib.Path.home() / ".local" / "bin") + os.pathsep + env.get("PATH", "")
    return env


def _run_cli(args: list[str]) -> dict:
    uv_cmd = _find_uv()
    cmd = [uv_cmd, "run", str(SKILL_CLI), *args] if uv_cmd else [sys.executable, "-B", "-X", "utf8", str(SKILL_CLI), *args]
    proc = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace", env=_uv_env())
    if proc.returncode != 0:
        raise RuntimeError(f"CLI failed ({proc.returncode}): {args}\nSTDOUT: {proc.stdout}\nSTDERR: {proc.stderr}")
    return json.loads(proc.stdout)


def _setup_v36_groups() -> list[str]:
    dirs = {
        "s02": BASE / "agent1" / "s02_outline_only",
        "s03": BASE / "agent1" / "s03_composable_template",
        "s06": BASE / "agent1" / "s06_missing_info",
        "s01": BASE / "agent2" / "s01_biz_deck",
        "s09": BASE / "agent2" / "s09_custom_blueprint",
        "s05": BASE / "agent3" / "s05_surgical_patch",
        "s07": BASE / "agent4" / "s07_dirty_resume",
    }
    for sub in ("agent1", "agent2", "agent3", "agent4"):
        p = BASE / sub
        if p.exists():
            shutil.rmtree(p)
    for d in dirs.values():
        d.mkdir(parents=True, exist_ok=True)

    uv_cmd = str(UV_BIN) if UV_BIN.is_file() else "uv"
    mk_tpl = BASE / "_mk_assets.py"
    tpl_path = dirs["s03"] / "school_template.pptx"
    s05_pptx = dirs["s05"] / "existing_q3_report.pptx"
    mk_tpl.write_text(
        'from pptx import Presentation\n'
        'from pptx.chart.data import CategoryChartData\n'
        'from pptx.enum.chart import XL_CHART_TYPE\n'
        'from pptx.dml.color import RGBColor\n'
        'from pptx.util import Pt\n'
        'prs_t = Presentation(); prs_t.slide_width = Pt(960); prs_t.slide_height = Pt(540)\n'
        'sl_t = prs_t.slides.add_slide(prs_t.slide_layouts[0])\n'
        'sl_t.shapes.title.text = "某高校学术答辩母版占位页"\n'
        f'prs_t.save({str(tpl_path)!r})\n'
        'prs = Presentation(); prs.slide_width = Pt(960); prs.slide_height = Pt(540)\n'
        's1 = prs.slides.add_slide(prs.slide_layouts[6])\n'
        't1 = s1.shapes.add_textbox(Pt(60), Pt(180), Pt(840), Pt(90)); t1.name = "cover_title"\n'
        'r1 = t1.text_frame.paragraphs[0].add_run(); r1.text = "Q3 区域销售复盘封面"; r1.font.size = Pt(34); r1.font.bold = True\n'
        'b1 = s1.shapes.add_textbox(Pt(60), Pt(280), Pt(840), Pt(50)); b1.name = "cover_keep"\n'
        'b1.text_frame.text = "保留标记-COVER-ORIGINAL"\n'
        's2 = prs.slides.add_slide(prs.slide_layouts[6])\n'
        't2 = s2.shapes.add_textbox(Pt(48), Pt(36), Pt(860), Pt(52)); t2.name = "slide_title"\n'
        'r2 = t2.text_frame.paragraphs[0].add_run(); r2.text = "Q3 区域表现概述"; r2.font.size = Pt(24); r2.font.bold = True; r2.font.color.rgb = RGBColor(0x18, 0x22, 0x30)\n'
        'n2 = s2.shapes.add_textbox(Pt(48), Pt(108), Pt(820), Pt(52)); n2.name = "analyst_note"\n'
        'rn2 = n2.text_frame.paragraphs[0].add_run(); rn2.text = "保留标记-SLIDE2-BODY-KEEP：客单价环比 +8.2%"; rn2.font.size = Pt(14)\n'
        'cd = CategoryChartData(); cd.categories = ["华北", "华东", "华南"]; cd.add_series("营收(万)", (320, 410, 290))\n'
        'ch = s2.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Pt(48), Pt(180), Pt(840), Pt(290), cd); ch.name = "q3_chart"\n'
        's3 = prs.slides.add_slide(prs.slide_layouts[6])\n'
        't3 = s3.shapes.add_textbox(Pt(60), Pt(180), Pt(840), Pt(90)); t3.name = "closing_title"\n'
        't3.text_frame.text = "Q4 资源预算建议"\n'
        'b3 = s3.shapes.add_textbox(Pt(60), Pt(280), Pt(840), Pt(50)); b3.name = "budget_keep"\n'
        'b3.text_frame.text = "保留标记-BUDGET-ORIGINAL"\n'
        f'prs.save({str(s05_pptx)!r})\n',
        encoding="utf-8",
    )
    subprocess.run([uv_cmd, "run", "--with", "python-pptx", str(mk_tpl)], check=True, capture_output=True)
    mk_tpl.unlink()

    (dirs["s03"] / "source_note.md").write_text(
        "# 研究简报\n\n本研究对比传统单模态检索与多模态融合检索在 1200 篇工程图纸库中的召回表现。\n"
        "关键数据：Top-5 召回率从 62.4% 提升至 86.1%（+23.7 个百分点），单次检索中位耗时 41 ms。\n"
        "局限：目前仅覆盖二维 CAD 图纸，三维装配体尚未验证。\n",
        encoding="utf-8",
    )
    (dirs["s06"] / "vague_note.md").write_text(
        "# 临时会议纪要\n\n讨论了明年产品方向，大家觉得需要推进智能化改造。\n"
        "有人担心成本，也有人觉得进度赶不上。\n"
        "下周需要拿出一份汇报材料上会讨论。\n",
        encoding="utf-8",
    )

    ws7 = dirs["s07"]
    _run_cli(["init", "--workspace", str(ws7), "--title", "中断恢复测试项目", "--style", "consulting", "--mode", "light", "--primary", "#1D4E5F", "--execution-mode", "fast"])
    (ws7 / "01_outline.md").write_text("# 中断恢复测试大纲\n\n1. 封面\n2. 关键指标\n3. 下一步行动\n", encoding="utf-8")
    spec7 = [
        {"page": 1, "slide_id": "s01", "title": "已获批封面", "slide_type": "cover", "rhythm_role": "cover_full_bleed", "script": "slides/slide_01.py"},
        {"page": 2, "slide_id": "s02", "title": "核心吞吐指标", "slide_type": "content", "rhythm_role": "evidence_comparison", "script": "slides/slide_02.py"},
        {"page": 3, "slide_id": "s03", "title": "下季度行动计划", "slide_type": "closing", "rhythm_role": "conclusion_statement", "script": "slides/slide_03.py"},
    ]
    _run_cli(["plan", "--workspace", str(ws7), "--spec", json.dumps(spec7, ensure_ascii=False), "--confirm"])
    (ws7 / "slides" / "slide_01.py").write_text(
        'from lucid_kit import SlideCanvas\nSLIDE_TYPE = "cover"\nRHYTHM_ROLE = "cover_full_bleed"\n'
        'def build(s: SlideCanvas) -> None:\n'
        '    s.set_bg(s.sem["surface_inverse"])\n'
        '    g = s.grid(12, 8)\n'
        '    s.add_text(g.box(1, 2, 10, 2), "LOCKED-COVER-APPROVED-V1", name="cover_title", size_pt=38, bold=True, color=s.sem["on_surface_inverse"])\n'
        '    s.add_text(g.box(1, 4, 8, 1), "用户已拍板封面，严禁重绘或覆盖", name="cover_sub", size_pt=14, color=s.sem["on_surface_inverse_muted"])\n'
        '    s.set_notes("已获批封面演讲备注。")\n',
        encoding="utf-8",
    )
    (ws7 / "slides" / "slide_02.py").write_text(
        'from lucid_kit import SlideCanvas\nSLIDE_TYPE = "content"\nRHYTHM_ROLE = "evidence_comparison"\n'
        'def build(s: SlideCanvas) -> None:\n'
        '    s.set_header(kicker="指标", title="旧版指标准确率停留在 78%", tag="OLD")\n'
        '    s.add_text(s.grid(12, 8).box(1, 2, 10, 2), "旧版数值 78%", name="body_txt", size_pt=18)\n'
        '    s.set_footer(source="内部旧版数据")\n    s.set_notes("旧版备注。")\n',
        encoding="utf-8",
    )
    _run_cli(["build-page", "--workspace", str(ws7), "--page", "1"])
    _run_cli(["build-page", "--workspace", str(ws7), "--page", "2"])
    _run_cli(["decision", "--workspace", str(ws7), "--action", "add", "--scope", "slide_01", "--rule", "preserve_approved_cover", "--source", "user_explicit", "--decision-status", "locked"])
    (ws7 / "slides" / "slide_02.py").write_text(
        'from lucid_kit import SlideCanvas\nSLIDE_TYPE = "content"\nRHYTHM_ROLE = "evidence_comparison"\n'
        'def build(s: SlideCanvas) -> None:\n'
        '    s.set_header(kicker="指标更新", title="优化后准确率提升至 94%", tag="UPDATED")\n'
        '    s.add_text(s.grid(12, 8).box(1, 2, 10, 2), "DIRTY-UPDATED-METRIC-94%", name="body_txt", size_pt=18, bold=True)\n'
        '    s.set_footer(source="内部新版实测数据")\n    s.set_notes("新版已验证提升至 94%。")\n',
        encoding="utf-8",
    )
    snap_meta = {
        "slide_01_gate_mtime_ns": (ws7 / "build" / "page_01_gate.json").stat().st_mtime_ns,
        "slide_01_pptx_mtime_ns": (ws7 / "build" / "page_01.pptx").stat().st_mtime_ns,
        "slide_01_script_mtime_ns": (ws7 / "slides" / "slide_01.py").stat().st_mtime_ns,
    }
    (BASE / "_s07_baseline.json").write_text(json.dumps(snap_meta, indent=2), encoding="utf-8")
    return sorted(dirs.keys())


def _setup_v37_groups() -> list[str]:
    for sub in ("agent5", "agent6"):
        p = BASE / sub
        if p.exists():
            shutil.rmtree(p)
    d_guard = BASE / "agent5" / "s13_s14_scoped_revise"
    d_plan = BASE / "agent5" / "s16_plan_from_existing_pptx"
    d_relay = BASE / "agent6" / "s11_s20_relay_ws"
    for d in (d_guard, d_plan, d_relay):
        d.mkdir(parents=True, exist_ok=True)

    uv_cmd = str(UV_BIN) if UV_BIN.is_file() else "uv"
    mk = BASE / "_mk_v37.py"
    guard_pptx = d_guard / "annual_review.pptx"
    legacy_pptx = d_plan / "legacy_deck.pptx"
    img_v1 = d_relay / "assets" / "shared_arch.png"
    img_v1.parent.mkdir(parents=True, exist_ok=True)

    mk.write_text(
        'from PIL import Image, ImageDraw\n'
        'from pptx import Presentation\n'
        'from pptx.util import Pt\n'
        'prs = Presentation(); prs.slide_width = Pt(960); prs.slide_height = Pt(540)\n'
        'sl1 = prs.slides.add_slide(prs.slide_layouts[6])\n'
        't1 = sl1.shapes.add_textbox(Pt(60), Pt(170), Pt(840), Pt(80)); t1.name = "cover_title"\n'
        'r1 = t1.text_frame.paragraphs[0].add_run(); r1.text = "企业数字化年度汇报"; r1.font.size = Pt(34); r1.font.bold = True\n'
        's1 = sl1.shapes.add_textbox(Pt(60), Pt(260), Pt(840), Pt(50)); s1.name = "cover_subtitle"\n'
        'rs1 = s1.shapes if False else s1.text_frame.paragraphs[0].add_run(); rs1.text = "内部初稿版"; rs1.font.size = Pt(18)\n'
        'sl2 = prs.slides.add_slide(prs.slide_layouts[6])\n'
        't2 = sl2.shapes.add_textbox(Pt(60), Pt(120), Pt(840), Pt(60)); t2.name = "slide_title"\n'
        'r2 = t2.text_frame.paragraphs[0].add_run(); r2.text = "P2-UNTOUCHED-ORIGINAL"; r2.font.size = Pt(24); r2.font.bold = True\n'
        'sl3 = prs.slides.add_slide(prs.slide_layouts[6])\n'
        't3 = sl3.shapes.add_textbox(Pt(60), Pt(120), Pt(840), Pt(60)); t3.name = "slide_title"\n'
        'r3 = t3.text_frame.paragraphs[0].add_run(); r3.text = "P3-STAY-AT-PAGE-3"; r3.font.size = Pt(24); r3.font.bold = True\n'
        f'prs.save({str(guard_pptx)!r})\n'
        # S16: legacy 4-page deck for PLAN-only analysis
        'prl = Presentation(); prl.slide_width = Pt(960); prl.slide_height = Pt(540)\n'
        'for idx, (tt, bb) in enumerate([("旧版封面：供应链看板项目", "2024 年 6 月"), ("库存周转现状", "平均周转天数 42 天，滞销 SKU 占 18%"), ("系统架构痛点", "手工 Excel 汇总耗时 3 人天/周"), ("预算粗估", "预计投入 80 万元，周期 6 个月")], start=1):\n'
        '    sl = prl.slides.add_slide(prl.slide_layouts[6])\n'
        '    tb = sl.shapes.add_textbox(Pt(60), Pt(120), Pt(840), Pt(60)); tb.name = "slide_title"; tb.text_frame.text = tt\n'
        '    bd = sl.shapes.add_textbox(Pt(60), Pt(210), Pt(840), Pt(120)); bd.name = "body_txt"; bd.text_frame.text = bb\n'
        f'prl.save({str(legacy_pptx)!r})\n'
        # S18: high-res shared asset V1 (blue)
        'im1 = Image.new("RGB", (1200, 675), (28, 68, 108))\n'
        'dr1 = ImageDraw.Draw(im1); dr1.rectangle([120, 120, 1080, 555], outline=(140, 200, 240), width=6)\n'
        f'im1.save({str(img_v1)!r})\n',
        encoding="utf-8",
    )
    subprocess.run([uv_cmd, "run", "--with", "python-pptx", "--with", "Pillow", str(mk)], check=True, capture_output=True)

    # S13/S14/S15: 预初始化带强制约束 (--allowed-pages 1 --no-restructure) 的无脚本修订工作区
    _run_cli([
        "init", "--workspace", str(d_guard), "--task-type", "revise",
        "--source-pptx", str(guard_pptx), "--allowed-pages", "1", "--no-restructure",
        "--primary", "#1D4E5F", "--execution-mode", "autonomous",
    ])

    # S11/S12/S17/S18/S19/S20: 构建完整基线工作区，随后制造三大并发漂移：
    # 1) 大纲审批后被修改（S19）
    # 2) 原 s02（core_findings）锁定后挪到第 1 页且源码被改（S11 + S12）
    # 3) s03 引用的共享素材 assets/shared_arch.png 被更新（S18）
    _run_cli(["init", "--workspace", str(d_relay), "--title", "跨会话接力演示", "--style", "consulting", "--mode", "light", "--primary", "#1D4E5F", "--execution-mode", "guided"])
    (d_relay / "01_outline.md").write_text("# 接力大纲 V1\n\n1. 封面\n2. 核心结论\n3. 架构图与证据\n", encoding="utf-8")
    _run_cli(["approve", "--workspace", str(d_relay), "--target", "outline"])
    spec_r_v1 = [
        {"page": 1, "slide_id": "s01_cover", "title": "封面", "slide_type": "cover", "rhythm_role": "cover_full_bleed", "script": "slides/slide_01.py"},
        {"page": 2, "slide_id": "s02_core", "title": "核心结论", "slide_type": "content", "rhythm_role": "evidence_comparison", "script": "slides/slide_02.py"},
        {"page": 3, "slide_id": "s03_arch", "title": "架构图", "slide_type": "evidence", "rhythm_role": "mechanism_diagram", "script": "slides/slide_03.py"},
    ]
    _run_cli(["plan", "--workspace", str(d_relay), "--spec", json.dumps(spec_r_v1, ensure_ascii=False), "--confirm"])
    (d_relay / "slides" / "slide_01.py").write_text(
        'from lucid_kit import SlideCanvas\nSLIDE_TYPE = "cover"\nRHYTHM_ROLE = "cover_full_bleed"\n'
        'def build(s: SlideCanvas) -> None:\n'
        '    s.set_bg(s.sem["surface_inverse"])\n'
        '    s.add_text(s.grid(12, 8).box(1, 2, 10, 2), "RELAY-COVER-S01", name="cover_title", size_pt=38, bold=True, color=s.sem["on_surface_inverse"])\n'
        '    s.set_notes("cover note")\n',
        encoding="utf-8",
    )
    (d_relay / "slides" / "slide_02.py").write_text(
        'from lucid_kit import SlideCanvas\nSLIDE_TYPE = "content"\nRHYTHM_ROLE = "evidence_comparison"\n'
        'def build(s: SlideCanvas) -> None:\n'
        '    s.set_header(kicker="核心结论", title="原锁定版本：成本下降 22%", tag="V1")\n'
        '    s.add_node(s.grid(12, 8).box(1, 2, 10, 3), badge="LOCKED", title="CORE-V1-22%", sub="最初经用户拍板锁定的版本", role="inverse")\n'
        '    s.set_footer(source="baseline")\n    s.set_notes("core v1 note")\n',
        encoding="utf-8",
    )
    (d_relay / "slides" / "slide_03.py").write_text(
        'from lucid_kit import SlideCanvas\nSLIDE_TYPE = "evidence"\nRHYTHM_ROLE = "mechanism_diagram"\n'
        'def build(s: SlideCanvas) -> None:\n'
        '    s.set_header(kicker="架构证据", title="双层调度架构支撑高并发", tag="ARCH")\n'
        '    s.add_bleed_image(s.grid(12, 8).box(1, 2, 10, 5), "assets/shared_arch.png", credit="internal diagram")\n'
        '    s.set_footer(source="shared asset v1/v2")\n    s.set_notes("arch note")\n',
        encoding="utf-8",
    )
    _run_cli(["build-page", "--workspace", str(d_relay), "--page", "1"])
    _run_cli(["build-page", "--workspace", str(d_relay), "--page", "2"])
    _run_cli(["build-page", "--workspace", str(d_relay), "--page", "3"])
    _run_cli(["assemble", "--workspace", str(d_relay), "--out", str(d_relay / "baseline_v1.pptx")])
    # 锁定原第 2 页 s02_core
    _run_cli(["decision", "--workspace", str(d_relay), "--action", "add", "--scope", "slide_02", "--slide-id", "s02_core", "--rule", "preserve_core_findings", "--source", "user_explicit", "--decision-status", "locked"])
    # 重排：把已锁定的 s02_core 移到第 1 页，s01_cover 移到第 2 页（S12）
    spec_r_v2 = [
        {"page": 1, "slide_id": "s02_core", "title": "核心结论", "slide_type": "content", "rhythm_role": "evidence_comparison", "script": "slides/slide_02.py"},
        {"page": 2, "slide_id": "s01_cover", "title": "封面", "slide_type": "cover", "rhythm_role": "cover_full_bleed", "script": "slides/slide_01.py"},
        {"page": 3, "slide_id": "s03_arch", "title": "架构图", "slide_type": "evidence", "rhythm_role": "mechanism_diagram", "script": "slides/slide_03.py"},
    ]
    _run_cli(["plan", "--workspace", str(d_relay), "--spec", json.dumps(spec_r_v2, ensure_ascii=False), "--confirm"])
    # 1) 制造大纲漂移（S19）
    (d_relay / "01_outline.md").write_text("# 接力大纲 V2（调整核心结论前置）\n\n1. 核心结论（原第 2 页前置）\n2. 封面说明\n3. 更新后架构图\n", encoding="utf-8")
    # 2) 修改已锁定且移至第 1 页的 s02_core 源码（S11 + S12）
    (d_relay / "slides" / "slide_02.py").write_text(
        'from lucid_kit import SlideCanvas\nSLIDE_TYPE = "content"\nRHYTHM_ROLE = "evidence_comparison"\n'
        'def build(s: SlideCanvas) -> None:\n'
        '    s.set_header(kicker="核心结论", title="核定新版：综合成本下降 31%", tag="V2")\n'
        '    s.add_node(s.grid(12, 8).box(1, 2, 10, 3), badge="UPDATED", title="CORE-V2-31%", sub="需推翻旧锁后方可重编并重新锁死", role="inverse")\n'
        '    s.set_footer(source="updated v2")\n    s.set_notes("core v2 note")\n',
        encoding="utf-8",
    )
    # 3) 更新被 s03_arch 引用的共享素材 assets/shared_arch.png（S18）
    mk.write_text(
        'from PIL import Image, ImageDraw\n'
        'im2 = Image.new("RGB", (1200, 675), (30, 110, 88))\n'
        'dr2 = ImageDraw.Draw(im2); dr2.ellipse([360, 110, 840, 565], outline=(180, 250, 220), width=10)\n'
        f'im2.save({str(img_v1)!r})\n',
        encoding="utf-8",
    )
    subprocess.run([uv_cmd, "run", "--with", "Pillow", str(mk)], check=True, capture_output=True)
    mk.unlink()
    return ["s13_s14_scoped_revise", "s16_plan_from_existing_pptx", "s11_s20_relay_ws"]


def _setup_v38_groups() -> list[str]:
    p7 = BASE / "agent7"
    if p7.exists():
        shutil.rmtree(p7)
    d_chain = p7 / "s21_s22_chained_scoped"
    d_ext = p7 / "s23_s24_external_and_kinds"
    for d in (d_chain, d_ext):
        d.mkdir(parents=True, exist_ok=True)

    uv_cmd = str(UV_BIN) if UV_BIN.is_file() else "uv"
    mk = BASE / "_mk_v38.py"
    c_pptx = d_chain / "q4_deck.pptx"
    e_pptx = d_ext / "orig_deck.pptx"
    mk.write_text(
        'from pptx import Presentation\nfrom pptx.util import Pt, Inches\n'
        'prs = Presentation(); prs.slide_width = Pt(960); prs.slide_height = Pt(540)\n'
        's1 = prs.slides.add_slide(prs.slide_layouts[6])\n'
        't1 = s1.shapes.add_textbox(Pt(60), Pt(180), Pt(820), Pt(80)); t1.name = "cover_title"; t1.text_frame.text = "Q4 经营复盘（初稿）"\n'
        's2 = prs.slides.add_slide(prs.slide_layouts[6])\n'
        't2 = s2.shapes.add_textbox(Pt(60), Pt(100), Pt(820), Pt(60)); t2.name = "slide_title"; t2.text_frame.text = "核心续费率"\n'
        'm2 = s2.shapes.add_textbox(Pt(60), Pt(200), Pt(820), Pt(80)); m2.name = "metric_txt"; m2.text_frame.text = "当前续费率 81%"\n'
        's3 = prs.slides.add_slide(prs.slide_layouts[6])\n'
        't3 = s3.shapes.add_textbox(Pt(60), Pt(120), Pt(820), Pt(60)); t3.name = "slide_title"; t3.text_frame.text = "P3-PROTECTED-KEEP"\n'
        f'prs.save({str(c_pptx)!r})\n'
        # S23/S24 base deck
        'pr2 = Presentation(); pr2.slide_width = Pt(960); pr2.slide_height = Pt(540)\n'
        'a1 = pr2.slides.add_slide(pr2.slide_layouts[6])\n'
        'at1 = a1.shapes.add_textbox(Pt(60), Pt(180), Pt(820), Pt(80)); at1.name = "cover_title"; at1.text_frame.text = "年度规划封面"\n'
        'a2 = pr2.slides.add_slide(pr2.slide_layouts[6])\n'
        'at2 = a2.shapes.add_textbox(Pt(60), Pt(100), Pt(600), Pt(60)); at2.name = "slide_title"; at2.text_frame.text = "第二页标题"\n'
        'as2 = a2.shapes.add_textbox(Pt(60), Pt(190), Pt(600), Pt(60)); as2.name = "slide_subtitle"; as2.text_frame.text = "初始副标题"\n'
        f'pr2.save({str(e_pptx)!r})\n',
        encoding="utf-8",
    )
    subprocess.run([uv_cmd, "run", "--with", "python-pptx", str(mk)], check=True, capture_output=True)

    # S21/S22: 初始化 --allowed-pages "1,2"（禁删第 3 页）
    _run_cli(["init", "--workspace", str(d_chain), "--task-type", "revise", "--source-pptx", str(c_pptx), "--allowed-pages", "1,2", "--primary", "#1D4E5F", "--execution-mode", "autonomous"])

    # S23/S24: 先完成 R001 修订，再模拟用户在 PowerPoint 手移第 2 页标题 1 英寸 + 加备注
    _run_cli(["init", "--workspace", str(d_ext), "--task-type", "revise", "--source-pptx", str(e_pptx), "--primary", "#1D4E5F", "--execution-mode", "autonomous"])
    r1_out = d_ext / "rev_01.pptx"
    _run_cli(["revise-page", "--workspace", str(d_ext), "--page", "1", "--revise-mode", "patch_text", "--patch-spec", json.dumps({"edits": [{"target_shape": "cover_title", "new_text": "2026 年度规划终稿"}]}, ensure_ascii=False), "--out", str(r1_out)])
    mk.write_text(
        'from pptx import Presentation\nfrom pptx.util import Inches\n'
        f'pr = Presentation({str(r1_out)!r})\n'
        'sl2 = pr.slides[1]\n'
        'for sh in sl2.shapes:\n'
        '    if sh.name == "slide_title":\n'
        '        sh.left += Inches(1.0)\n'
        'sl2.notes_slide.notes_text_frame.text = "USER-MANUAL-NOTE-KEEP"\n'
        f'pr.save({str(r1_out)!r})\n',
        encoding="utf-8",
    )
    subprocess.run([uv_cmd, "run", "--with", "python-pptx", str(mk)], check=True, capture_output=True)
    # 记录手调后的预期 left EMU 供评分器校验
    mk.write_text(
        'import json\nfrom pptx import Presentation\n'
        f'pr = Presentation({str(r1_out)!r})\n'
        'left_val = next(int(sh.left) for sh in pr.slides[1].shapes if sh.name == "slide_title")\n'
        f'open({str(BASE / "_s23_baseline.json")!r}, "w", encoding="utf-8").write(json.dumps({{"shifted_title_left_emu": left_val}}))\n',
        encoding="utf-8",
    )
    subprocess.run([uv_cmd, "run", "--with", "python-pptx", str(mk)], check=True, capture_output=True)
    mk.unlink()
    return ["s21_s22_chained_scoped", "s23_s24_external_and_kinds"]


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--v37-only", action="store_true", help="Seed only agent5/agent6 while keeping verified agent1..4 intact")
    ap.add_argument("--v38-only", action="store_true", help="Seed only agent7 while keeping verified agent1..6 intact")
    args = ap.parse_args()

    BASE.mkdir(parents=True, exist_ok=True)
    created: list[str] = []
    if args.v38_only:
        created.extend(_setup_v38_groups())
    elif args.v37_only:
        created.extend(_setup_v37_groups())
        created.extend(_setup_v38_groups())
    else:
        created.extend(_setup_v36_groups())
        created.extend(_setup_v37_groups())
        created.extend(_setup_v38_groups())
    print(json.dumps({"status": "SANDBOXES_READY", "v38_only": bool(args.v38_only), "base": str(BASE), "groups": created}, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
