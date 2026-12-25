#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
build_style_comparison.py — 使用完全相同主色（#1D4E5F）渲染四种风格的构图文法对比图。
"""

from __future__ import annotations

import json
import os
import pathlib
import shutil
import subprocess
import sys

REPO_ROOT = pathlib.Path(__file__).resolve().parents[1]
SKILL_SCRIPTS = REPO_ROOT / "skills" / "lucid-pptx" / "scripts"
OUT_ROOT = pathlib.Path(__file__).resolve().parent / "style_grammar_comparison"
SHARED_COLOR = "#1D4E5F"


def _cli_cmd(*args: str) -> list[str]:
    uv = shutil.which("uv")
    if not uv:
        cand = pathlib.Path.home() / ".local" / "bin" / ("uv.exe" if os.name == "nt" else "uv")
        uv = str(cand) if cand.is_file() else None
    if uv:
        return [uv, "run", str(SKILL_SCRIPTS / "deck_cli.py"), *args]
    return [sys.executable, "-B", "-X", "utf8", str(SKILL_SCRIPTS / "deck_cli.py"), *args]

SLIDE_BUILDERS = {
    "editorial": '''from lucid_kit import SlideCanvas
SLIDE_TYPE = "evidence"
RHYTHM_ROLE = "editorial_asymmetric"
def build(s: SlideCanvas) -> None:
    s.set_header(kicker="FEATURE · 01 / 构图测试", title="同一主色下，四种风格必须拥有完全不同的骨架语言")
    g = s.grid(12, 8, col_gap=22, row_gap=14)
    s.add_hero_metric(g.box(1, 1, 4, 4), value="4 种", label="独立页面语法", sub="非对称跨栏与杂志斜体图注", value_pt=60)
    s.add_editorial_caption(g.box(1, 5, 4, 3), "Editorial 依赖左上短横杠、宽留白与斜体侧注，克制地拉开标题与证据层级。", lead="图注说明")
    s.add_vrule(g.vsplit_x(4), g.top, g.height - 6, color=s.sem["hairline"])
    s.add_native_chart(g.box(5, 1, 8, 8), {
        "chart_type": "column_clustered", "focal_index": 2, "show_legend": False,
        "categories": ["基线 A", "基线 B", "推荐方案"],
        "series": [{"name": "得分", "values": [61, 72, 89]}],
        "y_min": 0, "y_max": 100, "show_data_labels": True, "data_label_format": '0"%"',
    }, title="统一主题色 #1D4E5F · Editorial 骨架示例", caption="模拟对比数据；焦点柱采用主题强调色，其余对照压灰。")
    s.set_footer(source="风格对比实验 · Editorial")
''',
    "academic": '''from lucid_kit import SlideCanvas
SLIDE_TYPE = "evidence"
RHYTHM_ROLE = "academic_evidence"
def build(s: SlideCanvas) -> None:
    s.set_header(kicker="2.1  实证对比与统计检验", tag="RQ1 · METHOD", title="同一主色下，学术风以结构化标签与三线表建立清晰秩序")
    g = s.grid(12, 8, col_gap=18, row_gap=12, bottom_pad=48)
    s.add_native_table(g.box(1, 1, 7, 7), {
        "headers": ["模型条件", "准确率", "Macro-F1", "显著性"],
        "rows": [["CSP + LDA", "64.2%", "0.62", "ref."], ["EEGNet 端到端", "71.8%", "0.70", "p=0.02"], ["黎曼切空间 (完整)", "79.4%", "0.78", "p<0.001"]],
        "col_widths": [0.36, 0.22, 0.22, 0.20], "highlight_cells": [[2, 0], [2, 1], [2, 2], [2, 3]], "compact": False, "font_pt": 11.8,
    }, title="(a) 跨被试平均解码表现", caption="模拟基准（n = 18）；双侧 Wilcoxon 符号秩检验。")
    s.add_native_chart(g.box(8, 1, 5, 7), {
        "chart_type": "column_clustered", "focal_index": 2, "show_legend": False,
        "categories": ["CSP", "EEGNet", "Riemann"],
        "series": [{"name": "Acc", "values": [64.2, 71.8, 79.4]}],
        "y_min": 40, "y_max": 90, "show_data_labels": True, "data_label_format": '0.0"%"',
    }, title="(b) 准确率趋势", caption="误差与被试配对详见完整报告。")
    s.add_citation_strip("数据性质：模拟基准示意 · 交叉验证：留一被试 (LOSO, n = 18) · 参考：Barachant et al., IEEE TBME 2012")
    s.set_footer(source="风格对比实验 · Academic")
''',
    "consulting": '''from lucid_kit import SlideCanvas
SLIDE_TYPE = "evidence"
RHYTHM_ROLE = "consulting_matrix"
def build(s: SlideCanvas) -> None:
    s.set_header(kicker="EXECUTIVE SUMMARY", tag="KEY FINDING", title="同一主色下，咨询风用锚柱、卡片矩阵与结论条推动决策", subtitle="所有对照共享主色 #1D4E5F，仅切换构图文法与组件语义")
    g = s.grid(12, 8, col_gap=16, row_gap=12, bottom_pad=56)
    s.add_card(g.box(1, 1, 4, 3), badge="DRIVER 01", title="结论先行", body="左侧竖向锚柱把视线直接钉在行动标题上。", role="alt")
    s.add_card(g.box(5, 1, 4, 3), badge="DRIVER 02", title="结构分区", body="微底块卡片区分论据与假设，避免文字墙。", role="accent_soft")
    s.add_card(g.box(9, 1, 4, 3), badge="DRIVER 03", title="强对比聚焦", body="反色重点卡明确突出唯一优先方案。", role="inverse")
    s.add_native_table(g.box(1, 4, 12, 5), {
        "headers": ["方案选项", "实施周期", "预期收益", "风险等级"],
        "rows": [["方案 A · 维持现状", "0 周", "基准", "高（持续漂移）"], ["方案 B · 渐进重构", "6 周", "+18%", "中"], ["方案 C · 语义闭环", "4 周", "+34%", "低"]],
        "highlight_cells": [[2, 0], [2, 2], [2, 3]], "compact": True, "font_pt": 11.8,
    }, title="决策权衡矩阵", caption="模拟评审矩阵；最终推荐见底部行动条。")
    s.add_takeaway_bar("优先推进方案 C，在 4 周内完成质量门禁与视觉语法闭环。", label="DECISION")
    s.set_footer(source="风格对比实验 · Consulting")
''',
    "keynote": '''from lucid_kit import SlideCanvas
from pptx.enum.text import PP_ALIGN
SLIDE_TYPE = "content"
RHYTHM_ROLE = "keynote_statement"
def build(s: SlideCanvas) -> None:
    s.set_header(kicker="KEYNOTE MOMENT", title="设计不是换一种颜色")
    g = s.grid(12, 8, col_gap=18, row_gap=14)
    s.add_statement(g.box(1, 1, 12, 5), "真正决定观感的，\\n是留白、比例与叙事节奏。", sub="Keynote 语法剥离所有发丝线与装饰框，让核心判断占据绝对视觉中心。", size_pt=38.0, align=PP_ALIGN.LEFT)
    s.add_hero_metric(g.box(1, 6, 4, 2), value="1 : 10", label="", sub="极端字号尺度反差", value_pt=46)
    s.set_footer(source="风格对比实验 · Keynote")
''',
}


def main() -> int:
    OUT_ROOT.mkdir(parents=True, exist_ok=True)
    png_paths: list[pathlib.Path] = []
    labels: list[str] = []
    for style in ("editorial", "academic", "consulting", "keynote"):
        ws = OUT_ROOT / style
        subprocess.run(_cli_cmd(
            "init",
            "--workspace", str(ws), "--title", f"Style {style}",
            "--style", style, "--mode", "light",
            "--primary", SHARED_COLOR, "--execution-mode", "autonomous",
        ), check=True)
        (ws / "slides" / "slide_01.py").write_text(SLIDE_BUILDERS[style], encoding="utf-8")
        subprocess.run(_cli_cmd(
            "build-page",
            "--workspace", str(ws), "--page", "1", "--render",
        ), check=True)
        p = ws / "renders" / "slide_01.png"
        png_paths.append(p)
        labels.append(f"{style.upper()}  ·  same primary {SHARED_COLOR}")

    sys.path.insert(0, str(SKILL_SCRIPTS))
    from render_qa import build_contact_sheet
    cs_path = OUT_ROOT / "style_comparison_sheet.png"
    build_contact_sheet(png_paths, cs_path, labels=labels, cols=2, thumb_w=760, thumb_h=428, title=f"FOUR STYLES · IDENTICAL PRIMARY COLOR ({SHARED_COLOR})")
    print(json.dumps({"status": "OK", "contact_sheet": str(cs_path)}, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
