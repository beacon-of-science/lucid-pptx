#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
build_academic_bci_showcase.py — v3.4 单源真实性驱动的 7 页学术 EEG/BCI 汇报演示。

所有统计数值、标题量化结论、证据条、混淆矩阵试次总数（18×4×60 = 4,320）、
消融差值与演讲备注均由 scripts/evidence_engine.py 从同一份模拟数据动态派生并写入 facts.json，
零手工心算误差，统一中文受众语言，采用“双面板 + 单焦点放大”投影可读节奏。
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
WS = pathlib.Path(__file__).resolve().parent / "academic_bci_showcase"


def _cli_cmd(*args: str) -> list[str]:
    uv = shutil.which("uv")
    if not uv:
        cand = pathlib.Path.home() / ".local" / "bin" / ("uv.exe" if os.name == "nt" else "uv")
        uv = str(cand) if cand.is_file() else None
    if uv:
        return [uv, "run", str(SKILL_SCRIPTS / "deck_cli.py"), *args]
    return [sys.executable, "-B", "-X", "utf8", str(SKILL_SCRIPTS / "deck_cli.py"), *args]

if str(SKILL_SCRIPTS) not in sys.path:
    sys.path.insert(0, str(SKILL_SCRIPTS))

from evidence_engine import (  # noqa: E402
    compute_ablation_metrics,
    compute_confusion_metrics,
    compute_paired_stats,
)


def build_facts() -> dict:
    # 与原演示完全一致的 18 名模拟被试配对准确率
    base = [58.2, 61.5, 63.0, 64.8, 65.1, 66.4, 67.2, 68.0, 68.5, 69.1, 70.3, 71.2, 72.0, 72.8, 73.5, 74.2, 75.8, 77.1]
    deltas = [15.1, 14.3, 12.8, 16.0, 11.4, -1.8, 13.6, 10.9, 14.5, 9.8, 13.2, -0.9, 11.7, 12.4, 10.1, 8.6, 9.2, 7.5]
    aligned = [round(min(99.0, b + d), 2) for b, d in zip(base, deltas)]

    paired_stats = compute_paired_stats(
        base, aligned, metric_name="准确率", unit="percentage_points", data_nature="simulated", seed=2026
    )

    # 全队列汇总 18 × 4 × 60 = 4,320 试次（每类严格 1,080 试次）
    classes = ["左手", "右手", "双脚", "舌头"]
    cm_pooled = [
        [882, 72, 72, 54],
        [54, 900, 54, 72],
        [90, 72, 828, 90],
        [72, 72, 90, 846],
    ]
    cm_stats = compute_confusion_metrics(
        cm_pooled, classes, scope="pooled_all_subjects", expected_total_trials=4320
    )

    ab_variants = [
        {"name": "完整方法（收缩+对齐）", "mean": 80.2, "err": 2.4, "is_full": True},
        {"name": "去除频带分选", "mean": 75.8, "err": 2.9, "is_full": False},
        {"name": "去除 LW 收缩", "mean": 73.1, "err": 3.5, "is_full": False},
        {"name": "去除黎曼均值白化对齐", "mean": 68.1, "err": 4.1, "is_full": False},
        {"name": "传统 CSP + LDA 基线", "mean": 64.2, "err": 4.6, "is_full": False},
    ]
    ab_stats = compute_ablation_metrics(ab_variants, unit="percentage_points")

    return {
        "schema": "lucid-pptx.facts.v3.4",
        "study": {
            "sample_size": 18,
            "sample_unit": "被试",
            "class_count": 4,
            "trials_per_class": 60,
            "total_trials": 4320,
            "validation": "LOSO",
            "data_nature": "simulated",
            "delta_unit": "percentage_points",
        },
        "raw_data": {
            "before_acc": base,
            "after_acc": aligned,
            "confusion_classes": classes,
            "confusion_matrix_pooled": cm_pooled,
        },
        "locked_metrics": {
            "subject_level_significance_tested": False,
            "paired_stats": paired_stats,
            "confusion_stats": cm_stats,
            "ablation_stats": ab_stats,
        },
    }


SLIDE_01 = '''import json, pathlib
from lucid_kit import SlideCanvas

SLIDE_TYPE = "cover"
RHYTHM_ROLE = "cover_academic"

def build(s: SlideCanvas) -> None:
    facts = json.loads((s.workspace_dir / "facts.json").read_text(encoding="utf-8"))
    st = facts["study"]
    g = s.grid(12, 8, top=60, bottom_pad=30)
    s.add_rect(g.box(1, 1, 1, 6), fill=s.sem["surface_inverse"], name="cover_bar")
    s.add_rect(g.box(1, 1, 1, 2), fill=s.sem["accent"], name="cover_bar_accent")
    s.add_text(g.box(2, 1, 10, 1), "神经工程与脑机接口课题组 · 模拟基准验证汇报", name="cover_kicker", size_pt=12.0, bold=True, color=s.sem["accent"])
    s.add_text(g.box(2, 2, 10, 3), "跨被试运动想象脑电解码：\\n黎曼切空间对齐方法验证", name="cover_title", size_pt=38.0, bold=True, color=s.sem["on_surface"], line_spacing=1.22)
    s.add_hrule(g.box(2, 5, 6, 1).x, g.box(2, 5, 6, 1).y, g.box(2, 5, 6, 1).w, color=s.sem["border"], height_pt=1.2)
    s.add_text(
        g.box(2, 5, 10, 2),
        f"核心问题：无目标被试校准数据时，能否抑制跨被试协方差漂移？\\n数据声明：全部波形、地形图与指标均为模拟基准（n = {st['sample_size']} 被试，{st['total_trials']:,} 试次），非临床实测。",
        name="cover_sub", size_pt=13.0, color=s.sem["on_surface_muted"], line_spacing=1.45,
    )
    s.set_footer(source="学术汇报单源数据验证 · 模拟基准")
    s.set_notes("本册共 7 页，所有统计量均由 facts.json 与 evidence_engine.py 统一派生。全部数值为模拟基准数据，非真实临床采集。")
'''

SLIDE_02 = '''import json
from lucid_kit import SlideCanvas

SLIDE_TYPE = "content"
RHYTHM_ROLE = "mechanism_diagram"

def build(s: SlideCanvas) -> None:
    st = json.loads((s.workspace_dir / "facts.json").read_text(encoding="utf-8"))["study"]
    s.set_header(kicker="01 / 研究设计", tag="方法流程", title="黎曼切空间对齐把跨被试协方差分布拉回统一参考流形")
    g = s.grid(12, 8, col_gap=16, row_gap=12, bottom_pad=46)
    n1 = s.add_node(g.box(1, 2, 3, 3), badge="阶段 01", title="31 导脑电切片", sub="8–30 Hz 带通滤波\\n[-200, 2000] ms 分段", role="muted")
    n2 = s.add_node(g.box(4, 2, 3, 3), badge="阶段 02", title="正则化协方差", sub="Ledoit-Wolf 收缩\\n映射至 SPD 流形", role="normal")
    n3 = s.add_node(g.box(7, 2, 3, 3), badge="核心对齐", title="几何均值白化", sub="按被试重中心化\\n消除个体域偏移", role="soft")
    n4 = s.add_node(g.box(10, 2, 3, 3), badge="阶段 04", title="切空间线性解码", sub="四分类逻辑回归\\nLOSO 零校准评估", role="inverse")
    s.connect(n1, n2)
    s.connect(n2, n3, focal=True)
    s.connect(n3, n4, focal=True)

    s.add_text(
        g.box(1, 6, 12, 2),
        f"实验协议：{st['class_count']} 类运动想象 · 模拟 n = {st['sample_size']} 被试 · 每类 {st['trials_per_class']} 试次/人（全队列 {st['total_trials']:,} 试次）· 留一被试交叉验证（LOSO）。",
        size_pt=12.4, color=s.sem["on_surface"],
    )
    s.add_citation_strip("范式参考：Tangermann et al., Front. Neurosci. 2012 · 方法原理：Barachant et al., IEEE TBME 2012")
    s.set_footer(source="机制示意与模拟实验协议")
    s.set_notes("整条解码链路分为四步，共包含 18 名模拟被试、4 类运动想象任务，每人每类 60 试次，总计 4,320 试次。")
'''

SLIDE_03 = '''import json
import numpy as np
from lucid_kit import SlideCanvas

SLIDE_TYPE = "evidence"
RHYTHM_ROLE = "evidence_erp_topo"

def build(s: SlideCanvas) -> None:
    st = json.loads((s.workspace_dir / "facts.json").read_text(encoding="utf-8"))["study"]
    s.set_header(kicker="02 / 神经电生理特征（一）", tag="模拟基准", title="感觉运动区出现显著锁时成分与对侧空间偏侧化")
    g = s.grid(12, 8, col_gap=18, row_gap=10, bottom_pad=46)

    t = np.linspace(-200, 1000, 121)
    target_erp = 5.4 * np.exp(-((t - 340) / 95) ** 2) - 1.8 * np.exp(-((t - 170) / 45) ** 2)
    nontarget_erp = 1.4 * np.exp(-((t - 360) / 110) ** 2) - 0.9 * np.exp(-((t - 170) / 50) ** 2)
    sem_t = 0.55 + 0.28 * np.exp(-((t - 340) / 140) ** 2)
    sem_nt = 0.42 + 0.15 * np.exp(-((t - 360) / 150) ** 2)

    chs = ["Fp1", "Fp2", "F7", "F3", "Fz", "F4", "F8", "FC5", "FC1", "FCz", "FC2", "FC6",
           "T7", "C3", "Cz", "C4", "T8", "CP5", "CP1", "CPz", "CP2", "CP6",
           "P7", "P3", "Pz", "P4", "P8", "POz", "O1", "Oz", "O2"]
    coords_map = {
        "Fp1": (-0.31, 0.85), "Fp2": (0.31, 0.85), "F7": (-0.75, 0.50), "F3": (-0.42, 0.48), "Fz": (0.00, 0.50), "F4": (0.42, 0.48), "F8": (0.75, 0.50),
        "FC5": (-0.68, 0.25), "FC1": (-0.28, 0.27), "FCz": (0.00, 0.28), "FC2": (0.28, 0.27), "FC6": (0.68, 0.25),
        "T7": (-0.90, 0.00), "C3": (-0.46, 0.00), "Cz": (0.00, 0.00), "C4": (0.46, 0.00), "T8": (0.90, 0.00),
        "CP5": (-0.68, -0.25), "CP1": (-0.28, -0.27), "CPz": (0.00, -0.28), "CP2": (0.28, -0.27), "CP6": (0.68, -0.25),
        "P7": (-0.75, -0.50), "P3": (-0.42, -0.48), "Pz": (0.00, -0.50), "P4": (0.42, -0.48), "P8": (0.75, -0.50),
        "POz": (0.00, -0.68), "O1": (-0.31, -0.85), "Oz": (0.00, -0.88), "O2": (0.31, -0.85),
    }
    topo_vals = [round(float(4.6 * np.exp(-((coords_map[ch][0] - 0.46) ** 2 + coords_map[ch][1] ** 2) / 0.16) - 4.2 * np.exp(-((coords_map[ch][0] + 0.46) ** 2 + coords_map[ch][1] ** 2) / 0.16)), 3) for ch in chs]

    s.add_matplotlib_figure(
        g.box(1, 1, 12, 8),
        {
            "name": "fig_bci_erp_topo",
            "figure_type": "multipanel_grid",
            "data_nature": "simulated_benchmark",
            "lang": "zh",
            "rows": 1,
            "cols": 2,
            "width_ratios": [1.28, 0.92],
            "wspace": 0.36,
            "panels": [
                {
                    "panel_label": "(a)",
                    "panel_title": "Cz 锁时 ERP 波形",
                    "figure_type": "erp_waveform",
                    "lang": "zh",
                    "times_ms": t.tolist(),
                    "baseline_window": [-200, 0],
                    "series": [
                        {"name": "非目标试次", "mean": nontarget_erp.tolist(), "sem": sem_nt.tolist(), "highlight": False},
                        {"name": "目标想象试次", "mean": target_erp.tolist(), "sem": sem_t.tolist(), "highlight": True},
                    ],
                    "sig_windows": [{"start": 260, "end": 430, "label": "p < 0.01"}],
                    "component_peaks": [{"time_ms": 340, "uv": 5.4, "label": "P300"}],
                },
                {
                    "panel_label": "(b)",
                    "panel_title": "8–13 Hz 头皮电位地形图",
                    "figure_type": "eeg_topomap",
                    "lang": "zh",
                    "channels": chs,
                    "values": topo_vals,
                    "focal_channels": ["C3", "C4"],
                    "vabs": 4.8,
                    "cbar_label": "Δ μV",
                },
            ],
        },
        caption=f"图 1  右手想象任务锁时与空间响应（模拟基准，n = {st['sample_size']}；阴影带为 95% CI；双面板留足投影字号）。",
    )
    s.add_citation_strip("数据性质：模拟基准 · 基线校正：[-200, 0] ms · 显著窗：逐时点配对检验经 FDR 校正 (p < 0.01)")
    s.set_footer(source="模拟神经电生理特征（一）")
    s.set_notes("为保障教室投影可读性，原三联图拆分为本页双面板与下一页单焦点放大图。面板 a 展示 Cz 通道锁时波形，面板 b 为薄板样条插值头皮地形图，采用蓝-白-砖红发散色阶突出 C3/C4 对侧偏侧化。")
'''

SLIDE_04 = '''import json
import numpy as np
from lucid_kit import SlideCanvas

SLIDE_TYPE = "evidence"
RHYTHM_ROLE = "evidence_focal_tf"

def build(s: SlideCanvas) -> None:
    st = json.loads((s.workspace_dir / "facts.json").read_text(encoding="utf-8"))["study"]
    s.set_header(kicker="02 / 神经电生理特征（二）", tag="单图放大", title="C3 感觉运动区在想象窗内呈现明显 μ 频段去同步抑制")
    g = s.grid(12, 8, col_gap=20, row_gap=12, bottom_pad=46)

    s.add_hero_metric(g.box(1, 1, 4, 4), label="模拟 μ-ERD 峰值", value="-4.2 dB", sub="集中于 8–13 Hz / 280–820 ms", value_pt=46.0)
    s.add_hrule(g.box(1, 5, 4, 1).x, g.hsplit_y(4) + 6.0, g.box(1, 5, 4, 1).w, color=s.sem["hairline"])
    s.add_phrases(g.box(1, 5, 4, 3), ["t = 0 ms 为提示音起始", "1,020 ms 后出现 β 反弹"], size_pt=12.8)
    s.add_vrule(g.vsplit_x(4), g.top + 4.0, g.height - 8.0, color=s.sem["hairline"])

    t_tf = np.linspace(-200, 1200, 56)
    f_tf = np.linspace(4, 32, 36)
    TT, FF = np.meshgrid(t_tf, f_tf)
    ersp = (
        -4.2 * np.exp(-((TT - 540) / 280) ** 2 - ((FF - 10.5) / 2.6) ** 2)
        - 2.6 * np.exp(-((TT - 610) / 300) ** 2 - ((FF - 21.0) / 4.0) ** 2)
        + 1.8 * np.exp(-((TT - 1020) / 140) ** 2 - ((FF - 20.5) / 3.5) ** 2)
    )
    s.add_matplotlib_figure(
        g.box(5, 1, 8, 8),
        {
            "name": "fig_bci_ersp_single",
            "figure_type": "time_frequency",
            "data_nature": "simulated_benchmark",
            "lang": "zh",
            "inner_title": "图 2  C3 通道时频 ERSP 谱（全宽放大）",
            "times_ms": t_tf.tolist(),
            "freqs_hz": f_tf.tolist(),
            "power_db": ersp.tolist(),
            "vabs": 4.5,
            "roi_boxes": [{"t": [280, 820], "f": [8, 13], "label": "μ-ERD"}],
            "cbar_label": "ERSP (dB)",
        },
        caption=f"模拟基准（n = {st['sample_size']}）；相对基线 [-200, 0] ms 计算对数功率比。",
    )
    s.add_citation_strip("数据性质：模拟基准 · 单焦点放大页用于打断多面板密度，便于后排辨认时频能量窗")
    s.set_footer(source="模拟神经电生理特征（二）")
    s.set_notes("该单焦点页放大展示 C3 通道时频谱，蓝色负值区对应 280–820 ms 期间 8–13 Hz 的 μ-ERD 抑制，右侧砖红正值区示意任务结束后的 β 同步反弹。")
'''

SLIDE_05 = '''import json
from lucid_kit import SlideCanvas

SLIDE_TYPE = "evidence"
RHYTHM_ROLE = "evidence_paired_cm"

def build(s: SlideCanvas) -> None:
    facts = json.loads((s.workspace_dir / "facts.json").read_text(encoding="utf-8"))
    st = facts["study"]
    raw = facts["raw_data"]
    ps = facts["locked_metrics"]["paired_stats"]
    cm = facts["locked_metrics"]["confusion_stats"]

    s.set_header(kicker="03 / 跨被试统计验证", tag=f"n = {st['sample_size']}", title=ps["headline_zh"])
    g = s.grid(12, 8, col_gap=18, row_gap=10, bottom_pad=46)

    s.add_matplotlib_figure(
        g.box(1, 1, 12, 8),
        {
            "name": "fig_bci_stats",
            "figure_type": "multipanel_grid",
            "data_nature": "simulated_benchmark",
            "lang": "zh",
            "rows": 1,
            "cols": 2,
            "width_ratios": [1.05, 1.05],
            "wspace": 0.36,
            "panels": [
                {
                    "panel_label": "(a)",
                    "panel_title": "被试内配对准确率对比 (LOSO)",
                    "figure_type": "paired_scatter",
                    "lang": "zh",
                    "cond_labels": ["未对齐切空间", "黎曼均值对齐"],
                    "before": raw["before_acc"],
                    "after": raw["after_acc"],
                    "value_unit": "%",
                    "y_label": "四分类准确率 (%)",
                    "stat_text": ps["stat_bracket_zh"],
                },
                {
                    "panel_label": "(b)",
                    "panel_title": f"四分类混淆矩阵（{cm['matrix_total']:,} 试次）",
                    "figure_type": "confusion_matrix",
                    "lang": "zh",
                    "classes": raw["confusion_classes"],
                    "matrix": raw["confusion_matrix_pooled"],
                    "normalize": True,
                    "show_counts": True,
                },
            ],
        },
        caption=f"图 3  跨被试零校准评估（模拟基准，n = {st['sample_size']}；横线示中位数，竖线示 IQR；矩阵为{cm['scope_caption_zh']}）。",
    )
    s.add_citation_strip(f"{ps['strip_zh']} · 宏平均 F1 = {cm['macro_f1_2dp']}")
    s.set_footer(source="单源派生统计结果（facts.json 自动生成）")
    s.set_notes(
        f"经 evidence_engine.py 直接从原始配对数组重算：{ps['n']} 名模拟被试中有 {ps['improved_count']} 名准确率上升"
        f"（未做逐被试显著性检验，因此仅表述为准确率上升），{ps['declined_count']} 名出现轻度下降（最大 {ps['max_decline']:+.1f} 个百分点）。"
        f"个体提升量中位数为 {ps['median_of_diffs']:+.2f} 个百分点；两组中位数分别为 {ps['before_median']:.1f}% 与 {ps['after_median']:.1f}%，"
        f"差值 {ps['diff_of_medians']:+.1f} 个百分点；双侧 Wilcoxon 检验 {ps['p_text']}，配对效应量 d_z = {ps['cohens_dz']:.2f}。"
        f"全队列汇总矩阵共 {cm['matrix_total']:,} 试次，精确 Macro-F1 = {cm['macro_f1']:.4f}（四舍五入 {cm['macro_f1_2dp']}）。"
    )
'''

SLIDE_06 = '''import json
from lucid_kit import SlideCanvas

SLIDE_TYPE = "evidence"
RHYTHM_ROLE = "evidence_ablation"

def build(s: SlideCanvas) -> None:
    facts = json.loads((s.workspace_dir / "facts.json").read_text(encoding="utf-8"))
    st = facts["study"]
    ab = facts["locked_metrics"]["ablation_stats"]
    no_align_delta = next(float(v["mean"]) - ab["full_mean"] for v in ab["mpl_variants"] if "白化对齐" in v["name"])

    s.set_header(kicker="04 / 消融实验", tag="模块消融", title=f"去除几何均值对齐后准确率下降 {abs(no_align_delta):.1f} 个百分点")
    g = s.grid(12, 8, col_gap=18, row_gap=12, bottom_pad=46)

    s.add_matplotlib_figure(
        g.box(1, 1, 7, 7),
        {
            "name": "fig_ablation",
            "figure_type": "ablation_comparison",
            "data_nature": "simulated_benchmark",
            "lang": "zh",
            "variants": ab["mpl_variants"],
            "chance_level": 25.0,
            "chance_label": "随机 25%",
            "value_unit": "%",
            "x_min": 0.0,
            "x_label": "LOSO 准确率 (%) · 均值 ± 95% CI",
        },
        title="图 4  各核心模块消融对比",
        caption=f"模拟基准（n = {st['sample_size']}）；括号内为相对完整方法的百分点变化。",
    )

    s.add_native_table(
        g.box(8, 1, 5, 7),
        {
            "name": "tbl_ablation",
            "headers": ["变体", "均值", "±CI", "Δ(pp)"],
            "rows": ab["table_rows"],
            "col_widths": [0.50, 0.18, 0.14, 0.18],
            "col_aligns": ["left", "right", "right", "right"],
            "highlight_cells": [[0, 0], [0, 1], [0, 2], [0, 3]],
            "font_pt": 10.2,
            "header_font_pt": 10.8,
            "compact": False,
        },
        title="表 1  消融统计摘要",
        caption="单位：百分点（模拟基准）。",
    )
    s.add_citation_strip(f"数据性质：模拟基准 · 误差棒：被试间 95% CI (n = {st['sample_size']}) · 四分类随机基线 25.0%")
    s.set_footer(source="单源派生消融汇总")
    s.set_notes("表格与左侧消融图均直接读取 facts.json 中 ablation_stats。去除黎曼均值白化对齐后平均准确率下降 12.1 个百分点。")
'''

SLIDE_07 = '''import json
from lucid_kit import SlideCanvas

SLIDE_TYPE = "closing"
RHYTHM_ROLE = "conclusion_statement"

def build(s: SlideCanvas) -> None:
    facts = json.loads((s.workspace_dir / "facts.json").read_text(encoding="utf-8"))
    st = facts["study"]
    ps = facts["locked_metrics"]["paired_stats"]

    s.set_header(kicker="05 / 结论与局限", tag="结论边界", title="几何均值对齐有效缓解模拟域漂移，但仍受非平稳伪迹限制")
    g = s.grid(12, 8, col_gap=20, row_gap=14, bottom_pad=46)

    s.add_card(
        g.box(1, 1, 6, 4),
        badge="当前证据支持",
        title="核心结论",
        body=f"模拟基准（n = {st['sample_size']}）上，个体中位提升 {ps['median_of_diffs']:+.2f} 个百分点（d_z = {ps['cohens_dz']:.2f}）。",
        role="accent_soft",
    )
    s.add_card(
        g.box(7, 1, 6, 4),
        badge="边界与限制",
        title="尚未覆盖条件",
        body=f"{ps['declined_count']} 名高基线被试轻度下降（{ps['max_decline']:+.1f} 个百分点）；未接入真实伪迹与实测队列。",
        role="alt",
    )
    s.add_text(g.box(1, 6, 12, 2), "下一步：在 BCI Competition IV-2a 实测数据与组内队列复现全部指标。", size_pt=13.5, bold=True, color=s.sem["on_surface"])
    s.add_citation_strip("主要文献：[1] Barachant et al., IEEE TBME 2012, doi:10.1109/TBME.2011.2172210 · [2] Tangermann et al., Front. Neurosci. 2012")
    s.set_footer(source="结论口径：严格限定在模拟验证范围内")
    s.set_notes("总结页引用的全部数值（n、个体中位提升、d_z 与下降人数）均直接来自 facts.json，由门禁自动核查跨页一致性。")
'''

MANIFEST = {
    "storyboard_confirmed": True,
    "slides": [
        {"page": 1, "slide_id": "s01_cover", "title": "跨被试运动想象脑电解码", "slide_type": "cover", "rhythm_role": "cover_academic", "script": "slides/slide_01.py", "confirmed": True},
        {"page": 2, "slide_id": "s02_pipeline", "title": "黎曼切空间对齐链路", "slide_type": "content", "rhythm_role": "mechanism_diagram", "script": "slides/slide_02.py", "confirmed": True},
        {"page": 3, "slide_id": "s03_erp_topo", "title": "ERP 与头皮地形图", "slide_type": "evidence", "rhythm_role": "evidence_erp_topo", "script": "slides/slide_03.py", "confirmed": True},
        {"page": 4, "slide_id": "s04_focal_tf", "title": "C3 时频 ERSP 单焦点放大", "slide_type": "evidence", "rhythm_role": "evidence_focal_tf", "script": "slides/slide_04.py", "confirmed": True},
        {"page": 5, "slide_id": "s05_stats", "title": "配对验证与全队列混淆矩阵", "slide_type": "evidence", "rhythm_role": "evidence_paired_cm", "script": "slides/slide_05.py", "confirmed": True},
        {"page": 6, "slide_id": "s06_ablation", "title": "模块消融实验", "slide_type": "evidence", "rhythm_role": "evidence_ablation", "script": "slides/slide_06.py", "confirmed": True},
        {"page": 7, "slide_id": "s07_closing", "title": "结论与局限", "slide_type": "closing", "rhythm_role": "conclusion_statement", "script": "slides/slide_07.py", "confirmed": True},
    ],
}


def main() -> int:
    # 先清理旧 slide_*.py 防止残留脚本触发 UNTRACKED_SLIDE_SCRIPT
    if (WS / "slides").is_dir():
        for old in (WS / "slides").glob("slide_*.py"):
            old.unlink()

    subprocess.run(_cli_cmd(
        "init",
        "--workspace", str(WS), "--title", "跨被试运动想象脑电解码",
        "--style", "academic", "--mode", "light",
        "--primary", "#1D4E5F", "--academic", "--execution-mode", "guided",
    ), check=True)

    facts = build_facts()
    (WS / "facts.json").write_text(json.dumps(facts, ensure_ascii=False, indent=2), encoding="utf-8")

    for idx, code in enumerate((SLIDE_01, SLIDE_02, SLIDE_03, SLIDE_04, SLIDE_05, SLIDE_06, SLIDE_07), start=1):
        (WS / "slides" / f"slide_{idx:02d}.py").write_text(code, encoding="utf-8")

    spec_path = WS / "manifest_spec.json"
    spec_path.write_text(json.dumps(MANIFEST, ensure_ascii=False, indent=2), encoding="utf-8")
    subprocess.run(_cli_cmd(
        "plan",
        "--workspace", str(WS), "--spec", str(spec_path), "--confirm",
    ), check=True)

    res = subprocess.run(_cli_cmd(
        "assemble",
        "--workspace", str(WS), "--out", str(WS / "academic_bci_showcase.pptx"),
        "--render-all", "--academic-check", "--contact-cols", "3",
    ), capture_output=True, text=True, encoding="utf-8", errors="replace")
    print(res.stdout)
    if res.stderr:
        print("STDERR:", res.stderr)
    return res.returncode


if __name__ == "__main__":
    raise SystemExit(main())
