import json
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
