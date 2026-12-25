import json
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
