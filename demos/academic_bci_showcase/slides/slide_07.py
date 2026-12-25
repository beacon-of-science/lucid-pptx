import json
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
