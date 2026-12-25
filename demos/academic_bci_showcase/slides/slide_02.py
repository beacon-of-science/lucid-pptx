import json
from lucid_kit import SlideCanvas

SLIDE_TYPE = "content"
RHYTHM_ROLE = "mechanism_diagram"

def build(s: SlideCanvas) -> None:
    st = json.loads((s.workspace_dir / "facts.json").read_text(encoding="utf-8"))["study"]
    s.set_header(kicker="01 / 研究设计", tag="方法流程", title="黎曼切空间对齐把跨被试协方差分布拉回统一参考流形")
    g = s.grid(12, 8, col_gap=16, row_gap=12, bottom_pad=46)
    n1 = s.add_node(g.box(1, 2, 3, 3), badge="阶段 01", title="31 导脑电切片", sub="8–30 Hz 带通滤波\n[-200, 2000] ms 分段", role="muted")
    n2 = s.add_node(g.box(4, 2, 3, 3), badge="阶段 02", title="正则化协方差", sub="Ledoit-Wolf 收缩\n映射至 SPD 流形", role="normal")
    n3 = s.add_node(g.box(7, 2, 3, 3), badge="核心对齐", title="几何均值白化", sub="按被试重中心化\n消除个体域偏移", role="soft")
    n4 = s.add_node(g.box(10, 2, 3, 3), badge="阶段 04", title="切空间线性解码", sub="四分类逻辑回归\nLOSO 零校准评估", role="inverse")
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
