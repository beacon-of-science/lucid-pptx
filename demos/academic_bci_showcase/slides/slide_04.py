import json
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
