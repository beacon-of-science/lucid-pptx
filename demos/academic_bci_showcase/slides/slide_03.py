import json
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
