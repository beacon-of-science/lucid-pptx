# 学术与科研汇报手册（按需加载）

> **加载边界**：仅在论文答辩、开题报告、科研组会或实证基准汇报时读取；普通商业、产品、人文、创意汇报**不要读取本文件**。

用于论文答辩、开题报告、组会进展与 IEEE / Nature 风格实证汇报。开启 `--academic`（或选择 `--style academic`）后，`layout_gate.py` 会自动启用 `--academic-check` 证据完整性提示。

## 1. 六项学术证据核查清单

| 维度 | 必须交代的信息 | 常见硬伤 |
| :--- | :--- | :--- |
| 实验设计 | 样本量 `n` / 被试数、分组、对照条件、交叉验证方式 | 只报提升百分点，不写样本量和对照基线 |
| 统计结果 | 检验方法（如 Wilcoxon、ANOVA、配对 t 检验）、`p` 值、效应量（如 Cohen's `d`）、置信区间 | 只画均值柱图，不写误差含义与显著性 |
| 科研图表 | 坐标轴物理单位、误差带含义（95% CI / SEM / SD / IQR）、显著性标记说明 | 缺单位、彩虹配色制造虚假突变、未定义阴影带 |
| 文献引用 | 作者、年份、会议/期刊或 DOI（页脚或 `add_citation_strip`） | 引用他人结论却不标注出处 |
| 结论边界 | 明确交代假设前提、适用条件与负结果/局限性 | 用小样本或单数据集结果宣称“全面超越” |
| 数据性质 | 严格区分 **实测数据（empirical）**、**模拟基准（simulated）** 与 **机制示意（schematic）** | 把模拟/演示数据包装成真实实验结果 |

## 2. 栈 2 科研 / EEG-BCI 专用图谱（300 DPI Matplotlib）

所有图谱均内置在 `visual_engines.py` 的 `add_matplotlib_figure` 中，纯 `numpy + matplotlib` 实现（零重型 `scipy` / `mne` 依赖），并自动将完整源数据 JSON 与 `data_nature` 标签写入演讲者备注栏。

| `figure_type` | 适用场景 | 关键字段 |
| :--- | :--- | :--- |
| `erp_waveform` | ERP/P300/N170 锁时波形与显著时间窗 | `times_ms`, `series` (`name`, `mean`, `sem` 或 `lo`/`hi`, `highlight`), `baseline_window`, `sig_windows`, `component_peaks` |
| `eeg_topomap` | 标准 10-20 头皮空间电位/权重地形图（TPS 薄板样条插值） | `channels` (支持 Fp1–O2 共 31 导), `values`, `focal_channels`, `vabs`, `cbar_label` |
| `time_frequency` | 时频谱 / ERSP（μ-ERD / β-ERS）热图 | `times_ms`, `freqs_hz`, `power_db` (F×T), `roi_boxes`, `vabs`, `cbar_label` |
| `confusion_matrix` | 多分类行归一化混淆矩阵（自动按亮度选黑白字） | `classes`, `matrix`, `normalize`, `show_counts`, `x_label`, `y_label` |
| `paired_scatter` | 被试内配对连线散点图（中位数 + IQR + 显著括号） | `cond_labels`, `before`, `after`, `value_unit`, `stat_text` |
| `ablation_comparison` | 多条件消融横向对比（自动计算相对满血模型的 `Δ`） | `variants` (`name`, `mean`, `err`, `is_full`), `chance_level`, `x_label` |
| `multipanel_grid` | `(a)(b)(c)` 多面板复合科研图组（GridSpec） | `rows`, `cols`, `width_ratios`, `height_ratios`, `panels` |

### 典型多面板调用示例

```python
s.add_matplotlib_figure(
    g.box(1, 1, 12, 7),
    {
        "name": "fig_bci_overview",
        "figure_type": "multipanel_grid",
        "data_nature": "simulated_benchmark",
        "rows": 1,
        "cols": 3,
        "width_ratios": [1.35, 0.95, 1.3],
        "panels": [
            {"panel_label": "(a)", "panel_title": "Cz 锁时 ERP 波形", "figure_type": "erp_waveform", ...},
            {"panel_label": "(b)", "panel_title": "8-13 Hz 头皮空间分布", "figure_type": "eeg_topomap", ...},
            {"panel_label": "(c)", "panel_title": "C3 时频 ERSP 谱", "figure_type": "time_frequency", ...},
        ],
    },
    caption="图 1  运动想象任务神经电生理特征（模拟基准数据，n = 18 被试；阴影为 95% CI）。",
)
```

## 3. 单源统计派生与证据完整性核验（`evidence_engine.py` & `facts.json`）

严禁手工心算或凭印象把 `p` 值、效应量、`Macro-F1`、中位提升写进标题与证据条。v3.4 提供纯标准库 `scripts/evidence_engine.py`，让同一份原始数据同时驱动图表、标题、证据条、表格与演讲备注：

| 易错统计口径 | 强制区分方式 | 门禁拦截代码 |
| :--- | :--- | :--- |
| 个体提升量的中位数 vs 两组中位数之差 | `compute_paired_stats()` 分别输出 `median_of_diffs` 与 `diff_of_medians`，文案严禁混写 | `EVIDENCE_STAT_MISMATCH` |
| 配对效应量 $d_z$ vs $d_{\text{av}}$ | 显式标注 `d_z = mean(d) / sd(d)`，与底层 `before/after` 自动重算比对 | `EVIDENCE_STAT_MISMATCH` |
| 百分点 vs 百分比 | 准确率/F1 绝对变化一律写“个百分点”或 `pp` | `EVIDENCE_PERCENT_VS_PP_AMBIGUITY` |
| 混淆矩阵试次总数 | `compute_confusion_metrics(..., scope="pooled_all_subjects", expected_total_trials=4320)` 强校验总数；若用单被试或平均矩阵，必须显式披露 | `EVIDENCE_TRIAL_COUNT_MISMATCH` |
| 四舍五入误差 | `Macro-F1` 由矩阵精确重算（如 `0.7998 → 0.80`） | `EVIDENCE_STAT_MISMATCH` |
| 跨页事实冲突与模拟越界 | `facts.json` 锁定 `sample_size`、`total_trials`、`data_nature`，禁止跨页 `n=` 冲突或把模拟数据说成“临床实测” | `EVIDENCE_CROSS_SLIDE_CONFLICT` / `EVIDENCE_DATA_NATURE_VIOLATION` |
| 逐被试显著性过度宣称 | 仅有组水平 Wilcoxon 检验时，只能写“16 名被试准确率上升”，严禁写“16 名被试显著提升” | `EVIDENCE_OVERCLAIM_LANGUAGE` |

### 投影可读性与页面节奏建议

- 教室投影环境下，科研图轴刻度、图例与标注默认 ≥ `9.5pt`（低于 `8.5pt` 判硬错误 `PROJECTION_FONT_TOO_SMALL`）。
- 单页避免强行塞入 `>= 3` 个复杂科研面板（`PROJECTION_MULTIPANEL_DENSE_ADVISORY`），可将重要结果拆为“双面板 + 单焦点放大页”交替推进。
- 中文受众汇报统一使用中文角标与坐标轴名，避免堆砌 `STAGE`、`BOUNDARY`、`SUPPORTED CLAIM` 等装饰性全大写英文词。

## 4. 学术页脚与数据口径写法

使用 `s.add_citation_strip(facts["locked_metrics"]["paired_stats"]["strip_zh"])` 直接复用单源派生字符串，确保页脚、证据条、标题与图注数值 100% 同步。
