from lucid_kit import SlideCanvas

SLIDE_TYPE = "evidence"
RHYTHM_ROLE = "evidence_chart"


def build(s: SlideCanvas) -> None:
    s.set_header(
        kicker="02 / 压测证据",
        title="两级热键方案把高峰期 P99 延迟降低了 74%",
    )
    g = s.grid(cols=12, rows=8, col_gap=20, row_gap=14)

    s.add_hero_metric(
        g.box(1, 1, 4, 4),
        label="P99 延迟降幅",
        value="-74%",
        sub="186ms 降至 48ms",
        value_pt=58.0,
    )
    s.add_hrule(g.box(1, 5, 4, 1).x, g.hsplit_y(4) + 6.0, g.box(1, 5, 4, 1).w, color=s.sem["hairline"])
    s.add_phrases(
        g.box(1, 5, 4, 3),
        ["主库 CPU 回落至 31%", "单机零新增集群节点"],
        size_pt=13.0,
    )

    s.add_vrule(g.vsplit_x(4), g.top + 4.0, g.height - 8.0, color=s.sem["hairline"])

    s.add_native_chart(
        g.box(5, 1, 8, 8),
        {
            "name": "chart_p99_compare",
            "chart_type": "column_clustered",
            "focal_index": 2,
            "show_legend": False,
            "categories": ["纯 Redis 分片", "仅请求合并", "两级热键 + 合并"],
            "series": [{"name": "P99 延迟 (ms)", "values": [186.0, 92.0, 48.0]}],
            "y_min": 0,
            "y_max": 215,
            "show_data_labels": True,
            "data_label_format": '0" ms"',
        },
        title="高峰期 4 万 QPS 压测 P99 延迟对比",
        caption="实验条件：模拟回放连续 15 分钟 · 热点键占比 2% · 数值越低越优。",
    )

    s.set_footer(source="数据口径：40k QPS 模拟压测基准（非生产账单）")
    s.set_notes("在 4 万 QPS 模拟回放压测中，纯 Redis 方案 P99 抖动达到 186ms；只加请求合并仍有 92ms 长尾；组合两级本地热键与合并后，P99 稳定在 48ms，且主库负载从 94% 降到了 31% 安全水位。本图表支持在 PowerPoint 中右键编辑底层数据。")
