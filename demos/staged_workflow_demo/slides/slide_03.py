from lucid_kit import SlideCanvas

SLIDE_TYPE = "evidence"
RHYTHM_ROLE = "evidence_table"


def build(s: SlideCanvas) -> None:
    s.set_header(
        kicker="03 / 成本与取舍",
        title="零新增机器即可达标，内存开销仅占单机预算 3.2%",
    )
    g = s.grid(cols=12, rows=8, col_gap=18, row_gap=14)

    s.add_native_table(
        g.box(1, 1, 12, 6),
        {
            "name": "tbl_cache_cost",
            "headers": ["治理方案", "P99 延迟", "主库 CPU 峰值", "新增节点", "单机堆外内存"],
            "rows": [
                ["横向扩 Redis 分片", "112 ms", "68%", "+6 台", "0%"],
                ["仅接入层请求合并", "92 ms", "52%", "0 台", "0.4%"],
                ["两级热键 + 请求合并", "48 ms", "31%", "0 台", "3.2%"],
            ],
            "col_widths": [0.30, 0.17, 0.19, 0.16, 0.18],
            "col_aligns": ["left", "right", "right", "center", "right"],
            "highlight_cells": [[2, 0], [2, 1], [2, 2], [2, 3], [2, 4]],
            "bold_first_col": True,
            "font_pt": 12.2,
            "header_font_pt": 12.5,
            "inner_rules": True,
            "compact": False,
        },
        title="表 1  三种热点治理方案延迟与资源开销对比",
        caption="口径：8C16G 应用节点与 16C32G 缓存节点同规格模拟估算；高亮行为综合推荐方案。",
    )

    s.add_hrule(g.left, g.hsplit_y(6) + 8.0, g.width, color=s.sem["hairline"])
    s.add_text(
        g.box(1, 7, 12, 2),
        "落地判断：优先灰度两级热键缓存，省下 6 台分片节点预算。",
        name="tbl_takeaway",
        size_pt=14.0,
        bold=True,
        color=s.sem["on_surface"],
    )

    s.set_footer(source="成本口径：同规格云主机 30 天资源模拟估算")
    s.set_notes("从资源成本看，靠横向加 Redis 分片硬扛热点至少需多开 6 台高配节点，月度成本显著抬升；两级本地缓存只占单机 3.2% 堆外内存，且无需新增集群节点。局限性在于若业务出现大量长尾随机键，本地命中率会明显下降。")
