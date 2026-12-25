from lucid_kit import SlideCanvas

SLIDE_TYPE = "content"
RHYTHM_ROLE = "mechanism_diagram"


def build(s: SlideCanvas) -> None:
    s.set_header(
        kicker="01 / 故障机理",
        title="热键击穿会拖垮读链路，请求合并在入口收敛洪峰",
    )
    g = s.grid(cols=12, rows=8, col_gap=18, row_gap=14)

    s.add_text(g.box(1, 1, 12, 1), "旧链路  ·  同键过期瞬间全量回源", size_pt=12.5, bold=True, color=s.sem["on_surface_muted"])
    a1 = s.add_node(g.box(1, 2, 3, 2), badge="01", title="10 万 QPS 并发", sub="热点键同时失效", role="muted")
    a2 = s.add_node(g.box(5, 2, 3, 2), badge="FAULT", title="穿透 Redis", sub="未合并重复请求", role="focal")
    a3 = s.add_node(g.box(9, 2, 4, 2), badge="IMPACT", title="主库 CPU 94%", sub="P99 飙至 186ms", role="muted")
    s.connect(a1, a2, broken=True)
    s.connect(a2, a3, broken=True)

    s.add_hrule(g.left, g.hsplit_y(4), g.width, color=s.sem["hairline"])

    s.add_text(g.box(1, 5, 12, 1), "新链路  ·  L1 热键缓存 + singleflight 合流", size_pt=12.5, bold=True, color=s.sem["accent"])
    b1 = s.add_node(g.box(1, 6, 3, 2), badge="01", title="本地 L1 热键", sub="拦截 91% 读流量", role="normal")
    b2 = s.add_node(g.box(5, 6, 3, 2), badge="02", title="请求合并", sub="同键只放行 1 次", role="normal")
    b3 = s.add_node(g.box(9, 6, 4, 2), badge="PASS", title="稳态 P99 48ms", sub="主库 CPU 回落 31%", role="inverse")
    s.connect(b1, b2, focal=True)
    s.connect(b2, b3, focal=True)

    s.set_footer(source="来源：2026 模拟压测基准架构示意")
    s.set_notes("大促整点秒杀场景下，单一热点商品键过期瞬间，数万请求会跳过缓存直接打向主库。通过在接入层增加本地微秒级热键缓存并配合 singleflight 请求合并，将同一毫秒内的重复回源压成单次查询。图中所示为机制示意，非线上真实拓扑。")
