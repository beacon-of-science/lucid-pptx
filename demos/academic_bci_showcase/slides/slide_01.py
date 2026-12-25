import json, pathlib
from lucid_kit import SlideCanvas

SLIDE_TYPE = "cover"
RHYTHM_ROLE = "cover_academic"

def build(s: SlideCanvas) -> None:
    facts = json.loads((s.workspace_dir / "facts.json").read_text(encoding="utf-8"))
    st = facts["study"]
    g = s.grid(12, 8, top=60, bottom_pad=30)
    s.add_rect(g.box(1, 1, 1, 6), fill=s.sem["surface_inverse"], name="cover_bar")
    s.add_rect(g.box(1, 1, 1, 2), fill=s.sem["accent"], name="cover_bar_accent")
    s.add_text(g.box(2, 1, 10, 1), "神经工程与脑机接口课题组 · 模拟基准验证汇报", name="cover_kicker", size_pt=12.0, bold=True, color=s.sem["accent"])
    s.add_text(g.box(2, 2, 10, 3), "跨被试运动想象脑电解码：\n黎曼切空间对齐方法验证", name="cover_title", size_pt=38.0, bold=True, color=s.sem["on_surface"], line_spacing=1.22)
    s.add_hrule(g.box(2, 5, 6, 1).x, g.box(2, 5, 6, 1).y, g.box(2, 5, 6, 1).w, color=s.sem["border"], height_pt=1.2)
    s.add_text(
        g.box(2, 5, 10, 2),
        f"核心问题：无目标被试校准数据时，能否抑制跨被试协方差漂移？\n数据声明：全部波形、地形图与指标均为模拟基准（n = {st['sample_size']} 被试，{st['total_trials']:,} 试次），非临床实测。",
        name="cover_sub", size_pt=13.0, color=s.sem["on_surface_muted"], line_spacing=1.45,
    )
    s.set_footer(source="学术汇报单源数据验证 · 模拟基准")
    s.set_notes("本册共 7 页，所有统计量均由 facts.json 与 evidence_engine.py 统一派生。全部数值为模拟基准数据，非真实临床采集。")
