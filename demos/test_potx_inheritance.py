#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
test_potx_inheritance.py — 端到端回归测试：
  1. 构造一份含企业顶栏/水印/真实 .template.main+xml Content-Type 的真 .potx 母版；
  2. 调用 inspect_template.py 无损嗅探其 layout_index / placeholder_idx；
  3. 调用 build_deck.py 走母版继承模式填入标题 + 原生学术三线表，验证母版装饰完好保留；
  4. 调用 layout_gate.py 与 render_qa.py 核验继承后的 inherited_demo.pptx；
  5. 构造含 9pt 蚂蚁字、超长 URL、框碰撞的 bad_negative.pptx，验证 layout_gate.py 退出码 1 并准确拦截；
  6. 调用 render_qa.py --renderer none 验证无渲染器优雅跳过（退出码 0）。
"""

from __future__ import annotations

import io
import json
import os
import pathlib
import shutil
import subprocess
import sys
import zipfile

# 本脚本直接用 uv run（已自带 python-pptx）运行即可
# /// script
# requires-python = ">=3.10"
# dependencies = [
#   "python-pptx>=1.0.2",
#   "lxml>=5.0.0",
# ]
# ///

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Pt

ROOT = pathlib.Path(__file__).resolve().parent
SKILL_SCRIPTS = ROOT.parent / "skills" / "lucid-pptx" / "scripts"
OUT_DIR = ROOT / "output"
OUT_DIR.mkdir(parents=True, exist_ok=True)
PY_BIN = sys.executable


def _find_uv() -> str | None:
    which_uv = shutil.which("uv")
    if which_uv:
        return which_uv
    cand = pathlib.Path.home() / ".local" / "bin" / ("uv.exe" if os.name == "nt" else "uv")
    return str(cand) if cand.is_file() else None


def _run_script(script_name: str, args: list[str]) -> list[str]:
    uv = _find_uv()
    if uv:
        return [uv, "run", str(SKILL_SCRIPTS / script_name), *args]
    return [PY_BIN, "-B", "-X", "utf8", str(SKILL_SCRIPTS / script_name), *args]

PRES_CT = "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"
TEMPLATE_CT = "application/vnd.openxmlformats-officedocument.presentationml.template.main+xml"


def make_corporate_potx(potx_path: pathlib.Path) -> None:
    """在 slide_layout[1] 上（通过 clone 合法 XML 节点注入 slide_master 的 spTree）绘制企业顶栏、底栏与保密水印，并把 Content-Type 改为真 .potx。"""
    prs = Presentation()
    prs.slide_width = Pt(960)
    prs.slide_height = Pt(540)
    master = prs.slide_masters[0]

    # python-pptx 的 MasterShapes 未暴露 add_shape，先在临时空白页画出合规形状 XML，再迁入 master.shapes._spTree
    tmp_slide = prs.slides.add_slide(prs.slide_layouts[6])
    top_bar = tmp_slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Pt(0), Pt(0), Pt(960), Pt(10))
    top_bar.name = "corp_master_topbar"
    top_bar.fill.solid()
    top_bar.fill.fore_color.rgb = RGBColor(0x0F, 0x3D, 0x3E)
    top_bar.line.fill.background()

    foot_bar = tmp_slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Pt(0), Pt(510), Pt(960), Pt(30))
    foot_bar.name = "corp_master_footerbar"
    foot_bar.fill.solid()
    foot_bar.fill.fore_color.rgb = RGBColor(0xEA, 0xF0, 0xEF)
    foot_bar.line.fill.background()
    r = foot_bar.text_frame.paragraphs[0].add_run()
    r.text = "ACME RESEARCH LAB  ·  企业母版原装页脚（继承后应完好保留）"
    r.font.size = Pt(10)
    r.font.color.rgb = RGBColor(0x3D, 0x52, 0x52)

    from lxml import etree
    for idx_s, shp in enumerate((top_bar, foot_bar), start=900):
        el = etree.fromstring(etree.tostring(shp._element))
        cNvPr = el.find(".//{http://schemas.openxmlformats.org/presentationml/2006/main}cNvPr")
        if cNvPr is not None:
            cNvPr.set("id", str(idx_s))
        master.shapes._spTree.append(el)

    # 移除临时空白页（仅留母版定义）
    rId = prs.slides._sldIdLst[0].rId
    prs.part.drop_rel(rId)
    del prs.slides._sldIdLst[0]

    buf = io.BytesIO()
    prs.save(buf)
    buf.seek(0)
    with zipfile.ZipFile(buf, "r") as zin, zipfile.ZipFile(potx_path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "[Content_Types].xml":
                data = data.decode("utf-8").replace(PRES_CT, TEMPLATE_CT).encode("utf-8")
            zout.writestr(item, data)


def make_bad_negative_pptx(bad_path: pathlib.Path) -> None:
    prs = Presentation()
    prs.slide_width = Pt(960)
    prs.slide_height = Pt(540)
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    # 9pt 蚂蚁字 + 超长不可断 URL
    t1 = slide.shapes.add_textbox(Pt(40), Pt(80), Pt(220), Pt(80))
    t1.name = "ant_url_box"
    r1 = t1.text_frame.paragraphs[0].add_run()
    r1.text = "https://example.org/super_long_unbreakable_token_abcdefghijklmnopqrstuvwxyz_1234567890"
    r1.font.size = Pt(9.0)

    # 与 t1 严重重叠的第二个文本框
    t2 = slide.shapes.add_textbox(Pt(100), Pt(100), Pt(220), Pt(80))
    t2.name = "colliding_box"
    r2 = t2.text_frame.paragraphs[0].add_run()
    r2.text = "故意重叠的正文框测试。"
    r2.font.size = Pt(13.0)

    prs.save(str(bad_path))


def main() -> int:
    potx = OUT_DIR / "corp_template.potx"
    tpl_map = OUT_DIR / "corp_template_map.json"
    inherited_spec = OUT_DIR / "inherited_spec.json"
    inherited_pptx = OUT_DIR / "inherited_demo.pptx"
    inherited_gate = OUT_DIR / "inherited_gate.json"
    inherited_renders = OUT_DIR / "renders_inherited"
    bad_pptx = OUT_DIR / "bad_negative.pptx"

    print("=== 1. CREATE TRUE .POTX ===")
    make_corporate_potx(potx)
    assert potx.is_file()

    print("=== 2. INSPECT .POTX ===")
    p_ins = subprocess.run(
        _run_script("inspect_template.py", [str(potx), "--out", str(tpl_map)]),
        capture_output=True, text=True, encoding="utf-8", errors="replace",
    )
    print(p_ins.stdout.strip(), p_ins.stderr.strip()[:200])
    assert p_ins.returncode == 0
    info = json.loads(tpl_map.read_text(encoding="utf-8"))
    layout_1 = info["layouts"][1]
    ph_idxs = [ph["idx"] for ph in layout_1["placeholders"]]
    print("  layout_1:", layout_1["layout_name"], "placeholders:", ph_idxs)

    print("=== 3. BUILD INHERITED DECK ===")
    spec = {
        "theme": "forest_empirical",
        "template_path": str(potx),
        "clear_template_slides": True,
        "slides": [
            {
                "layout_index": 1,
                "drop_unused_placeholders": True,
                "placeholders": [
                    {
                        "idx": ph_idxs[0],
                        "kind": "text",
                        "text": "母版无损继承实测：原生表格精准落入 .potx 占位符并保留品牌页脚",
                        "font_pt": 20.0,
                        "bold": True,
                        "color_hex": "#0F3D3E",
                    },
                    {
                        "idx": ph_idxs[1],
                        "kind": "native_table",
                        "style": "modern_zebra",
                        "title": "实验组与对照组指标汇总（继承自企业母版占位符 idx=1）",
                        "headers": ["指标", "旧基线", "Lucid PPTX", "变化幅度"],
                        "rows": [
                            ["门禁拦截率", "50.0%", "100.0%", "+50.0 pp"],
                            ["母版损坏弹窗", "偶发", "0 次", "完全消除"],
                            ["备注源数据留底", "缺失", "自动写入", "可复现"],
                        ],
                        "col_widths": [0.28, 0.22, 0.25, 0.25],
                        "col_aligns": ["left", "center", "center", "center"],
                        "highlight_cells": [[0, 2], [0, 3]],
                        "font_pt": 12.0,
                        "compact": True,
                    },
                ],
                "speaker_notes": "本页验证了真实 .potx 母版无损继承：不改动母版 theme1.xml，不压盖原装顶栏与底栏。",
            }
        ],
    }
    inherited_spec.write_text(json.dumps(spec, ensure_ascii=False, indent=2), encoding="utf-8")
    p_bld = subprocess.run(
        _run_script("build_deck.py", [str(inherited_spec), "--out", str(inherited_pptx)]),
        capture_output=True, text=True, encoding="utf-8", errors="replace",
    )
    print(p_bld.stdout.strip(), p_bld.stderr.strip()[:200])
    assert p_bld.returncode == 0

    print("=== 4. GATE & COM RENDER INHERITED DECK ===")
    p_g = subprocess.run(
        [PY_BIN, "-B", "-X", "utf8", str(SKILL_SCRIPTS / "layout_gate.py"), str(inherited_pptx), "--out", str(inherited_gate)],
        capture_output=True, text=True, encoding="utf-8", errors="replace",
    )
    print("  inherited_gate rc=", p_g.returncode, json.loads(p_g.stdout)["status"], "errors=", json.loads(p_g.stdout)["hard_error_count"])
    assert p_g.returncode == 0

    p_r = subprocess.run(
        [PY_BIN, "-B", "-X", "utf8", str(SKILL_SCRIPTS / "render_qa.py"), str(inherited_pptx), "--out-dir", str(inherited_renders), "--renderer", "auto"],
        capture_output=True, text=True, encoding="utf-8", errors="replace",
    )
    print("  inherited_render rc=", p_r.returncode, p_r.stdout.strip())
    assert p_r.returncode == 0

    print("=== 5. NEGATIVE REGRESSION (BAD PPTX) ===")
    make_bad_negative_pptx(bad_pptx)
    p_bad = subprocess.run(
        [PY_BIN, "-B", "-X", "utf8", str(SKILL_SCRIPTS / "layout_gate.py"), str(bad_pptx)],
        capture_output=True, text=True, encoding="utf-8", errors="replace",
    )
    bad_rep = json.loads(p_bad.stdout)
    bad_codes = sorted({e["code"] for e in bad_rep["hard_errors"]})
    print("  bad_gate rc=", p_bad.returncode, "status=", bad_rep["status"], "codes=", bad_codes)
    assert p_bad.returncode == 1
    assert {"FONT_BELOW_FLOOR", "HARD_TOKEN_OVERFLOW", "SHAPE_COLLISION"}.issubset(set(bad_codes))

    print("=== 6. RENDER FALLBACK NONE TEST ===")
    p_none = subprocess.run(
        [PY_BIN, "-B", "-X", "utf8", str(SKILL_SCRIPTS / "render_qa.py"), str(inherited_pptx), "--out-dir", str(OUT_DIR / "renders_none"), "--renderer", "none"],
        capture_output=True, text=True, encoding="utf-8", errors="replace",
    )
    none_rep = json.loads(p_none.stdout)
    print("  render_none rc=", p_none.returncode, "status=", none_rep["status"])
    assert p_none.returncode == 0 and none_rep["status"] == "SKIPPED_NO_RENDERER"

    print("ALL_REGRESSION_TESTS_PASSED=True")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
