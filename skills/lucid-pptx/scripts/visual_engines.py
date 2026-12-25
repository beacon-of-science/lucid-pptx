#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
visual_engines.py — lucid-pptx v3.3 双栈反 AI 味与学术科研视觉引擎。

核心原则：
  - 全链路语义色（surface / on_surface / surface_inverse / on_surface_inverse /
    accent / on_accent / accent_soft / on_accent_soft），彻底根除暗底白底白字。
  - 90-8-2 单信号色铁律：背景/灰阶主导，陪跑压灰，仅焦点主角使用唯一信号色。
  - 栈 1：python-pptx + lxml 原生可编辑精修对象（表格 / 图表 / 4 种矢量结构图解）。
  - 栈 2：Matplotlib 300 DPI 出版级科研图（支持单图与 multipanel_grid 多面板拼图），
          含 5 类通用统计图 + 6 类学术/EEG-BCI 专用图：
            erp_waveform / eeg_topomap / time_frequency /
            confusion_matrix / paired_scatter / ablation_comparison
  - 配图工具：ImageOps.fit 焦点裁切 + 文字安全区渐层 scrim + 来源标注。
"""

from __future__ import annotations

import colorsys
import io
import json
import pathlib
from typing import Any

from lxml import etree
from pptx.chart.data import CategoryChartData, XyChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Pt

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"

# 标准 10-20 国际系统 EEG 归一化 2D 电极坐标（单位圆内，鼻尖朝 +y）
EEG_10_20_COORDS: dict[str, tuple[float, float]] = {
    "Fp1": (-0.31, 0.85), "Fp2": (0.31, 0.85),
    "F7": (-0.75, 0.50), "F3": (-0.42, 0.48), "Fz": (0.00, 0.50), "F4": (0.42, 0.48), "F8": (0.75, 0.50),
    "FC5": (-0.68, 0.25), "FC1": (-0.28, 0.27), "FCz": (0.00, 0.28), "FC2": (0.28, 0.27), "FC6": (0.68, 0.25),
    "T7": (-0.90, 0.00), "C3": (-0.46, 0.00), "Cz": (0.00, 0.00), "C4": (0.46, 0.00), "T8": (0.90, 0.00),
    "CP5": (-0.68, -0.25), "CP1": (-0.28, -0.27), "CPz": (0.00, -0.28), "CP2": (0.28, -0.27), "CP6": (0.68, -0.25),
    "P7": (-0.75, -0.50), "P3": (-0.42, -0.48), "Pz": (0.00, -0.50), "P4": (0.42, -0.48), "P8": (0.75, -0.50),
    "POz": (0.00, -0.68),
    "O1": (-0.31, -0.85), "Oz": (0.00, -0.88), "O2": (0.31, -0.85),
}


def hex_to_rgb(hex_str: str) -> RGBColor:
    h = hex_str.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def _hex_to_rgb_tuple(hex_str: str) -> tuple[float, float, float]:
    h = hex_str.lstrip("#")
    return int(h[0:2], 16) / 255.0, int(h[2:4], 16) / 255.0, int(h[4:6], 16) / 255.0


def _rel_lum(rgb01: tuple[float, float, float]) -> float:
    def _lin(c: float) -> float:
        return c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4

    return 0.2126 * _lin(rgb01[0]) + 0.7152 * _lin(rgb01[1]) + 0.0722 * _lin(rgb01[2])


def _best_text_on_rgb(rgb01: tuple[float, float, float]) -> str:
    lum = _rel_lum(rgb01)
    c_white = (1.05) / (lum + 0.05)
    c_dark = (lum + 0.05) / (0.005 + 0.05)
    return "#FFFFFF" if c_white >= c_dark else "#111111"


def _blend_hex(c1: str, c2: str, t: float) -> str:
    h1, h2 = c1.lstrip("#"), c2.lstrip("#")
    rgb = [int(round(int(h1[i:i + 2], 16) * (1 - t) + int(h2[i:i + 2], 16) * t)) for i in (0, 2, 4)]
    return f"#{rgb[0]:02X}{rgb[1]:02X}{rgb[2]:02X}"


def _sem_tokens(theme: dict[str, Any]) -> dict[str, str]:
    """统一读取语义色，兼容缺少新字段的旧 theme.json。"""
    bg = theme.get("bg", "#FFFFFF")
    surface = theme.get("surface", bg)
    on_surface = theme.get("on_surface", theme.get("ink", "#111111"))
    on_muted = theme.get("on_surface_muted", theme.get("muted", "#52525B"))
    surface_alt = theme.get("surface_alt", _blend_hex(bg, on_surface, 0.05))
    accent = theme.get("accent", "#26466D")
    is_dark = _rel_lum(_hex_to_rgb_tuple(bg)) < 0.25
    default_inv_bg = "#EAECEF" if is_dark else "#181A1F"
    default_inv_fg = "#111318" if is_dark else "#F8FAFC"
    default_inv_muted = "#3F4654" if is_dark else "#CBD5E1"
    # 旧版 theme.json 缺少 on_surface_inverse_accent 时，按反色底亮度自动回退高对比前景色
    default_inv_acc = accent if (is_dark and _rel_lum(_hex_to_rgb_tuple(accent)) < 0.35) or (not is_dark and _rel_lum(_hex_to_rgb_tuple(accent)) > 0.35) else default_inv_fg
    return {
        "bg": bg,
        "surface": surface,
        "on_surface": on_surface,
        "on_surface_muted": on_muted,
        "surface_alt": surface_alt,
        "on_surface_alt": theme.get("on_surface_alt", on_surface),
        "surface_inverse": theme.get("surface_inverse", default_inv_bg),
        "on_surface_inverse": theme.get("on_surface_inverse", default_inv_fg),
        "on_surface_inverse_muted": theme.get("on_surface_inverse_muted", default_inv_muted),
        "on_surface_inverse_accent": theme.get("on_surface_inverse_accent", default_inv_acc),
        "accent": accent,
        "accent_fill": theme.get("accent_fill", accent),
        "on_accent": theme.get("on_accent", _best_text_on_rgb(_hex_to_rgb_tuple(accent))),
        "accent_soft": theme.get("accent_soft", _blend_hex(surface, accent, 0.10)),
        "on_accent_soft": theme.get("on_accent_soft", accent),
        "border": theme.get("border", _blend_hex(bg, on_surface, 0.22)),
        "hairline": theme.get("hairline", _blend_hex(bg, on_surface, 0.12)),
    }


def extract_signal_color_from_image(image_path: pathlib.Path, fallback: str | None = None) -> str | None:
    """从参考图提取高饱和度主导信号色；无有效色相时返回 fallback（默认 None）。"""
    from PIL import Image

    if not image_path.is_file():
        return fallback
    img = Image.open(image_path).convert("RGB")
    img.thumbnail((96, 96))
    bins: dict[int, list[tuple[int, int, int, float]]] = {}
    for r, g, b in img.getdata():
        h, s, v = colorsys.rgb_to_hsv(r / 255.0, g / 255.0, b / 255.0)
        if s >= 0.32 and 0.18 <= v <= 0.92:
            b_idx = int(h * 24) % 24
            bins.setdefault(b_idx, []).append((r, g, b, s * v))
    if not bins:
        return fallback
    best_bin = max(bins.values(), key=lambda items: sum(w for _, _, _, w in items))
    total_w = sum(w for _, _, _, w in best_bin)
    if total_w < 1.5:
        return fallback
    r_avg = int(round(sum(r * w for r, _, _, w in best_bin) / total_w))
    g_avg = int(round(sum(g * w for _, g, _, w in best_bin) / total_w))
    b_avg = int(round(sum(b * w for _, _, b, w in best_bin) / total_w))
    return f"#{r_avg:02X}{g_avg:02X}{b_avg:02X}"


def add_bleed_image(
    slide: Any,
    img_path: pathlib.Path,
    left_pt: float,
    top_pt: float,
    width_pt: float,
    height_pt: float,
    *,
    name: str = "bleed_image",
    target_dpi: int = 240,
    focus: tuple[float, float] = (0.5, 0.5),
    scrim: str | None = None,
    scrim_hex: str = "#0B0D12",
    scrim_strength: float = 0.72,
    credit: str = "",
) -> Any:
    """使用 Pillow ImageOps.fit 按槽位宽高比与主体焦点精确裁切，可选渐层 scrim 保护叠字对比度。"""
    import numpy as np
    from PIL import Image, ImageOps

    img = Image.open(img_path).convert("RGB")
    tw = max(400, int(round(width_pt / 72.0 * target_dpi)))
    th = max(400, int(round(height_pt / 72.0 * target_dpi)))
    fx = max(0.0, min(1.0, float(focus[0])))
    fy = max(0.0, min(1.0, float(focus[1])))
    fitted = ImageOps.fit(img, (tw, th), method=Image.Resampling.LANCZOS, centering=(fx, fy))

    if scrim:
        arr = np.asarray(fitted, dtype=np.float32)
        sr, sg, sb = [int(scrim_hex.lstrip("#")[i:i + 2], 16) for i in (0, 2, 4)]
        overlay = np.array([sr, sg, sb], dtype=np.float32)
        if scrim == "left":
            alpha = np.linspace(scrim_strength, 0.0, tw, dtype=np.float32)[None, :, None]
        elif scrim == "right":
            alpha = np.linspace(0.0, scrim_strength, tw, dtype=np.float32)[None, :, None]
        elif scrim == "bottom":
            alpha = np.linspace(0.0, scrim_strength, th, dtype=np.float32)[:, None, None]
        elif scrim == "top":
            alpha = np.linspace(scrim_strength, 0.0, th, dtype=np.float32)[:, None, None]
        elif scrim == "full_dark":
            alpha = np.full((th, tw, 1), scrim_strength, dtype=np.float32)
        else:
            alpha = np.zeros((th, tw, 1), dtype=np.float32)
        blended = np.clip(arr * (1.0 - alpha) + overlay * alpha, 0, 255).astype(np.uint8)
        fitted = Image.fromarray(blended, mode="RGB")

    buf = io.BytesIO()
    fitted.save(buf, format="PNG", optimize=True)
    buf.seek(0)
    pic = slide.shapes.add_picture(buf, Pt(left_pt), Pt(top_pt), width=Pt(width_pt), height=Pt(height_pt))
    pic.name = name

    if credit:
        append_speaker_note(slide, f"[图片署名与来源 | {name}] {credit} (file={img_path.name}, focus=({fx:.2f},{fy:.2f}))")
    return pic


def _ensure_font_slot(rpr: etree._Element, tag_local: str, typeface: str) -> None:
    full_tag = qn(f"a:{tag_local}")
    el = rpr.find(full_tag)
    if el is None:
        el = etree.SubElement(rpr, full_tag)
    el.set("typeface", typeface)


def set_run_font(
    run: Any,
    size_pt: float,
    *,
    bold: bool = False,
    italic: bool = False,
    color_hex: str | None = None,
    latin: str = "Calibri",
    ea: str = "Microsoft YaHei",
    mono: bool = False,
) -> None:
    latin_name = "Consolas" if mono else latin
    ea_name = "Consolas" if mono else ea
    run.font.name = latin_name
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    run.font.italic = italic
    if color_hex:
        run.font.color.rgb = hex_to_rgb(color_hex)
    rpr = run._r.get_or_add_rPr()
    _ensure_font_slot(rpr, "latin", latin_name)
    _ensure_font_slot(rpr, "ea", ea_name)
    _ensure_font_slot(rpr, "cs", latin_name)


def _clear_shadow(shape: Any) -> None:
    shape.shadow.inherit = False
    spPr = shape._element.spPr
    for old_eff in spPr.findall(qn("a:effectLst")):
        spPr.remove(old_eff)
    etree.SubElement(spPr, qn("a:effectLst"))


def _add_rect(
    slide: Any,
    x: float,
    y: float,
    w: float,
    h: float,
    *,
    name: str,
    fill_hex: str | None = None,
    border_hex: str | None = None,
    border_pt: float = 0.75,
    rounded: bool = False,
    radius: float = 0.08,
) -> Any:
    shp = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE,
        Pt(x), Pt(y), Pt(w), Pt(h),
    )
    shp.name = name
    if rounded:
        try:
            shp.adjustments[0] = radius
        except Exception:
            pass
    _clear_shadow(shp)
    if not fill_hex:
        shp.fill.background()
    else:
        shp.fill.solid()
        shp.fill.fore_color.rgb = hex_to_rgb(fill_hex)
    if not border_hex:
        shp.line.fill.background()
    else:
        shp.line.color.rgb = hex_to_rgb(border_hex)
        shp.line.width = Pt(border_pt)
    return shp


def _add_label(
    slide: Any,
    x: float,
    y: float,
    w: float,
    h: float,
    text: str,
    *,
    name: str,
    size_pt: float = 12.0,
    bold: bool = False,
    color_hex: str = "#111111",
    align: PP_ALIGN = PP_ALIGN.LEFT,
    valign: MSO_ANCHOR = MSO_ANCHOR.MIDDLE,
    line_spacing: float = 1.18,
    fonts: dict[str, str],
    pad_lr: float = 2.0,
    pad_tb: float = 1.0,
) -> Any:
    tb = slide.shapes.add_textbox(Pt(x), Pt(y), Pt(w), Pt(h))
    tb.name = name
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = Pt(pad_lr)
    tf.margin_right = Pt(pad_lr)
    tf.margin_top = Pt(pad_tb)
    tf.margin_bottom = Pt(pad_tb)
    lines = str(text).split("\n")
    for idx, line in enumerate(lines):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_spacing
        r = p.add_run()
        r.text = line
        set_run_font(r, size_pt, bold=bold, color_hex=color_hex, latin=fonts["latin"], ea=fonts["ea"])
    return tb


def _reorder_tcPr_children(tcPr: etree._Element) -> None:
    """严格按 ECMA-376 CT_TableCellProperties XSD 顺序重排子元素，消灭 PowerPoint 残留黑竖线。"""
    order = [
        "lnL", "lnR", "lnT", "lnB", "lnTlToBr", "lnBlToTr",
        "cell3D", "noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill",
        "headers", "extLst",
    ]
    rank = {qn(f"a:{name}"): i for i, name in enumerate(order)}
    children = list(tcPr)
    children.sort(key=lambda el: rank.get(el.tag, 999))
    for ch in children:
        tcPr.remove(ch)
    for ch in children:
        tcPr.append(ch)


def _set_cell_border(tcPr: etree._Element, side: str, width_pt: float | None, color_hex: str | None) -> None:
    tag = qn(f"a:{side}")
    old = tcPr.find(tag)
    if old is not None:
        tcPr.remove(old)
    ln = etree.SubElement(tcPr, tag)
    if width_pt is None or width_pt <= 0:
        ln.set("w", "0")
        ln.set("cap", "flat")
        ln.set("cmpd", "sng")
        ln.set("algn", "ctr")
        etree.SubElement(ln, qn("a:noFill"))
    else:
        ln.set("w", str(int(round(width_pt * 12700))))
        ln.set("cap", "flat")
        ln.set("cmpd", "sng")
        ln.set("algn", "ctr")
        solid = etree.SubElement(ln, qn("a:solidFill"))
        srgb = etree.SubElement(solid, qn("a:srgbClr"))
        srgb.set("val", (color_hex or "#111111").lstrip("#").upper())
    _reorder_tcPr_children(tcPr)


def _set_cell_fill(tcPr: etree._Element, color_hex: str | None) -> None:
    for child in list(tcPr):
        if child.tag in (qn("a:solidFill"), qn("a:noFill"), qn("a:gradFill")):
            tcPr.remove(child)
    if not color_hex:
        etree.SubElement(tcPr, qn("a:noFill"))
    else:
        solid = etree.SubElement(tcPr, qn("a:solidFill"))
        srgb = etree.SubElement(solid, qn("a:srgbClr"))
        srgb.set("val", color_hex.lstrip("#").upper())
    _reorder_tcPr_children(tcPr)


def add_styled_table(
    slide: Any,
    spec: dict[str, Any],
    left_pt: float,
    top_pt: float,
    width_pt: float,
    height_pt: float,
    theme: dict[str, Any],
    fonts: dict[str, str],
) -> Any:
    """栈 1：100% 原生可编辑精修表格（academic_three_line / swiss_clean / modern_zebra）。"""
    sem = _sem_tokens(theme)
    headers: list[str] = spec["headers"]
    rows_data: list[list[Any]] = spec["rows"]
    style = spec.get("style", "academic_three_line")
    font_pt = float(spec.get("font_pt", 11.2))
    header_font_pt = float(spec.get("header_font_pt", max(font_pt, 11.6)))
    col_widths_frac: list[float] | None = spec.get("col_widths")
    col_aligns: list[str] | None = spec.get("col_aligns")
    highlight_cells = {(int(r), int(c)) for r, c in spec.get("highlight_cells", [])}

    n_rows = len(rows_data) + 1
    n_cols = len(headers)
    max_row_h_pt = float(spec.get("max_row_h_pt", 38.0))
    target_h_pt = min(height_pt, max(29.0 * n_rows, n_rows * 25.0) if len(rows_data) <= 3 else min(height_pt, n_rows * max_row_h_pt))
    actual_h_pt = min(height_pt, target_h_pt if spec.get("compact", True) else height_pt)

    shape = slide.shapes.add_table(n_rows, n_cols, Pt(left_pt), Pt(top_pt), Pt(width_pt), Pt(actual_h_pt))
    shape.name = spec.get("name", "styled_table")
    table = shape.table

    tblPr = table._tbl.tblPr
    for attr in ("firstRow", "bandRow", "lastRow", "firstCol", "lastCol", "bandCol"):
        tblPr.set(attr, "0")
    for el in tblPr.findall(qn("a:tableStyleId")):
        tblPr.remove(el)

    if col_widths_frac and len(col_widths_frac) == n_cols:
        total_w = sum(col_widths_frac)
        fracs = [f / total_w for f in col_widths_frac]
    else:
        fracs = [1.0 / n_cols] * n_cols
    for c_idx, frac in enumerate(fracs):
        table.columns[c_idx].width = Pt(width_pt * frac)

    header_h = actual_h_pt * (1.16 / (n_rows + 0.16))
    body_h = (actual_h_pt - header_h) / max(1, len(rows_data))
    table.rows[0].height = Pt(header_h)
    for r_idx in range(1, n_rows):
        table.rows[r_idx].height = Pt(body_h)

    zebra_fill = sem["surface_alt"]
    subtle_rule = sem["border"]

    def _align(col_i: int, val: Any, is_header: bool) -> PP_ALIGN:
        if col_aligns and col_i < len(col_aligns):
            return {"right": PP_ALIGN.RIGHT, "center": PP_ALIGN.CENTER}.get(col_aligns[col_i].lower(), PP_ALIGN.LEFT)
        if is_header and col_i > 0:
            return PP_ALIGN.CENTER
        s = str(val).strip()
        if col_i > 0 and s and all(ch in "0123456789.,+-%xX/() ±×." for ch in s):
            return PP_ALIGN.RIGHT
        return PP_ALIGN.LEFT

    for c_idx, h_text in enumerate(headers):
        cell = table.cell(0, c_idx)
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        cell.margin_left = Pt(7)
        cell.margin_right = Pt(7)
        cell.margin_top = Pt(4.5)
        cell.margin_bottom = Pt(4.5)
        tcPr = cell._tc.get_or_add_tcPr()
        if style == "modern_zebra":
            _set_cell_fill(tcPr, sem["surface_inverse"])
            _set_cell_border(tcPr, "lnL", None, None)
            _set_cell_border(tcPr, "lnR", None, None)
            _set_cell_border(tcPr, "lnT", 1.2, sem["surface_inverse"])
            _set_cell_border(tcPr, "lnB", 1.2, sem["surface_inverse"])
            txt_color = sem["on_surface_inverse"]
        elif style == "swiss_clean":
            _set_cell_fill(tcPr, None)
            _set_cell_border(tcPr, "lnL", None, None)
            _set_cell_border(tcPr, "lnR", None, None)
            _set_cell_border(tcPr, "lnT", None, None)
            _set_cell_border(tcPr, "lnB", 1.4, sem["on_surface"])
            txt_color = sem["on_surface"]
        else:
            _set_cell_fill(tcPr, None)
            _set_cell_border(tcPr, "lnL", None, None)
            _set_cell_border(tcPr, "lnR", None, None)
            _set_cell_border(tcPr, "lnT", 1.6, sem["on_surface"])
            _set_cell_border(tcPr, "lnB", 0.9, sem["on_surface"])
            txt_color = sem["on_surface"]
        p = cell.text_frame.paragraphs[0]
        p.alignment = _align(c_idx, h_text, True)
        p.space_before = Pt(0)
        p.space_after = Pt(0)
        r = p.add_run()
        r.text = str(h_text)
        set_run_font(r, header_font_pt, bold=True, color_hex=txt_color, latin=fonts["latin"], ea=fonts["ea"])

    for r_i, row_vals in enumerate(rows_data):
        is_last = r_i == len(rows_data) - 1
        for c_idx in range(n_cols):
            val = row_vals[c_idx] if c_idx < len(row_vals) else ""
            cell = table.cell(r_i + 1, c_idx)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = Pt(7)
            cell.margin_right = Pt(7)
            cell.margin_top = Pt(4.0)
            cell.margin_bottom = Pt(4.0)
            tcPr = cell._tc.get_or_add_tcPr()
            is_hl = (r_i, c_idx) in highlight_cells

            if style == "modern_zebra":
                bg_c = sem["accent_soft"] if is_hl else (zebra_fill if r_i % 2 == 1 else sem["surface"])
                _set_cell_fill(tcPr, bg_c)
                _set_cell_border(tcPr, "lnL", None, None)
                _set_cell_border(tcPr, "lnR", None, None)
                _set_cell_border(tcPr, "lnT", None, None)
                _set_cell_border(tcPr, "lnB", 1.2 if is_last else 0.5, sem["on_surface"] if is_last else subtle_rule)
            elif style == "swiss_clean":
                _set_cell_fill(tcPr, sem["accent_soft"] if is_hl else None)
                _set_cell_border(tcPr, "lnL", None, None)
                _set_cell_border(tcPr, "lnR", None, None)
                _set_cell_border(tcPr, "lnT", None, None)
                _set_cell_border(tcPr, "lnB", 1.2 if is_last else 0.5, sem["on_surface"] if is_last else subtle_rule)
            else:
                _set_cell_fill(tcPr, sem["accent_soft"] if is_hl else None)
                _set_cell_border(tcPr, "lnL", None, None)
                _set_cell_border(tcPr, "lnR", None, None)
                _set_cell_border(tcPr, "lnT", None, None)
                _set_cell_border(tcPr, "lnB", 1.6 if is_last else (0.35 if spec.get("inner_rules", False) else None), sem["on_surface"] if is_last else subtle_rule)

            p = cell.text_frame.paragraphs[0]
            p.alignment = _align(c_idx, val, False)
            p.space_before = Pt(0)
            p.space_after = Pt(0)
            r = p.add_run()
            r.text = str(val)
            txt_col = sem["on_accent_soft"] if is_hl else sem["on_surface"]
            set_run_font(r, font_pt, bold=(is_hl or (c_idx == 0 and spec.get("bold_first_col", False))), color_hex=txt_col, latin=fonts["latin"], ea=fonts["ea"])

    return shape


def _set_axis_font_xml(axis: Any, size_pt: float, color_hex: str, latin: str, ea: str) -> None:
    tick_lbl = axis.tick_labels
    tick_lbl.font.size = Pt(size_pt)
    tick_lbl.font.name = latin
    tick_lbl.font.color.rgb = hex_to_rgb(color_hex)
    ax_el = axis._element
    txPr = ax_el.find(qn("c:txPr"))
    if txPr is None:
        txPr = etree.SubElement(ax_el, qn("c:txPr"))
        etree.SubElement(txPr, qn("a:bodyPr"))
        etree.SubElement(txPr, qn("a:lstStyle"))
        p = etree.SubElement(txPr, qn("a:p"))
        pPr = etree.SubElement(p, qn("a:pPr"))
        defRPr = etree.SubElement(pPr, qn("a:defRPr"))
    else:
        p = txPr.find(qn("a:p"))
        if p is None:
            p = etree.SubElement(txPr, qn("a:p"))
        pPr = p.find(qn("a:pPr"))
        if pPr is None:
            pPr = etree.SubElement(p, qn("a:pPr"))
        defRPr = pPr.find(qn("a:defRPr"))
        if defRPr is None:
            defRPr = etree.SubElement(pPr, qn("a:defRPr"))
    defRPr.set("sz", str(int(round(size_pt * 100))))
    _ensure_font_slot(defRPr, "latin", latin)
    _ensure_font_slot(defRPr, "ea", ea)
    _ensure_font_slot(defRPr, "cs", latin)


def _set_legend_font_xml(chart: Any, size_pt: float, color_hex: str, latin: str, ea: str) -> None:
    leg = chart.legend
    leg.font.size = Pt(size_pt)
    leg.font.name = latin
    leg.font.color.rgb = hex_to_rgb(color_hex)
    leg_el = leg._element
    txPr = leg_el.find(qn("c:txPr"))
    if txPr is None:
        txPr = etree.SubElement(leg_el, qn("c:txPr"))
        etree.SubElement(txPr, qn("a:bodyPr"))
        etree.SubElement(txPr, qn("a:lstStyle"))
        p = etree.SubElement(txPr, qn("a:p"))
        pPr = etree.SubElement(p, qn("a:pPr"))
        defRPr = etree.SubElement(pPr, qn("a:defRPr"))
    else:
        defRPr = txPr.find(f".//{{{A_NS}}}defRPr")
        if defRPr is None:
            p = txPr.find(qn("a:p"))
            if p is None:
                p = etree.SubElement(txPr, qn("a:p"))
            pPr = p.find(qn("a:pPr"))
            if pPr is None:
                pPr = etree.SubElement(p, qn("a:pPr"))
            defRPr = etree.SubElement(pPr, qn("a:defRPr"))
    defRPr.set("sz", str(int(round(size_pt * 100))))
    _ensure_font_slot(defRPr, "latin", latin)
    _ensure_font_slot(defRPr, "ea", ea)


def _clear_chart_outer_border(chart: Any) -> None:
    cspace = chart._chartSpace
    spPr = cspace.find(qn("c:spPr"))
    if spPr is None:
        spPr = etree.SubElement(cspace, qn("c:spPr"))
    for child in list(spPr):
        spPr.remove(child)
    etree.SubElement(spPr, qn("a:noFill"))
    ln = etree.SubElement(spPr, qn("a:ln"))
    etree.SubElement(ln, qn("a:noFill"))


def _set_axis_line_color(axis: Any, color_hex: str | None, width_pt: float = 0.75) -> None:
    ax_el = axis._element
    spPr = ax_el.find(qn("c:spPr"))
    if spPr is None:
        spPr = etree.SubElement(ax_el, qn("c:spPr"))
    for old in spPr.findall(qn("a:ln")):
        spPr.remove(old)
    ln = etree.SubElement(spPr, qn("a:ln"))
    if not color_hex:
        etree.SubElement(ln, qn("a:noFill"))
        return
    ln.set("w", str(int(round(width_pt * 12700))))
    solid = etree.SubElement(ln, qn("a:solidFill"))
    srgb = etree.SubElement(solid, qn("a:srgbClr"))
    srgb.set("val", color_hex.lstrip("#").upper())


def _insert_ser_spPr(ser_el: etree._Element, color_hex: str) -> None:
    old_sp = ser_el.find(qn("c:spPr"))
    if old_sp is not None:
        ser_el.remove(old_sp)
    sp = etree.Element(qn("c:spPr"))
    sf = etree.SubElement(sp, qn("a:solidFill"))
    srgb = etree.SubElement(sf, qn("a:srgbClr"))
    srgb.set("val", color_hex.lstrip("#").upper())
    ln = etree.SubElement(sp, qn("a:ln"))
    etree.SubElement(ln, qn("a:noFill"))
    insert_pos = 0
    for idx_c, ch in enumerate(ser_el):
        if ch.tag in (qn("c:idx"), qn("c:order"), qn("c:tx")):
            insert_pos = idx_c + 1
    ser_el.insert(insert_pos, sp)
    inv_el = ser_el.find(qn("c:invertIfNegative"))
    if inv_el is not None:
        inv_el.set("val", "0")


def _insert_dpt_fill(ser_el: etree._Element, pt_idx: int, color_hex: str) -> None:
    dpt = etree.Element(qn("c:dPt"))
    idx_el = etree.SubElement(dpt, qn("c:idx"))
    idx_el.set("val", str(pt_idx))
    sp = etree.SubElement(dpt, qn("c:spPr"))
    sf = etree.SubElement(sp, qn("a:solidFill"))
    srgb = etree.SubElement(sf, qn("a:srgbClr"))
    srgb.set("val", color_hex.lstrip("#").upper())
    ln = etree.SubElement(sp, qn("a:ln"))
    etree.SubElement(ln, qn("a:noFill"))
    insert_pos = len(ser_el)
    for i, ch in enumerate(ser_el):
        if ch.tag in (qn("c:dLbls"), qn("c:cat"), qn("c:val"), qn("c:xVal")):
            insert_pos = i
            break
    ser_el.insert(insert_pos, dpt)


def _set_data_labels_font_xml(plot: Any, size_pt: float, color_hex: str, latin: str, ea: str, num_fmt: str | None = None) -> None:
    plot.has_data_labels = True
    dl = plot.data_labels
    dl.font.size = Pt(size_pt)
    dl.font.name = latin
    dl.font.color.rgb = hex_to_rgb(color_hex)
    if num_fmt:
        dl.number_format = num_fmt
        dl.number_format_is_linked = False
    dl_el = dl._element
    txPr = dl_el.find(qn("c:txPr"))
    if txPr is None:
        txPr = etree.SubElement(dl_el, qn("c:txPr"))
        etree.SubElement(txPr, qn("a:bodyPr"))
        etree.SubElement(txPr, qn("a:lstStyle"))
        p = etree.SubElement(txPr, qn("a:p"))
        pPr = etree.SubElement(p, qn("a:pPr"))
        defRPr = etree.SubElement(pPr, qn("a:defRPr"))
    else:
        defRPr = txPr.find(f".//{{{A_NS}}}defRPr")
        if defRPr is None:
            p = txPr.find(qn("a:p"))
            if p is None:
                p = etree.SubElement(txPr, qn("a:p"))
            pPr = p.find(qn("a:pPr"))
            if pPr is None:
                pPr = etree.SubElement(p, qn("a:pPr"))
            defRPr = etree.SubElement(pPr, qn("a:defRPr"))
    defRPr.set("sz", str(int(round(size_pt * 100))))
    _ensure_font_slot(defRPr, "latin", latin)
    _ensure_font_slot(defRPr, "ea", ea)


def add_styled_native_chart(
    slide: Any,
    spec: dict[str, Any],
    left_pt: float,
    top_pt: float,
    width_pt: float,
    height_pt: float,
    theme: dict[str, Any],
    fonts: dict[str, str],
) -> Any:
    """栈 1：100% 原生可编辑 OOXML 图表，默认启用 Grey-Out Context 单信号色聚焦法则。"""
    sem = _sem_tokens(theme)
    ctype_name = spec["chart_type"]
    type_map = {
        "column_clustered": XL_CHART_TYPE.COLUMN_CLUSTERED,
        "column_stacked": XL_CHART_TYPE.COLUMN_STACKED,
        "bar_clustered": XL_CHART_TYPE.BAR_CLUSTERED,
        "line_markers": XL_CHART_TYPE.LINE_MARKERS,
        "doughnut": XL_CHART_TYPE.DOUGHNUT,
        "xy_scatter": XL_CHART_TYPE.XY_SCATTER,
    }
    if ctype_name not in type_map:
        raise ValueError(f"Unsupported native chart_type: {ctype_name}")

    chart_type = type_map[ctype_name]
    n_series = len(spec["series"])
    focal_series = spec.get("focal_series")
    focal_index = spec.get("focal_index")
    neutral_grays = theme.get("muted_series", ["#D4D4D8", "#A1A1AA", "#71717A"])
    accent = sem["accent"]

    if spec.get("palette"):
        palette = spec["palette"]
    elif focal_series is not None:
        palette = []
        g_i = 0
        for i in range(n_series):
            if i == int(focal_series):
                palette.append(accent)
            else:
                palette.append(neutral_grays[g_i % len(neutral_grays)])
                g_i += 1
    else:
        palette = theme.get("series_palette", [neutral_grays[0], accent])

    if ctype_name == "xy_scatter":
        cd = XyChartData()
        for ser in spec["series"]:
            s_obj = cd.add_series(ser["name"])
            for x_val, y_val in ser["points"]:
                s_obj.add_data_point(float(x_val), float(y_val))
    else:
        cd = CategoryChartData()
        cd.categories = spec["categories"]
        for ser in spec["series"]:
            cd.add_series(ser["name"], [float(v) for v in ser["values"]])

    gframe = slide.shapes.add_chart(chart_type, Pt(left_pt), Pt(top_pt), Pt(width_pt), Pt(height_pt), cd)
    gframe.name = spec.get("name", f"native_{ctype_name}")
    chart = gframe.chart
    chart.has_title = False
    _clear_chart_outer_border(chart)

    show_legend = spec.get("show_legend", n_series > 1 or ctype_name == "doughnut")
    chart.has_legend = show_legend
    if show_legend:
        pos_map = {"top": XL_LEGEND_POSITION.TOP, "bottom": XL_LEGEND_POSITION.BOTTOM, "right": XL_LEGEND_POSITION.RIGHT}
        chart.legend.position = pos_map.get(spec.get("legend_position", "top"), XL_LEGEND_POSITION.TOP)
        chart.legend.include_in_layout = False
        _set_legend_font_xml(chart, 10.5, sem["on_surface"], fonts["latin"], fonts["ea"])

    plot = chart.plots[0]
    if ctype_name in ("column_clustered", "column_stacked", "bar_clustered"):
        plot.gap_width = int(spec.get("gap_width", 85))
        if ctype_name in ("column_clustered", "bar_clustered"):
            plot.overlap = int(spec.get("overlap", -12))

    for s_idx, series in enumerate(chart.series):
        col_hex = palette[s_idx % len(palette)]
        if ctype_name == "doughnut":
            for p_idx in range(len(spec["categories"])):
                pt_col = accent if (focal_index is not None and p_idx == int(focal_index)) else neutral_grays[p_idx % len(neutral_grays)]
                pt = series.points[p_idx]
                pt.format.fill.solid()
                pt.format.fill.fore_color.rgb = hex_to_rgb(pt_col)
                pt.format.line.color.rgb = hex_to_rgb(sem["bg"])
                pt.format.line.width = Pt(2.0)
        elif ctype_name == "line_markers":
            is_foc = focal_series is None or s_idx == int(focal_series)
            series.format.line.color.rgb = hex_to_rgb(col_hex)
            series.format.line.width = Pt(3.0 if is_foc else 1.8)
            series.marker.style = 8
            series.marker.size = 8 if is_foc else 5
            series.marker.format.fill.solid()
            series.marker.format.fill.fore_color.rgb = hex_to_rgb(col_hex)
            series.marker.format.line.color.rgb = hex_to_rgb(sem["bg"])
            series.marker.format.line.width = Pt(1.0)
        elif ctype_name == "xy_scatter":
            series.format.line.fill.background()
            series.marker.style = 8
            series.marker.size = 9 if (focal_series is None or s_idx == int(focal_series)) else 6
            series.marker.format.fill.solid()
            series.marker.format.fill.fore_color.rgb = hex_to_rgb(col_hex)
            series.marker.format.line.fill.background()
        else:
            _insert_ser_spPr(series._element, col_hex)
            if focal_index is not None and n_series == 1:
                for p_idx in range(len(spec["categories"])):
                    p_col = accent if p_idx == int(focal_index) else neutral_grays[0]
                    _insert_dpt_fill(series._element, p_idx, p_col)

    if ctype_name != "doughnut":
        val_ax = chart.value_axis
        cat_ax = chart.category_axis
        val_ax.has_major_gridlines = spec.get("show_gridlines", True)
        if val_ax.has_major_gridlines:
            gl = val_ax.major_gridlines
            gl.format.line.color.rgb = hex_to_rgb(sem["hairline"])
            gl.format.line.width = Pt(0.5)
        _set_axis_line_color(val_ax, None)
        _set_axis_line_color(cat_ax, sem["border"], 0.8)
        cat_ax.has_major_gridlines = False

        if "y_min" in spec:
            val_ax.minimum_scale = float(spec["y_min"])
        if "y_max" in spec:
            val_ax.maximum_scale = float(spec["y_max"])
        if "value_format" in spec:
            val_ax.tick_labels.number_format = spec["value_format"]
            val_ax.tick_labels.number_format_is_linked = False
        if hasattr(val_ax.tick_labels, "visible"):
            val_ax.tick_labels.visible = spec.get("show_val_axis_labels", True)

        _set_axis_font_xml(cat_ax, 10.8, sem["on_surface"], fonts["latin"], fonts["ea"])
        _set_axis_font_xml(val_ax, 10.0, sem["on_surface_muted"], fonts["latin"], fonts["ea"])

    if spec.get("show_data_labels", False):
        _set_data_labels_font_xml(
            plot,
            float(spec.get("data_label_pt", 10.5)),
            sem["on_surface"],
            fonts["latin"],
            fonts["ea"],
            spec.get("data_label_format"),
        )
        if ctype_name in ("column_clustered", "bar_clustered"):
            plot.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END
        elif ctype_name == "line_markers":
            plot.data_labels.position = XL_LABEL_POSITION.ABOVE

    for st_el in chart._chartSpace.findall(qn("c:style")):
        chart._chartSpace.remove(st_el)

    callout = spec.get("direct_callout")
    if callout:
        fx = left_pt + width_pt * float(callout.get("rx", 0.72))
        fy = top_pt + height_pt * float(callout.get("ry", 0.16))
        cw = float(callout.get("w_pt", 136.0))
        ch = float(callout.get("h_pt", 48.0))
        _add_rect(slide, fx, fy, cw, ch, name=f"{gframe.name}_callout_bg", fill_hex=sem["surface"], border_hex=accent, border_pt=1.0, rounded=False)
        _add_label(
            slide, fx + 8.0, fy + 4.0, cw - 16.0, ch - 8.0,
            callout["text"], name=f"{gframe.name}_callout_txt",
            size_pt=float(callout.get("font_pt", 10.5)), bold=True, color_hex=accent,
            align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.MIDDLE, fonts=fonts,
        )

    return gframe


def add_native_diagram(
    slide: Any,
    spec: dict[str, Any],
    x: float,
    y: float,
    w: float,
    h: float,
    theme: dict[str, Any],
    fonts: dict[str, str],
) -> None:
    """栈 1 矢量结构图解引擎：100% 语义色 + 原生可编辑 PowerPoint 形状。"""
    sem = _sem_tokens(theme)
    dtype = spec["diagram_type"]
    accent = sem["accent"]
    ink = sem["on_surface"]
    muted = sem["on_surface_muted"]
    surface_alt = sem["surface_alt"]
    hairline = sem["hairline"]
    border = sem["border"]

    if dtype == "pipeline_contrast":
        tracks = [spec["top_track"], spec["bottom_track"]]
        row_gap = 34.0
        track_h = (h - row_gap) / 2.0
        for t_i, tr in enumerate(tracks):
            is_bad = t_i == 0
            ty = y + t_i * (track_h + row_gap)
            _add_label(
                slide, x, ty, 280.0, 22.0,
                tr["label"], name=f"diagram_track_lbl_{t_i}",
                size_pt=12.5, bold=True, color_hex=muted if is_bad else accent, align=PP_ALIGN.LEFT, fonts=fonts, pad_lr=0,
            )
            if tr.get("verdict"):
                _add_label(
                    slide, x + w - 220.0, ty, 220.0, 22.0,
                    tr["verdict"], name=f"diagram_track_verdict_{t_i}",
                    size_pt=12.0, bold=True, color_hex=accent if is_bad else ink, align=PP_ALIGN.RIGHT, fonts=fonts, pad_lr=0,
                )

            nodes = tr["nodes"]
            n = len(nodes)
            arrow_gap = 34.0
            nw = (w - arrow_gap * (n - 1)) / n
            ny = ty + 30.0
            nh = min(116.0, track_h - 46.0)

            for idx, node in enumerate(nodes):
                nx = x + idx * (nw + arrow_gap)
                is_fail = bool(node.get("fault"))
                is_hero = bool(node.get("highlight"))

                if is_fail:
                    fill_c, bdr_c, bdr_w = sem["accent_soft"], accent, 1.6
                    title_c, sub_c, badge_c = sem["on_accent_soft"], sem["on_surface"], sem["on_accent_soft"]
                elif is_hero:
                    fill_c, bdr_c, bdr_w = sem["surface_inverse"], sem["surface_inverse"], 1.0
                    title_c, sub_c, badge_c = sem["on_surface_inverse"], sem["on_surface_inverse_muted"], sem["on_surface_inverse_accent"]
                elif is_bad:
                    fill_c, bdr_c, bdr_w = surface_alt, border, 0.75
                    title_c, sub_c, badge_c = sem["on_surface_alt"], muted, muted
                else:
                    fill_c, bdr_c, bdr_w = sem["surface"], ink, 1.1
                    title_c, sub_c, badge_c = ink, muted, muted

                _add_rect(slide, nx, ny, nw, nh, name=f"diagram_node_{t_i}_{idx}", fill_hex=fill_c, border_hex=bdr_c, border_pt=bdr_w)
                badge = node.get("badge", "")
                if badge:
                    _add_label(slide, nx + 14.0, ny + 10.0, nw - 28.0, 20.0, badge, name=f"diagram_nbadge_{t_i}_{idx}", size_pt=10.2, bold=True, color_hex=badge_c, fonts=fonts, pad_lr=0)
                _add_label(slide, nx + 14.0, ny + (32.0 if badge else 18.0), nw - 28.0, 30.0, node["title"], name=f"diagram_ntitle_{t_i}_{idx}", size_pt=14.8, bold=True, color_hex=title_c, fonts=fonts, pad_lr=0)
                if node.get("sub"):
                    _add_label(slide, nx + 14.0, ny + (64.0 if badge else 52.0), nw - 28.0, nh - (72.0 if badge else 60.0), node["sub"], name=f"diagram_nsub_{t_i}_{idx}", size_pt=11.5, color_hex=sub_c, valign=MSO_ANCHOR.TOP, fonts=fonts, pad_lr=0)

                if idx < n - 1:
                    ax = nx + nw + 6.0
                    ay = ny + nh / 2.0 - 8.0
                    next_fault = bool(nodes[idx + 1].get("fault"))
                    if is_bad and (is_fail or next_fault):
                        _add_label(slide, ax - 3.0, ay - 2.0, arrow_gap - 6.0, 20.0, "✕", name=f"diagram_break_{t_i}_{idx}", size_pt=14.0, bold=True, color_hex=accent, align=PP_ALIGN.CENTER, fonts=fonts, pad_lr=0)
                    else:
                        arr = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Pt(ax), Pt(ay), Pt(arrow_gap - 12.0), Pt(16.0))
                        arr.name = f"diagram_arrow_{t_i}_{idx}"
                        _clear_shadow(arr)
                        arr.fill.solid()
                        arr.fill.fore_color.rgb = hex_to_rgb(muted if is_bad else accent)
                        arr.line.fill.background()

            if t_i == 0:
                _add_rect(slide, x, ty + track_h + row_gap / 2.0, w, 0.75, name="diagram_track_sep", fill_hex=hairline)

    elif dtype == "quadrant_2x2":
        pad_l, pad_r, pad_t, pad_b = 54.0, 28.0, 28.0, 44.0
        px, py = x + pad_l, y + pad_t
        pw, ph = w - pad_l - pad_r, h - pad_t - pad_b
        cx, cy = px + pw / 2.0, py + ph / 2.0

        _add_rect(slide, cx, py, pw / 2.0, ph / 2.0, name="diagram_q_target", fill_hex=sem["accent_soft"])
        _add_rect(slide, px, cy - 0.5, pw, 1.1, name="diagram_q_xaxis", fill_hex=ink)
        _add_rect(slide, cx - 0.5, py, 1.1, ph, name="diagram_q_yaxis", fill_hex=ink)

        q_labels = spec.get("quadrant_labels", ["高表达 / 低编辑", "高表达 / 原生可编辑", "低表达 / 低编辑", "低表达 / 原生可编辑"])
        q_coords = [
            (px + 10, py + 8, PP_ALIGN.LEFT),
            (px + pw - 170, py + 8, PP_ALIGN.RIGHT),
            (px + 10, py + ph - 26, PP_ALIGN.LEFT),
            (px + pw - 170, py + ph - 26, PP_ALIGN.RIGHT),
        ]
        for qi, (ql, (qx, qy, qal)) in enumerate(zip(q_labels, q_coords)):
            _add_label(slide, qx, qy, 160.0, 20.0, ql, name=f"diagram_qlbl_{qi}", size_pt=10.5, bold=(qi == 1), color_hex=sem["on_accent_soft"] if qi == 1 else muted, align=qal, fonts=fonts, pad_lr=0)

        _add_label(slide, px, py + ph + 12.0, pw, 22.0, spec.get("x_label", "X 轴 →"), name="diagram_q_xlabel", size_pt=12.0, bold=True, color_hex=ink, align=PP_ALIGN.CENTER, fonts=fonts)
        _add_label(slide, x - 4.0, py + ph / 2.0 - 30.0, 52.0, 60.0, spec.get("y_label", "↑\nY 轴"), name="diagram_q_ylabel", size_pt=11.0, bold=True, color_hex=ink, align=PP_ALIGN.CENTER, fonts=fonts)

        muted_dot = theme.get("muted_series", [muted, muted])[1 if len(theme.get("muted_series", [])) > 1 else 0]
        for idx, pt_spec in enumerate(spec["points"]):
            rx = float(pt_spec["x"])
            ry = float(pt_spec["y"])
            is_hero = bool(pt_spec.get("highlight", False))
            diam = 22.0 if is_hero else 13.0
            dx = px + rx * pw - diam / 2.0
            dy = py + (1.0 - ry) * ph - diam / 2.0
            dot = slide.shapes.add_shape(MSO_SHAPE.OVAL, Pt(dx), Pt(dy), Pt(diam), Pt(diam))
            dot.name = f"diagram_qdot_{idx}"
            _clear_shadow(dot)
            dot.fill.solid()
            dot.fill.fore_color.rgb = hex_to_rgb(accent if is_hero else muted_dot)
            dot.line.color.rgb = hex_to_rgb(sem["bg"])
            dot.line.width = Pt(2.0 if is_hero else 1.0)

            lbl_pos = pt_spec.get("label_pos", "right")
            lw, lh = 164.0, 26.0
            if lbl_pos == "left":
                lx, ly, lal = dx - lw - 8.0, dy + diam / 2.0 - lh / 2.0, PP_ALIGN.RIGHT
            elif lbl_pos == "top":
                lx, ly, lal = dx + diam / 2.0 - lw / 2.0, dy - lh - 4.0, PP_ALIGN.CENTER
            elif lbl_pos == "bottom":
                lx, ly, lal = dx + diam / 2.0 - lw / 2.0, dy + diam + 4.0, PP_ALIGN.CENTER
            else:
                lx, ly, lal = dx + diam + 8.0, dy + diam / 2.0 - lh / 2.0, PP_ALIGN.LEFT
            _add_label(slide, lx, ly, lw, lh, pt_spec["label"], name=f"diagram_qptlbl_{idx}", size_pt=12.5 if is_hero else 11.0, bold=is_hero, color_hex=accent if is_hero else ink, align=lal, fonts=fonts, pad_lr=0)

    elif dtype == "process_flow":
        steps = spec["steps"]
        n = len(steps)
        gap = 34.0
        sw = (w - gap * (n - 1)) / n
        cy = y + h * 0.20
        ch = min(176.0, h * 0.62)
        for i, st in enumerate(steps):
            sx = x + i * (sw + gap)
            is_hero = bool(st.get("highlight", False))
            fill_c = sem["surface_inverse"] if is_hero else surface_alt
            bdr_c = sem["surface_inverse"] if is_hero else border
            num_c = sem["on_surface_inverse_accent"] if is_hero else muted
            title_c = sem["on_surface_inverse"] if is_hero else sem["on_surface_alt"]
            sub_c = sem["on_surface_inverse_muted"] if is_hero else muted
            _add_rect(slide, sx, cy, sw, ch, name=f"diagram_step_{i}", fill_hex=fill_c, border_hex=bdr_c, border_pt=0.8)
            _add_label(slide, sx + 16.0, cy + 16.0, sw - 32.0, 32.0, st.get("num", f"0{i + 1}"), name=f"diagram_snum_{i}", size_pt=24.0, bold=True, color_hex=num_c, fonts=fonts, pad_lr=0)
            _add_label(slide, sx + 16.0, cy + 56.0, sw - 32.0, 32.0, st["title"], name=f"diagram_stitle_{i}", size_pt=15.0, bold=True, color_hex=title_c, fonts=fonts, pad_lr=0)
            _add_label(slide, sx + 16.0, cy + 92.0, sw - 32.0, ch - 104.0, st.get("sub", ""), name=f"diagram_ssub_{i}", size_pt=11.5, color_hex=sub_c, valign=MSO_ANCHOR.TOP, fonts=fonts, pad_lr=0)
            if i < n - 1:
                arr = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Pt(sx + sw + 7.0), Pt(cy + ch / 2.0 - 8.0), Pt(gap - 14.0), Pt(16.0))
                arr.name = f"diagram_sarr_{i}"
                _clear_shadow(arr)
                arr.fill.solid()
                arr.fill.fore_color.rgb = hex_to_rgb(accent if is_hero else muted)
                arr.line.fill.background()

    elif dtype == "layered_stack":
        layers = spec["layers"]
        n = len(layers)
        gap = 14.0
        lh = (h - gap * (n - 1)) / n
        for i, ly_spec in enumerate(layers):
            ly = y + i * (lh + gap)
            is_hero = bool(ly_spec.get("highlight", False))
            fill_c = sem["surface_inverse"] if is_hero else surface_alt
            bdr_c = accent if is_hero else border
            title_c = sem["on_surface_inverse"] if is_hero else sem["on_surface_alt"]
            desc_c = sem["on_surface_inverse_muted"] if is_hero else muted
            _add_rect(slide, x, ly, w, lh, name=f"diagram_layer_{i}", fill_hex=fill_c, border_hex=bdr_c, border_pt=1.5 if is_hero else 0.75)
            _add_label(slide, x + 22.0, ly, 220.0, lh, ly_spec["name"], name=f"diagram_lname_{i}", size_pt=14.5, bold=True, color_hex=title_c, fonts=fonts)
            _add_label(slide, x + 260.0, ly, w - 282.0, lh, ly_spec.get("desc", ""), name=f"diagram_ldesc_{i}", size_pt=12.2, color_hex=desc_c, fonts=fonts)
    else:
        raise ValueError(f"Unsupported diagram_type: {dtype}")


def _configure_matplotlib_fonts(matplotlib_mod: Any, fm_mod: Any) -> None:
    preferred = ["Microsoft YaHei", "PingFang SC", "Noto Sans CJK SC", "Source Han Sans SC", "SimHei", "DejaVu Sans"]
    available = {f.name for f in fm_mod.fontManager.ttflist}
    chosen = [name for name in preferred if name in available]
    if "DejaVu Sans" not in chosen:
        chosen.append("DejaVu Sans")
    matplotlib_mod.rcParams["font.sans-serif"] = chosen
    matplotlib_mod.rcParams["font.family"] = "sans-serif"
    matplotlib_mod.rcParams["axes.unicode_minus"] = False


def append_speaker_note(slide: Any, text: str) -> None:
    notes_slide = slide.notes_slide
    tf = notes_slide.notes_text_frame
    existing = tf.text.strip()
    tf.text = f"{existing}\n\n{text}".strip() if existing else text


def _style_clean_axis(ax: Any, sem: dict[str, str], *, left_spine: bool = False) -> None:
    ax.set_facecolor(sem["bg"])
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_visible(left_spine)
    if left_spine:
        ax.spines["left"].set_color(sem["border"])
        ax.spines["left"].set_linewidth(0.95)
    ax.spines["bottom"].set_color(sem["border"])
    ax.spines["bottom"].set_linewidth(0.95)
    ax.tick_params(axis="x", colors=sem["on_surface"], labelsize=10.0, length=3.0, pad=5)
    ax.tick_params(axis="y", colors=sem["on_surface_muted"], labelsize=9.8, length=0 if not left_spine else 3.0, pad=5)


def _use_zh_labels(spec: dict[str, Any]) -> bool:
    lang = str(spec.get("lang", "")).lower()
    if lang == "zh":
        return True
    if lang == "en":
        return False
    probe = " ".join(str(spec.get(k, "")) for k in ("panel_title", "inner_title", "x_label", "y_label", "cbar_label"))
    return any(ord(ch) > 127 for ch in probe)


def _tps_interpolate(xs: Any, ys: Any, vals: Any, grid_x: Any, grid_y: Any) -> Any:
    """纯 NumPy 薄板样条（Thin-Plate Spline）RBF 2D 电极插值，零 SciPy/MNE 依赖。"""
    import numpy as np

    pts = np.column_stack([xs, ys]).astype(float)
    n = len(pts)
    diff = pts[:, None, :] - pts[None, :, :]
    r = np.sqrt(np.sum(diff ** 2, axis=2))
    k_mat = np.where(r > 1e-12, r ** 2 * np.log(r + 1e-12), 0.0)
    p_mat = np.column_stack([np.ones(n), xs, ys])
    a_mat = np.zeros((n + 3, n + 3), dtype=float)
    a_mat[:n, :n] = k_mat + np.eye(n) * 1e-4
    a_mat[:n, n:] = p_mat
    a_mat[n:, :n] = p_mat.T
    rhs = np.concatenate([np.asarray(vals, dtype=float), np.zeros(3)])
    w = np.linalg.solve(a_mat, rhs)

    gx_flat = grid_x.ravel()
    gy_flat = grid_y.ravel()
    gpts = np.column_stack([gx_flat, gy_flat])
    gd = np.sqrt(np.sum((gpts[:, None, :] - pts[None, :, :]) ** 2, axis=2))
    gk = np.where(gd > 1e-12, gd ** 2 * np.log(gd + 1e-12), 0.0)
    zi = gk @ w[:n] + w[n] + w[n + 1] * gx_flat + w[n + 2] * gy_flat
    return zi.reshape(grid_x.shape)


def _draw_mpl_panel(ax: Any, fig: Any, spec: dict[str, Any], theme: dict[str, Any], sem: dict[str, str], *, is_multi: bool = False) -> None:
    import matplotlib.colors as mcolors
    import matplotlib.patches as mpatches
    import numpy as np

    accent = sem["accent"]
    ink = sem["on_surface"]
    muted = sem["on_surface_muted"]
    bg = spec.get("bg_hex", sem["bg"])
    muted_list = theme.get("muted_series", ["#D4D4D8", "#9CA3AF", "#64748B"])
    gray_bar = muted_list[0]
    gray_dark = muted_list[1] if len(muted_list) > 1 else muted
    fig_type = spec["figure_type"]

    if fig_type == "boxplot_jitter":
        _style_clean_axis(ax, sem)
        labels = spec["labels"]
        groups = [np.asarray(g, dtype=float) for g in spec["groups"]]
        focal_index = spec.get("focal_index")
        positions = np.arange(1, len(labels) + 1)
        bp = ax.boxplot(
            groups, positions=positions, widths=0.46, patch_artist=True, showfliers=False,
            medianprops={"color": ink, "linewidth": 1.8},
            whiskerprops={"color": muted, "linewidth": 1.0},
            capprops={"color": muted, "linewidth": 1.0},
        )
        rng = np.random.default_rng(int(spec.get("seed", 42)))
        span = max(1e-6, float(np.ptp(np.concatenate(groups))))
        for idx, (patch, vals) in enumerate(zip(bp["boxes"], groups)):
            is_foc = focal_index is not None and idx == int(focal_index)
            c = accent if is_foc else gray_dark
            patch.set_facecolor(c); patch.set_alpha(0.24 if is_foc else 0.16)
            patch.set_edgecolor(c); patch.set_linewidth(1.8 if is_foc else 1.0)
            if is_foc:
                bp["medians"][idx].set_color(accent); bp["medians"][idx].set_linewidth(2.2)
            jitter = rng.uniform(-0.14, 0.14, size=len(vals))
            ax.scatter(np.full(len(vals), positions[idx]) + jitter, vals, s=24 if is_foc else 16, color=c, alpha=0.90 if is_foc else 0.55, edgecolors=bg, linewidths=0.4, zorder=3)
            med = float(np.median(vals))
            unit = spec.get("value_unit", "%")
            ax.text(positions[idx], float(np.max(vals)) + span * 0.045, f"{med:.1f}{unit}", ha="center", va="bottom", fontsize=9.2 if is_foc else 8.2, color=accent if is_foc else muted, fontweight="bold" if is_foc else "normal")
        ax.set_xticks(positions); ax.set_xticklabels(labels, fontsize=9.0, color=ink)
        ax.grid(axis="y", color=sem["hairline"], linewidth=0.6); ax.set_axisbelow(True)
        if spec.get("y_label"):
            ax.set_ylabel(spec["y_label"], fontsize=8.8, color=muted)
        if spec.get("ref_line") is not None:
            ax.axhline(float(spec["ref_line"]), color=muted, linestyle="--", linewidth=1.0, alpha=0.8)
            if spec.get("ref_label"):
                ax.text(len(labels) + 0.42, float(spec["ref_line"]) + span * 0.015, spec["ref_label"], ha="right", va="bottom", fontsize=8.0, color=muted)

    elif fig_type == "line_ci_band":
        _style_clean_axis(ax, sem)
        x = np.asarray(spec["x"], dtype=float)
        focal_s = spec.get("focal_series", len(spec["series"]) - 1)
        for idx, ser in enumerate(spec["series"]):
            is_foc = idx == int(focal_s)
            c = accent if is_foc else gray_dark
            mean = np.asarray(ser["mean"], dtype=float)
            lo = np.asarray(ser["lo"], dtype=float)
            hi = np.asarray(ser["hi"], dtype=float)
            ax.fill_between(x, lo, hi, color=c, alpha=0.16 if is_foc else 0.10, linewidth=0)
            ax.plot(x, mean, color=c, linewidth=2.4 if is_foc else 1.5, marker="o", markersize=4.5 if is_foc else 3.0)
            ax.text(x[-1] + (x[-1] - x[0]) * 0.03, mean[-1], ser["name"], va="center", ha="left", fontsize=8.5, color=c, fontweight="bold" if is_foc else "normal")
        ax.set_xlim(x[0] - (x[-1] - x[0]) * 0.03, x[-1] + (x[-1] - x[0]) * 0.28)
        ax.grid(axis="y", color=sem["hairline"], linewidth=0.6); ax.set_axisbelow(True)
        if spec.get("x_label"): ax.set_xlabel(spec["x_label"], fontsize=8.8, color=muted)
        if spec.get("y_label"): ax.set_ylabel(spec["y_label"], fontsize=8.8, color=muted)

    elif fig_type == "heatmap_matrix":
        ax.set_facecolor(bg)
        mat = np.asarray(spec["matrix"], dtype=float)
        cmap_obj = matplotlib_cmap(spec.get("cmap", "Greys"))
        vmin, vmax = float(spec.get("vmin", np.min(mat))), float(spec.get("vmax", np.max(mat)))
        im = ax.imshow(mat, cmap=cmap_obj, aspect="auto", vmin=vmin, vmax=vmax)
        ax.set_xticks(np.arange(len(spec["col_labels"])))
        ax.set_yticks(np.arange(len(spec["row_labels"])))
        ax.set_xticklabels(spec["col_labels"], fontsize=8.6, color=ink)
        ax.set_yticklabels(spec["row_labels"], fontsize=8.6, color=ink)
        fmt = spec.get("fmt", "{:.2f}")
        norm = mcolors.Normalize(vmin=vmin, vmax=max(vmax, vmin + 1e-9))
        for i in range(mat.shape[0]):
            for j in range(mat.shape[1]):
                val = mat[i, j]
                rgba = cmap_obj(norm(val))
                ax.text(j, i, fmt.format(val), ha="center", va="center", color=_best_text_on_rgb(rgba[:3]), fontsize=8.5, fontweight="bold")
        for sp in ax.spines.values():
            sp.set_visible(False)
        cbar = fig.colorbar(im, ax=ax, fraction=0.045, pad=0.03)
        cbar.outline.set_visible(False)
        cbar.ax.tick_params(labelsize=7.8, colors=muted)

    elif fig_type == "waterfall":
        _style_clean_axis(ax, sem)
        labels = spec["labels"]
        values = [float(v) for v in spec["values"]]
        is_total = spec.get("is_total", [False] * len(values))
        bottoms, heights, colors = [], [], []
        running = 0.0
        for val, tot in zip(values, is_total):
            if tot:
                bottoms.append(0.0); heights.append(val); colors.append(ink); running = val
            else:
                bottoms.append(running if val >= 0 else running + val); heights.append(abs(val))
                colors.append(accent if val >= 0 else gray_dark); running += val
        xs = np.arange(len(labels))
        ax.bar(xs, heights, bottom=bottoms, color=colors, width=0.56, edgecolor="none")
        for x_i, b, h, val, tot in zip(xs, bottoms, heights, values, is_total):
            txt = f"{val:.1f}" if tot else f"{val:+.1f}"
            ax.text(x_i, b + h + max(heights) * 0.03, txt, ha="center", va="bottom", fontsize=8.6, fontweight="bold", color=ink)
        ax.set_xticks(xs); ax.set_xticklabels(labels, fontsize=8.8, color=ink)
        ax.grid(axis="y", color=sem["hairline"], linewidth=0.6); ax.set_axisbelow(True)

    elif fig_type == "dumbbell":
        _style_clean_axis(ax, sem)
        labels = spec["labels"]
        v_before = np.asarray(spec["before"], dtype=float)
        v_after = np.asarray(spec["after"], dtype=float)
        ys = np.arange(len(labels))
        for y_i, b, a in zip(ys, v_before, v_after):
            ax.plot([b, a], [y_i, y_i], color=gray_bar, linewidth=2.6, zorder=1)
        ax.scatter(v_before, ys, color=gray_dark, s=64, label=spec.get("before_label", "Baseline"), zorder=3)
        ax.scatter(v_after, ys, color=accent, s=74, label=spec.get("after_label", "Target"), zorder=3)
        ax.set_yticks(ys); ax.set_yticklabels(labels, fontsize=9.0, color=ink)
        ax.grid(axis="x", color=sem["hairline"], linewidth=0.6); ax.set_axisbelow(True)
        ax.legend(frameon=False, fontsize=8.2, loc="best")

    elif fig_type == "erp_waveform":
        _style_clean_axis(ax, sem, left_spine=True)
        is_zh = _use_zh_labels(spec)
        t = np.asarray(spec["times_ms"], dtype=float)
        if spec.get("baseline_window"):
            b0, b1 = spec["baseline_window"]
            ax.axvspan(b0, b1, color=sem["surface_alt"], alpha=0.85, zorder=0)
        ax.axhline(0.0, color=sem["border"], linewidth=0.85, zorder=1)
        ax.axvline(0.0, color=ink, linestyle="--", linewidth=1.0, alpha=0.8, zorder=1)
        y_vals_all = []
        for idx, ser in enumerate(spec["series"]):
            is_foc = bool(ser.get("highlight", idx == len(spec["series"]) - 1))
            c = accent if is_foc else gray_dark
            mean = np.asarray(ser["mean"], dtype=float)
            if "lo" in ser and "hi" in ser:
                lo, hi = np.asarray(ser["lo"], dtype=float), np.asarray(ser["hi"], dtype=float)
            elif "sem" in ser:
                sem_v = np.asarray(ser["sem"], dtype=float)
                lo, hi = mean - 1.96 * sem_v, mean + 1.96 * sem_v
            else:
                lo, hi = mean, mean
            y_vals_all.extend([float(np.min(lo)), float(np.max(hi))])
            ax.fill_between(t, lo, hi, color=c, alpha=0.18 if is_foc else 0.11, linewidth=0, zorder=2)
            ax.plot(t, mean, color=c, linewidth=2.4 if is_foc else 1.6, label=ser["name"], zorder=3)
        y_lo = min(y_vals_all) if y_vals_all else -1.0
        y_hi = max(y_vals_all) if y_vals_all else 1.0
        y_pad = max(0.5, (y_hi - y_lo) * 0.20)
        for sw in spec.get("sig_windows", []):
            s0, s1 = float(sw["start"]), float(sw["end"])
            ax.axvspan(s0, s1, color=accent, alpha=0.07, zorder=0)
            bar_y = y_lo - y_pad * 0.48
            ax.plot([s0, s1], [bar_y, bar_y], color=accent, linewidth=2.8, solid_capstyle="butt")
            if sw.get("label"):
                ax.text((s0 + s1) / 2.0, bar_y + y_pad * 0.12, sw["label"], ha="center", va="bottom", fontsize=9.5, color=accent, fontweight="bold")
        for pk in spec.get("component_peaks", []):
            ax.annotate(
                pk["label"],
                xy=(float(pk["time_ms"]), float(pk["uv"])),
                xytext=(float(pk["time_ms"]) + 55, float(pk["uv"]) + y_pad * 0.45),
                fontsize=9.6, fontweight="bold", color=ink,
                arrowprops={"arrowstyle": "-", "color": muted, "lw": 0.9},
            )
        ax.set_ylim(y_lo - y_pad * 0.78, y_hi + y_pad * 0.90)
        ax.set_xlim(float(t[0]), float(t[-1]))
        ax.set_xlabel(spec.get("x_label", "时间 (ms)" if is_zh else "Time (ms)"), fontsize=10.2, color=muted)
        ax.set_ylabel(spec.get("y_label", "幅值 (μV)" if is_zh else "Amplitude (μV)"), fontsize=10.2, color=muted)
        ax.grid(axis="y", color=sem["hairline"], linewidth=0.55); ax.set_axisbelow(True)
        ax.legend(frameon=False, fontsize=9.5, loc="upper left", labelcolor=ink)

    elif fig_type == "eeg_topomap":
        ax.set_facecolor(bg)
        ax.set_aspect("equal")
        ax.axis("off")
        if "channels" in spec:
            xs, ys, vals, ch_names = [], [], [], []
            for ch, v in zip(spec["channels"], spec["values"]):
                if ch in EEG_10_20_COORDS:
                    cx, cy = EEG_10_20_COORDS[ch]
                    xs.append(cx); ys.append(cy); vals.append(float(v)); ch_names.append(ch)
            xs_a, ys_a, vals_a = np.asarray(xs), np.asarray(ys), np.asarray(vals)
        else:
            coords = np.asarray(spec["coords"], dtype=float)
            xs_a, ys_a, vals_a = coords[:, 0], coords[:, 1], np.asarray(spec["values"], dtype=float)
            ch_names = spec.get("labels", [f"E{i+1}" for i in range(len(vals_a))])

        grid_res = 120
        gx = np.linspace(-1.02, 1.02, grid_res)
        gy = np.linspace(-1.02, 1.02, grid_res)
        GX, GY = np.meshgrid(gx, gy)
        ZI = _tps_interpolate(xs_a, ys_a, vals_a, GX, GY)
        mask = (GX ** 2 + GY ** 2) > 1.0
        ZI_masked = np.ma.array(ZI, mask=mask)

        # 经典学术发散配色（蓝负 → 极浅白 → 砖红正），避免与青蓝主色撞色且杜绝彩虹噪点
        neg_col = spec.get("neg_color", "#2E6699")
        pos_col = spec.get("pos_color", "#A83A3A")
        div_cmap = mcolors.LinearSegmentedColormap.from_list("lucid_div", [neg_col, "#F8FAFC", pos_col], N=256)
        v_abs = float(spec.get("vabs", max(abs(float(np.min(vals_a))), abs(float(np.max(vals_a))), 1e-3)))
        levels = np.linspace(-v_abs, v_abs, 18)
        cf = ax.contourf(GX, GY, ZI_masked, levels=levels, cmap=div_cmap, extend="both")
        ax.contour(GX, GY, ZI_masked, levels=6, colors=ink, linewidths=0.45, alpha=0.35)

        # 解剖头圈、鼻尖、双耳
        head = mpatches.Circle((0.0, 0.0), 1.0, fill=False, edgecolor=ink, linewidth=1.8, zorder=5)
        ax.add_patch(head)
        ax.plot([-0.14, 0.0, 0.14], [0.99, 1.15, 0.99], color=ink, linewidth=1.8, zorder=5)
        ax.add_patch(mpatches.Arc((-1.00, 0.0), 0.16, 0.42, theta1=90, theta2=270, edgecolor=ink, linewidth=1.6, zorder=5))
        ax.add_patch(mpatches.Arc((1.00, 0.0), 0.16, 0.42, theta1=-90, theta2=90, edgecolor=ink, linewidth=1.6, zorder=5))

        focal_chs = set(spec.get("focal_channels", []))
        for cx, cy, ch in zip(xs_a, ys_a, ch_names):
            is_foc = ch in focal_chs
            ax.scatter([cx], [cy], s=32 if is_foc else 13, color=bg if is_foc else ink, edgecolors=ink if is_foc else "none", linewidths=1.5 if is_foc else 0.0, zorder=6)
            if spec.get("show_ch_labels", False) or is_foc:
                ax.text(cx, cy + (0.11 if cy >= 0 else -0.12), ch, ha="center", va="center", fontsize=9.5, fontweight="bold" if is_foc else "normal", color=ink, zorder=7)

        ax.set_xlim(-1.18, 1.18); ax.set_ylim(-1.12, 1.24)
        cbar = fig.colorbar(cf, ax=ax, fraction=0.048, pad=0.035, shrink=0.78)
        cbar.outline.set_visible(False)
        cbar.ax.tick_params(labelsize=9.5, colors=muted)
        if spec.get("cbar_label"):
            cbar.set_label(spec["cbar_label"], fontsize=9.8, color=muted, labelpad=4)

    elif fig_type == "time_frequency":
        _style_clean_axis(ax, sem, left_spine=True)
        is_zh = _use_zh_labels(spec)
        times = np.asarray(spec["times_ms"], dtype=float)
        freqs = np.asarray(spec["freqs_hz"], dtype=float)
        power = np.asarray(spec["power_db"], dtype=float)
        neg_col = spec.get("neg_color", "#2E6699")
        pos_col = spec.get("pos_color", "#A83A3A")
        div_cmap = mcolors.LinearSegmentedColormap.from_list("lucid_tf", [neg_col, "#F8FAFC", pos_col], N=256)
        v_abs = float(spec.get("vabs", max(abs(float(np.min(power))), abs(float(np.max(power))), 1e-3)))
        im = ax.imshow(
            power, origin="lower", aspect="auto", interpolation="bicubic",
            extent=[float(times[0]), float(times[-1]), float(freqs[0]), float(freqs[-1])],
            cmap=div_cmap, vmin=-v_abs, vmax=v_abs,
        )
        ax.axvline(0.0, color=ink, linestyle="--", linewidth=1.0, alpha=0.85)
        for roi in spec.get("roi_boxes", []):
            t0, t1 = roi["t"]
            f0, f1 = roi["f"]
            rect = mpatches.Rectangle((t0, f0), t1 - t0, f1 - f0, fill=False, edgecolor=ink, linestyle="--", linewidth=1.4, zorder=4)
            ax.add_patch(rect)
            if roi.get("label"):
                ax.text(t0 + (t1 - t0) * 0.5, f1 + 0.7, roi["label"], ha="center", va="bottom", fontsize=9.6, fontweight="bold", color=ink)
        ax.set_xlabel(spec.get("x_label", "时间 (ms)" if is_zh else "Time (ms)"), fontsize=10.2, color=muted)
        ax.set_ylabel(spec.get("y_label", "频率 (Hz)" if is_zh else "Frequency (Hz)"), fontsize=10.2, color=muted)
        cbar = fig.colorbar(im, ax=ax, fraction=0.048, pad=0.03)
        cbar.outline.set_visible(False)
        cbar.ax.tick_params(labelsize=9.5, colors=muted)
        cbar.set_label(spec.get("cbar_label", "ERSP (dB)"), fontsize=9.8, color=muted)

    elif fig_type == "confusion_matrix":
        ax.set_facecolor(bg)
        is_zh = _use_zh_labels(spec)
        classes = spec["classes"]
        raw = np.asarray(spec["matrix"], dtype=float)
        normalize = bool(spec.get("normalize", True))
        row_sums = np.maximum(raw.sum(axis=1, keepdims=True), 1e-9)
        disp = (raw / row_sums * 100.0) if normalize else raw
        seq_cmap = mcolors.LinearSegmentedColormap.from_list("lucid_cm", [sem["surface_alt"], _blend_hex(sem["bg"], accent, 0.42), accent], N=256)
        vmax = 100.0 if normalize else float(np.max(disp))
        im = ax.imshow(disp, cmap=seq_cmap, vmin=0.0, vmax=max(vmax, 1e-6), aspect="equal")
        n_c = len(classes)
        ax.set_xticks(np.arange(n_c)); ax.set_yticks(np.arange(n_c))
        ax.set_xticklabels(classes, fontsize=10.0, color=ink)
        ax.set_yticklabels(classes, fontsize=10.0, color=ink)
        ax.set_xlabel(spec.get("x_label", "预测类别" if is_zh else "Predicted Class"), fontsize=10.2, color=muted)
        ax.set_ylabel(spec.get("y_label", "真实类别" if is_zh else "True Class"), fontsize=10.2, color=muted)
        norm = mcolors.Normalize(vmin=0.0, vmax=max(vmax, 1e-6))
        show_counts = bool(spec.get("show_counts", True))
        for i in range(n_c):
            for j in range(n_c):
                val = disp[i, j]
                rgba = seq_cmap(norm(val))
                txt = f"{val:.1f}%\n({int(round(raw[i, j]))})" if (normalize and show_counts) else (f"{val:.1f}%" if normalize else f"{raw[i, j]:.0f}")
                ax.text(j, i, txt, ha="center", va="center", color=_best_text_on_rgb(rgba[:3]), fontsize=9.5, fontweight="bold" if i == j else "normal")
        for sp in ax.spines.values():
            sp.set_visible(False)
        cbar = fig.colorbar(im, ax=ax, fraction=0.046, pad=0.035)
        cbar.outline.set_visible(False)
        cbar.ax.tick_params(labelsize=9.5, colors=muted)
        if normalize:
            cbar.set_label("%", fontsize=9.6, color=muted)

    elif fig_type == "paired_scatter":
        _style_clean_axis(ax, sem, left_spine=True)
        cond_labels = spec.get("cond_labels", ["基线", "方案"])
        b = np.asarray(spec["before"], dtype=float)
        a = np.asarray(spec["after"], dtype=float)
        rng = np.random.default_rng(int(spec.get("seed", 17)))
        xj_b = rng.uniform(-0.06, 0.06, size=len(b))
        xj_a = rng.uniform(-0.06, 0.06, size=len(a))
        for i in range(len(b)):
            ax.plot([0 + xj_b[i], 1 + xj_a[i]], [b[i], a[i]], color=gray_bar, linewidth=1.0, alpha=0.85, zorder=1)
        ax.scatter(np.zeros(len(b)) + xj_b, b, color=gray_dark, s=36, alpha=0.85, edgecolors=bg, linewidths=0.45, zorder=3)
        ax.scatter(np.ones(len(a)) + xj_a, a, color=accent, s=40, alpha=0.92, edgecolors=bg, linewidths=0.45, zorder=3)
        for pos, vals, col in ((0.0, b, ink), (1.0, a, accent)):
            med = float(np.median(vals))
            q25, q75 = float(np.percentile(vals, 25)), float(np.percentile(vals, 75))
            ax.plot([pos - 0.16, pos + 0.16], [med, med], color=col, linewidth=2.8, zorder=4)
            ax.plot([pos, pos], [q25, q75], color=col, linewidth=1.8, zorder=4)
            unit = spec.get("value_unit", "%")
            ax.text(pos + (0.20 if pos == 1.0 else -0.20), med, f"{med:.1f}{unit}", va="center", ha="left" if pos == 1.0 else "right", fontsize=10.0, fontweight="bold", color=col)
        y_min = min(float(np.min(b)), float(np.min(a)))
        y_max = max(float(np.max(b)), float(np.max(a)))
        span = max(1e-6, y_max - y_min)
        if spec.get("stat_text"):
            by = y_max + span * 0.12
            ax.plot([0, 0, 1, 1], [by - span * 0.03, by, by, by - span * 0.03], color=ink, linewidth=1.1)
            ax.text(0.5, by + span * 0.03, spec["stat_text"], ha="center", va="bottom", fontsize=9.6, fontweight="bold", color=ink)
            ax.set_ylim(y_min - span * 0.10, by + span * 0.24)
        else:
            ax.set_ylim(y_min - span * 0.10, y_max + span * 0.14)
        ax.set_xlim(-0.56, 1.56)
        ax.set_xticks([0, 1]); ax.set_xticklabels(cond_labels, fontsize=10.2, color=ink, fontweight="bold")
        if spec.get("y_label"):
            ax.set_ylabel(spec["y_label"], fontsize=10.2, color=muted)
        ax.grid(axis="y", color=sem["hairline"], linewidth=0.55); ax.set_axisbelow(True)

    elif fig_type == "ablation_comparison":
        _style_clean_axis(ax, sem)
        variants = spec["variants"]
        names = [v["name"] for v in variants]
        means = np.asarray([float(v["mean"]) for v in variants], dtype=float)
        errs = np.asarray([float(v.get("err", 0.0)) for v in variants], dtype=float)
        ys = np.arange(len(variants))
        full_val = next((float(v["mean"]) for v in variants if v.get("is_full")), float(np.max(means)))
        colors = [accent if v.get("is_full") else gray_dark for v in variants]
        ax.barh(ys, means, height=0.58, color=colors, edgecolor="none", zorder=2)
        if np.any(errs > 0):
            ax.errorbar(means, ys, xerr=errs, fmt="none", ecolor=ink, elinewidth=1.1, capsize=3.0, zorder=3)
        unit = spec.get("value_unit", "%")
        span = max(1e-3, float(np.max(means + errs)))
        for y_i, v, m, er in zip(ys, variants, means, errs):
            is_full = bool(v.get("is_full"))
            delta = m - full_val
            lbl = f"{m:.1f}{unit}" if is_full else f"{m:.1f}{unit} ({delta:+.1f})"
            ax.text(m + er + span * 0.02, y_i, lbl, va="center", ha="left", fontsize=9.6, fontweight="bold" if is_full else "normal", color=accent if is_full else muted)
        if spec.get("chance_level") is not None:
            cl = float(spec["chance_level"])
            ax.axvline(cl, color=muted, linestyle="--", linewidth=1.1, zorder=1)
            ax.text(cl, -0.52, spec.get("chance_label", "随机基线"), ha="center", va="bottom", fontsize=9.5, color=muted, fontweight="bold")
        ax.set_yticks(ys); ax.set_yticklabels(names, fontsize=10.0, color=ink)
        ax.set_xlim(float(spec.get("x_min", 0.0)), span * 1.28)
        ax.set_ylim(len(variants) - 0.45, -0.88)
        ax.grid(axis="x", color=sem["hairline"], linewidth=0.55); ax.set_axisbelow(True)
        if spec.get("x_label"):
            ax.set_xlabel(spec["x_label"], fontsize=10.2, color=muted)
    else:
        raise ValueError(f"Unsupported matplotlib figure_type: {fig_type}")

    panel_label = spec.get("panel_label", "")
    panel_title = spec.get("panel_title") or spec.get("inner_title", "")
    if panel_label or panel_title:
        full_t = f"{panel_label}  {panel_title}".strip() if panel_label else panel_title
        ax.set_title(full_t, fontsize=11.4 if is_multi else 12.2, fontweight="bold", color=ink, pad=9, loc="left")


def matplotlib_cmap(name: str) -> Any:
    import matplotlib.pyplot as plt
    return plt.get_cmap(name)


def add_matplotlib_figure(
    slide: Any,
    spec: dict[str, Any],
    left_pt: float,
    top_pt: float,
    width_pt: float,
    height_pt: float,
    theme: dict[str, Any],
) -> Any:
    """栈 2：300 DPI Matplotlib 科研复杂图（支持单图与 multipanel_grid 多面板拼图 + 备注数据留底）。"""
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.font_manager as fm
    import matplotlib.pyplot as plt
    from matplotlib.gridspec import GridSpec

    _configure_matplotlib_fonts(matplotlib, fm)
    sem = _sem_tokens(theme)

    w_in = max(1.5, width_pt / 72.0)
    h_in = max(1.2, height_pt / 72.0)
    dpi = int(spec.get("dpi", 300))
    bg = spec.get("bg_hex", sem["bg"])
    fig_type = spec["figure_type"]

    if fig_type == "multipanel_grid":
        rows = int(spec.get("rows", 1))
        cols = int(spec.get("cols", len(spec["panels"])))
        fig = plt.figure(figsize=(w_in, h_in), dpi=dpi)
        fig.patch.set_facecolor(bg)
        gs = GridSpec(
            rows, cols, figure=fig,
            width_ratios=spec.get("width_ratios"),
            height_ratios=spec.get("height_ratios"),
            wspace=float(spec.get("wspace", 0.38)),
            hspace=float(spec.get("hspace", 0.44)),
        )
        for p_idx, p_spec in enumerate(spec["panels"]):
            r0 = int(p_spec.get("row", p_idx // cols))
            c0 = int(p_spec.get("col", p_idx % cols))
            rs = int(p_spec.get("row_span", 1))
            cs = int(p_spec.get("col_span", 1))
            ax = fig.add_subplot(gs[r0:r0 + rs, c0:c0 + cs])
            _draw_mpl_panel(ax, fig, p_spec, theme, sem, is_multi=True)
        fig.subplots_adjust(left=0.08, right=0.95, top=0.87, bottom=0.16)
    else:
        fig, ax = plt.subplots(figsize=(w_in, h_in), dpi=dpi)
        fig.patch.set_facecolor(bg)
        _draw_mpl_panel(ax, fig, spec, theme, sem, is_multi=False)
        fig.tight_layout(pad=0.65)

    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=dpi, facecolor=bg)
    plt.close(fig)
    buf.seek(0)

    pic = slide.shapes.add_picture(buf, Pt(left_pt), Pt(top_pt), width=Pt(width_pt), height=Pt(height_pt))
    pic.name = spec.get("name", f"mpl_{fig_type}")

    panel_count = len(spec.get("panels", [])) if fig_type == "multipanel_grid" else 1
    note_payload = {
        "source_engine": "matplotlib_300dpi",
        "figure_type": fig_type,
        "data_nature": spec.get("data_nature", "unspecified"),
        "min_font_pt": float(spec.get("min_font_pt", 9.5)),
        "panel_count": panel_count,
        "spec_data": {k: v for k, v in spec.items() if k not in ("bg_hex", "palette")},
    }
    append_speaker_note(slide, f"[可复现图表数据 | {pic.name}]\n{json.dumps(note_payload, ensure_ascii=False)}")
    return pic
