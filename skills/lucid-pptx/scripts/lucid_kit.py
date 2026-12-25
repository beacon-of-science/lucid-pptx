#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
lucid_kit.py — lucid-pptx v3.3 逐页自由创作 SDK（12×8 瑞士网格 + 四风格构图文法 + 语义色彩）。

每一页独立的 `slides/slide_0K.py` 可声明：
    SLIDE_TYPE = "content"      # cover | section | content | evidence | closing
    RHYTHM_ROLE = "evidence_chart"

并实现：
    def build(s: SlideCanvas) -> None: ...
"""

from __future__ import annotations

import copy
import io
import pathlib
from dataclasses import dataclass
from typing import Any

from lxml import etree
from pptx.chart.data import CategoryChartData, XyChartData
from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Pt

from visual_engines import (
    _hex_to_rgb_tuple,
    _rel_lum,
    _sem_tokens,
    add_bleed_image,
    add_matplotlib_figure,
    add_native_diagram,
    add_styled_native_chart,
    add_styled_table,
    append_speaker_note,
    hex_to_rgb,
    set_run_font,
)

SLIDE_W_PT = 960.0
SLIDE_H_PT = 540.0
EMU_PER_PT = 12700.0
VALID_SLIDE_TYPES = ("cover", "section", "content", "evidence", "closing")


@dataclass(frozen=True)
class GridBox:
    x: float
    y: float
    w: float
    h: float

    @property
    def right(self) -> float:
        return self.x + self.w

    @property
    def bottom(self) -> float:
        return self.y + self.h

    @property
    def cx(self) -> float:
        return self.x + self.w / 2.0

    @property
    def cy(self) -> float:
        return self.y + self.h / 2.0


class SwissGrid:
    """12×8（或任意 cols×rows）声明式弹性网格分配器，1-indexed。"""

    def __init__(self, left: float, top: float, width: float, height: float, cols: int = 12, rows: int = 8, col_gap: float = 18.0, row_gap: float = 14.0):
        self.left = left
        self.top = top
        self.width = width
        self.height = height
        self.cols = cols
        self.rows = rows
        self.col_gap = col_gap
        self.row_gap = row_gap
        self.cw = (width - col_gap * (cols - 1)) / cols
        self.rh = (height - row_gap * (rows - 1)) / rows

    def box(self, col: int, row: int, col_span: int = 1, row_span: int = 1, pad: float = 0.0) -> GridBox:
        if col < 1 or row < 1 or col + col_span - 1 > self.cols or row + row_span - 1 > self.rows:
            raise ValueError(f"GridBox out of range: col={col}+{col_span}, row={row}+{row_span} in {self.cols}x{self.rows}")
        x = self.left + (col - 1) * (self.cw + self.col_gap) + pad
        y = self.top + (row - 1) * (self.rh + self.row_gap) + pad
        w = col_span * self.cw + (col_span - 1) * self.col_gap - 2 * pad
        h = row_span * self.rh + (row_span - 1) * self.row_gap - 2 * pad
        return GridBox(x, y, w, h)

    def vsplit_x(self, left_end_col: int) -> float:
        return self.left + left_end_col * self.cw + (left_end_col - 0.5) * self.col_gap

    def hsplit_y(self, top_end_row: int) -> float:
        return self.top + top_end_row * self.rh + (top_end_row - 0.5) * self.row_gap


def _clear_shadow(shape: Any) -> None:
    shape.shadow.inherit = False
    spPr = shape._element.spPr
    for old in spPr.findall(qn("a:effectLst")):
        spPr.remove(old)
    etree.SubElement(spPr, qn("a:effectLst"))


class SlideCanvas:
    """单页自由画布 SDK：封装语义主题 Token、四风格构图文法、12×8 网格、双栈组件与母版占位符。"""

    def __init__(
        self,
        prs: Any,
        theme: dict[str, Any],
        *,
        page_num: int,
        total_pages: int,
        slide_id: str = "",
        slide_type: str = "content",
        rhythm_role: str = "",
        workspace_dir: pathlib.Path | None = None,
        is_template_mode: bool = False,
        default_footer: str = "",
        existing_slide: Any = None,
    ):
        self.prs = prs
        self.theme = theme
        self.sem = _sem_tokens(theme)
        self.style = str(theme.get("style", "editorial")).lower()
        self.fonts = theme.get("fonts", {"latin": "Calibri", "ea": "Microsoft YaHei"})
        self.typo = theme.get("typography", {"title_pt": 23.0, "kicker_pt": 9.5, "body_pt": 13.0, "hero_pt": 72.0, "table_style": "academic_three_line", "margin_x_pt": 48.0, "use_hairline": True})
        self.page_num = int(page_num)
        self.total_pages = int(total_pages)
        self.slide_id = str(slide_id).strip() or f"s{int(page_num):02d}"
        self.slide_type = slide_type if slide_type in VALID_SLIDE_TYPES else "content"
        self.rhythm_role = rhythm_role
        self.workspace_dir = workspace_dir or pathlib.Path.cwd()
        self.is_template_mode = is_template_mode
        self.default_footer = default_footer
        self.slide_w = prs.slide_width / EMU_PER_PT
        self.slide_h = prs.slide_height / EMU_PER_PT
        self.margin_x = float(self.typo.get("margin_x_pt", 48.0))
        self.content_w = self.slide_w - 2 * self.margin_x
        self.body_top = 40.0
        self.footer_y = self.slide_h - 30.0
        self._slide: Any = None
        self._ph_map: dict[int, Any] = {}
        self._used_ph: set[int] = set()
        self._shape_seq = 0
        self._is_revision = existing_slide is not None
        self._notes_replaced = False

        if existing_slide is not None:
            # 原位修订模式：只清空当前目标页形状，绝不影响演示文稿其他页面
            self._slide = existing_slide
            sp_tree = self._slide.shapes._spTree
            for ch in list(sp_tree):
                if etree.QName(ch).localname in ("sp", "pic", "graphicFrame", "grpSp", "cxnSp"):
                    sp_tree.remove(ch)
            self._stamp_slide_meta()
            self.set_bg(self.sem["bg"])
        elif not is_template_mode:
            self._slide = prs.slides.add_slide(prs.slide_layouts[6])
            self._stamp_slide_meta()
            self.set_bg(self.sem["bg"])

    def _stamp_slide_meta(self) -> None:
        if self._slide is None:
            return
        stamp_existing_slide_id(
            self._slide,
            self.slide_id,
            page_num=self.page_num,
            slide_type=self.slide_type,
            rhythm_role=self.rhythm_role,
        )

    def _next_name(self, prefix: str) -> str:
        self._shape_seq += 1
        return f"{prefix}_{self._shape_seq}"

    def _resolve_path(self, p: str | pathlib.Path) -> pathlib.Path:
        pp = pathlib.Path(p)
        if not pp.is_absolute():
            pp = (self.workspace_dir / pp).resolve()
        return pp

    def _ensure_slide(self) -> Any:
        if self._slide is None:
            raise RuntimeError("In template mode, call s.use_template_layout(layout_index) first.")
        return self._slide

    def use_template_layout(self, layout_index: int = 1) -> None:
        layout = self.prs.slide_layouts[layout_index]
        self._slide = self.prs.slides.add_slide(layout)
        self._stamp_slide_meta()
        self._ph_map = {ph.placeholder_format.idx: ph for ph in self._slide.placeholders}
        self._used_ph = set()

    def finalize(self, drop_unused_placeholders: bool = True) -> None:
        if self.is_template_mode and drop_unused_placeholders:
            for idx, ph in list(self._ph_map.items()):
                if idx not in self._used_ph:
                    ph._element.getparent().remove(ph._element)

    def set_bg(self, hex_color: str) -> None:
        slide = self._ensure_slide()
        fill = slide.background.fill
        fill.solid()
        fill.fore_color.rgb = hex_to_rgb(hex_color)

    def _estimate_title_height(self, title: str, width_pt: float, title_pt: float) -> float:
        est_units = sum(1.88 if ord(ch) > 127 else 1.0 for ch in title)
        lines = 2 if ("\n" in title or est_units > (width_pt / (title_pt * 0.56))) else 1
        return 34.0 if lines == 1 else (title_pt * 2.45 + 6.0)

    def set_header(
        self,
        *,
        title: str,
        kicker: str = "",
        tag: str = "",
        subtitle: str = "",
        title_pt: float | None = None,
        hairline: bool | None = None,
    ) -> float:
        """按 4 种风格的专属构图文法渲染页头，使同色系下仍一眼可辨。"""
        self._ensure_slide()
        grammar = str(self.typo.get("header_grammar", "editorial_overline"))
        tpt = float(title_pt if title_pt is not None else self.typo.get("title_pt", 23.0))
        kpt = float(self.typo.get("kicker_pt", 9.5))

        if grammar == "consulting_pillar":
            # 战略咨询风：左侧 3.5pt 竖向强调锚柱 + 右上角反色状态徽章 + 紧凑行动标题
            top_y = 24.0
            pillar_x = self.margin_x
            text_x = self.margin_x + 15.0
            tag_reserve = 128.0 if tag else 0.0
            title_w = self.content_w - 15.0 - tag_reserve
            if kicker:
                self.add_text(GridBox(text_x, top_y, title_w, 16.0), kicker.upper(), name="header_kicker", size_pt=kpt, bold=True, color=self.sem["accent"])
                ty = top_y + 18.0
            else:
                ty = top_y + 2.0
            th = self._estimate_title_height(title, title_w, tpt)
            self.add_text(GridBox(text_x, ty, title_w, th), title, name="slide_title", size_pt=tpt, bold=True, color=self.sem["on_surface"], line_spacing=1.14)
            end_y = ty + th
            if subtitle:
                self.add_text(GridBox(text_x, end_y + 4.0, self.content_w - 15.0, 20.0), subtitle, name="header_subtitle", size_pt=11.5, color=self.sem["on_surface_muted"])
                end_y += 24.0
            self.add_rect(GridBox(pillar_x, top_y + 2.0, 4.0, max(36.0, end_y - top_y - 2.0)), fill=self.sem["accent"], name="header_pillar")
            if tag:
                self.add_rect(GridBox(self.slide_w - self.margin_x - 114.0, top_y + 2.0, 114.0, 22.0), fill=self.sem["surface_inverse"], name="header_tag_bg")
                self.add_text(GridBox(self.slide_w - self.margin_x - 110.0, top_y + 2.0, 106.0, 22.0), tag.upper(), name="header_tag_txt", size_pt=9.2, bold=True, color=self.sem["on_surface_inverse"], align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
            self.body_top = end_y + 20.0
            return self.body_top

        if grammar == "academic_structured":
            # 严谨学术风：顶行章节软底标签 + 结构化研究问题/节号 + 全宽实线分割证据画布
            top_y = 20.0
            rx = self.margin_x
            if tag:
                tw = max(56.0, min(110.0, len(tag) * 9.0 + 22.0))
                self.add_rect(GridBox(rx, top_y, tw, 18.0), fill=self.sem["accent_soft"], border=self.sem["accent"], border_pt=0.6, name="header_pill_bg")
                self.add_text(GridBox(rx, top_y, tw, 18.0), tag, name="header_pill_txt", size_pt=9.0, bold=True, color=self.sem["on_accent_soft"], align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
                rx += tw + 10.0
            if kicker:
                self.add_text(GridBox(rx, top_y + 1.0, self.slide_w - self.margin_x - rx, 17.0), kicker, name="header_kicker", size_pt=kpt, bold=True, color=self.sem["on_surface_muted"])
            ty = 43.0
            th = self._estimate_title_height(title, self.content_w, tpt)
            self.add_text(GridBox(self.margin_x, ty, self.content_w, th), title, name="slide_title", size_pt=tpt, bold=True, color=self.sem["on_surface"], line_spacing=1.15)
            rule_y = ty + th + 8.0
            show_line = True if hairline is None else hairline
            if show_line:
                self.add_rect(GridBox(self.margin_x, rule_y, self.content_w, 1.15), fill=self.sem["on_surface"], name="header_hairline")
            self.body_top = rule_y + 16.0
            return self.body_top

        if grammar == "keynote_minimal":
            # 发布会风：无分割线、更宽页边距、超低存在感角标 + 极端字号落差
            ty = 32.0
            if kicker:
                self.add_text(GridBox(self.margin_x, 24.0, self.content_w, 18.0), kicker.upper(), name="header_kicker", size_pt=kpt, bold=True, color=self.sem["accent"])
                ty = 48.0
            th = self._estimate_title_height(title, self.content_w, tpt)
            self.add_text(GridBox(self.margin_x, ty, self.content_w, th), title, name="slide_title", size_pt=tpt, bold=True, color=self.sem["on_surface"], line_spacing=1.10)
            if hairline:
                self.add_rect(GridBox(self.margin_x, ty + th + 12.0, self.content_w, 0.75), fill=self.sem["hairline"], name="header_hairline")
            self.body_top = ty + th + 28.0
            return self.body_top

        if grammar == "custom_block":
            # 自定义几何色块页头（包豪斯 / 展览感）
            bar_h = 74.0
            self.add_rect(GridBox(self.margin_x, 18.0, 12.0, bar_h), fill=self.sem["accent"], name="header_block_bar")
            self.add_rect(GridBox(self.margin_x + 12.0, 18.0, self.content_w - 12.0, bar_h), fill=self.sem["surface_alt"], name="header_block_bg")
            if kicker:
                self.add_text(GridBox(self.margin_x + 28.0, 26.0, self.content_w - 44.0, 16.0), kicker.upper(), name="header_kicker", size_pt=kpt, bold=True, color=self.sem["accent"], mono=True)
            ty = 44.0 if kicker else 34.0
            self.add_text(GridBox(self.margin_x + 28.0, ty, self.content_w - 44.0, 42.0), title, name="slide_title", size_pt=tpt, bold=True, color=self.sem["on_surface_alt"], line_spacing=1.12)
            self.body_top = 108.0
            return self.body_top

        if grammar == "custom_frame":
            # 自定义双线框式页头（工业蓝图 / 复古报刊风）
            top_y = 20.0
            self.add_rect(GridBox(self.margin_x, top_y, self.content_w, 1.4), fill=self.sem["accent"], name="header_frame_top")
            self.add_rect(GridBox(self.margin_x, top_y + 4.0, self.content_w, 0.5), fill=self.sem["border"], name="header_frame_top2")
            rx = self.margin_x
            if tag:
                tw = max(62.0, min(126.0, len(tag) * 9.0 + 20.0))
                self.add_rect(GridBox(rx, top_y + 10.0, tw, 17.0), fill=None, border=self.sem["accent"], border_pt=0.8, name="header_frame_tag_bg")
                self.add_text(GridBox(rx, top_y + 10.0, tw, 17.0), tag.upper(), name="header_frame_tag_txt", size_pt=9.0, bold=True, color=self.sem["accent"], align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, mono=True)
                rx += tw + 10.0
            if kicker:
                self.add_text(GridBox(rx, top_y + 10.0, self.slide_w - self.margin_x - rx, 17.0), kicker.upper(), name="header_kicker", size_pt=kpt, bold=True, color=self.sem["on_surface_muted"], mono=True)
            ty = top_y + 32.0
            th = self._estimate_title_height(title, self.content_w, tpt)
            self.add_text(GridBox(self.margin_x, ty, self.content_w, th), title, name="slide_title", size_pt=tpt, bold=True, color=self.sem["on_surface"], line_spacing=1.14)
            rule_y = ty + th + 8.0
            self.add_rect(GridBox(self.margin_x, rule_y, self.content_w, 0.6), fill=self.sem["border"], name="header_hairline")
            self.add_rect(GridBox(self.margin_x, rule_y + 3.0, self.content_w, 1.2), fill=self.sem["accent"], name="header_frame_bot")
            self.body_top = rule_y + 18.0
            return self.body_top

        if grammar == "minimal_none":
            ty = 26.0
            if kicker:
                self.add_text(GridBox(self.margin_x, 18.0, self.content_w, 16.0), kicker, name="header_kicker", size_pt=kpt, bold=True, color=self.sem["on_surface_muted"])
                ty = 38.0
            th = self._estimate_title_height(title, self.content_w, tpt)
            self.add_text(GridBox(self.margin_x, ty, self.content_w, th), title, name="slide_title", size_pt=tpt, bold=True, color=self.sem["on_surface"], line_spacing=1.14)
            self.body_top = ty + th + 18.0
            return self.body_top

        # editorial_overline（默认极简编辑风）：左上短强调横杠 + 杂志感角标 + 大字号跨栏标题 + 极细底线
        top_y = 22.0
        self.add_rect(GridBox(self.margin_x, top_y + 6.0, 32.0, 2.5), fill=self.sem["accent"], name="header_accent_bar")
        if kicker:
            self.add_text(GridBox(self.margin_x + 42.0, top_y, self.content_w - 42.0, 16.0), kicker.upper(), name="header_kicker", size_pt=kpt, bold=True, color=self.sem["on_surface_muted"])
        ty = 43.0
        th = self._estimate_title_height(title, self.content_w, tpt)
        self.add_text(GridBox(self.margin_x, ty, self.content_w, th), title, name="slide_title", size_pt=tpt, bold=True, color=self.sem["on_surface"], line_spacing=1.14)
        rule_y = ty + th + 10.0
        show_line = self.typo.get("use_hairline", True) if hairline is None else hairline
        if show_line:
            self.add_rect(GridBox(self.margin_x, rule_y, self.content_w, 0.75), fill=self.sem["hairline"], name="header_hairline")
        self.body_top = rule_y + 20.0
        return self.body_top

    def set_footer(self, source: str = "", show_page_num: bool = True, color: str | None = None) -> None:
        src = source or self.default_footer
        fg = color or self.sem["on_surface_muted"]
        if src:
            self.add_text(
                GridBox(self.margin_x, self.footer_y, self.content_w - 86.0, 18.0),
                src, name="footer_source", size_pt=9.1, color=fg,
            )
        if show_page_num:
            self.add_text(
                GridBox(self.slide_w - self.margin_x - 76.0, self.footer_y, 76.0, 18.0),
                f"{self.page_num:02d} / {self.total_pages:02d}",
                name="footer_page_num", size_pt=9.1, bold=True, color=fg, align=PP_ALIGN.RIGHT,
            )

    def set_notes(self, text: str, *, replace: bool | None = None) -> None:
        slide = self._ensure_slide()
        should_replace = (self._is_revision and not self._notes_replaced) if replace is None else replace
        if should_replace:
            slide.notes_slide.notes_text_frame.text = str(text)
            self._notes_replaced = True
        else:
            append_speaker_note(slide, text)

    def grid(self, cols: int = 12, rows: int = 8, *, top: float | None = None, bottom_pad: float = 18.0, col_gap: float = 18.0, row_gap: float = 14.0) -> SwissGrid:
        t = self.body_top if top is None else top
        h = (self.footer_y - bottom_pad) - t
        return SwissGrid(self.margin_x, t, self.content_w, h, cols=cols, rows=rows, col_gap=col_gap, row_gap=row_gap)

    def add_rect(self, box: GridBox, *, fill: str | None = None, border: str | None = None, border_pt: float = 0.75, name: str | None = None) -> Any:
        shp = self._ensure_slide().shapes.add_shape(MSO_SHAPE.RECTANGLE, Pt(box.x), Pt(box.y), Pt(box.w), Pt(box.h))
        shp.name = name or self._next_name("rect")
        _clear_shadow(shp)
        if fill:
            shp.fill.solid(); shp.fill.fore_color.rgb = hex_to_rgb(fill)
        else:
            shp.fill.background()
        if border:
            shp.line.color.rgb = hex_to_rgb(border); shp.line.width = Pt(border_pt)
        else:
            shp.line.fill.background()
        return shp

    def add_vrule(self, x: float, y: float, h: float, *, color: str | None = None, width_pt: float = 0.75) -> Any:
        return self.add_rect(GridBox(x, y, width_pt, h), fill=color or self.sem["hairline"], name=self._next_name("vrule"))

    def add_hrule(self, x: float, y: float, w: float, *, color: str | None = None, height_pt: float = 0.75) -> Any:
        return self.add_rect(GridBox(x, y, w, height_pt), fill=color or self.sem["hairline"], name=self._next_name("hrule"))

    def add_text(
        self, box: GridBox, text: str, *, name: str | None = None, size_pt: float | None = None,
        bold: bool = False, italic: bool = False, color: str | None = None,
        align: PP_ALIGN = PP_ALIGN.LEFT, valign: MSO_ANCHOR = MSO_ANCHOR.TOP,
        line_spacing: float = 1.25, space_after_pt: float = 0.0, mono: bool = False,
    ) -> Any:
        tb = self._ensure_slide().shapes.add_textbox(Pt(box.x), Pt(box.y), Pt(box.w), Pt(box.h))
        tb.name = name or self._next_name("txt")
        tf = tb.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = valign
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = Pt(0)
        sz = float(size_pt if size_pt is not None else self.typo.get("body_pt", 13.0))
        clr = color or self.sem["on_surface"]
        lines = str(text).split("\n")
        for i, line in enumerate(lines):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.alignment = align
            p.line_spacing = line_spacing
            p.space_after = Pt(space_after_pt if i < len(lines) - 1 else 0.0)
            r = p.add_run(); r.text = line
            set_run_font(r, sz, bold=bold, italic=italic, color_hex=clr, latin=self.fonts["latin"], ea=self.fonts["ea"], mono=mono)
        return tb

    def add_phrases(self, box: GridBox, items: list[str], *, size_pt: float | None = None, space_after_pt: float = 11.0, color: str | None = None, name: str | None = None) -> Any:
        tb = self._ensure_slide().shapes.add_textbox(Pt(box.x), Pt(box.y), Pt(box.w), Pt(box.h))
        tb.name = name or self._next_name("phrases")
        tf = tb.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = Pt(0)
        sz = float(size_pt if size_pt is not None else self.typo.get("body_pt", 13.0))
        clr = color or self.sem["on_surface"]
        for i, it in enumerate(items):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.line_spacing = 1.28
            p.space_after = Pt(space_after_pt if i < len(items) - 1 else 0.0)
            r0 = p.add_run(); r0.text = "—  "
            set_run_font(r0, sz, bold=True, color_hex=self.sem["accent"], latin=self.fonts["latin"], ea=self.fonts["ea"])
            r1 = p.add_run(); r1.text = str(it)
            set_run_font(r1, sz, bold=False, color_hex=clr, latin=self.fonts["latin"], ea=self.fonts["ea"])
        return tb

    def add_hero_metric(self, box: GridBox, *, value: str, label: str = "", sub: str = "", value_pt: float = 56.0, color: str | None = None, name: str = "metric_anchor") -> None:
        y = box.y
        if label:
            self.add_text(GridBox(box.x, y, box.w, 20.0), label, name=f"{name}_lbl", size_pt=11.0, bold=True, color=self.sem["on_surface_muted"])
            y += 24.0
        self.add_text(GridBox(box.x, y, box.w, value_pt * 1.18), value, name=name, size_pt=value_pt, bold=True, color=color or self.sem["accent"], line_spacing=1.0)
        y += value_pt * 1.22
        if sub:
            self.add_text(GridBox(box.x, y, box.w, max(24.0, box.bottom - y)), sub, name=f"{name}_sub", size_pt=13.0, bold=True, color=self.sem["on_surface"], line_spacing=1.28)

    # ── 四风格差异化构图辅助件 ──
    def add_editorial_caption(self, box: GridBox, text: str, *, lead: str = "") -> None:
        """Editorial 杂志式侧栏图注（顶部短细线 + 斜体/低调文字）。"""
        self.add_hrule(box.x, box.y, min(42.0, box.w), color=self.sem["accent"], height_pt=1.5)
        y = box.y + 10.0
        if lead:
            self.add_text(GridBox(box.x, y, box.w, 18.0), lead, name=self._next_name("ed_cap_lbl"), size_pt=10.0, bold=True, color=self.sem["on_surface"])
            y += 20.0
        self.add_text(GridBox(box.x, y, box.w, max(24.0, box.bottom - y)), text, name=self._next_name("ed_cap"), size_pt=11.2, italic=True, color=self.sem["on_surface_muted"], line_spacing=1.35)

    def add_card(self, box: GridBox, *, title: str = "", body: str = "", badge: str = "", role: str = "alt") -> None:
        """Consulting 微底块卡片分区（语义色保障对比度）。"""
        if role == "inverse":
            fill_c, bdr_c, tc, bc, bdgc = self.sem["surface_inverse"], self.sem["surface_inverse"], self.sem["on_surface_inverse"], self.sem["on_surface_inverse_muted"], self.sem["on_surface_inverse_accent"]
        elif role == "accent_soft":
            fill_c, bdr_c, tc, bc, bdgc = self.sem["accent_soft"], self.sem["accent"], self.sem["on_accent_soft"], self.sem["on_surface"], self.sem["on_accent_soft"]
        else:
            fill_c, bdr_c, tc, bc, bdgc = self.sem["surface_alt"], self.sem["border"], self.sem["on_surface_alt"], self.sem["on_surface_muted"], self.sem["accent"]
        self.add_rect(box, fill=fill_c, border=bdr_c, border_pt=0.75, name=self._next_name("card_bg"))
        y = box.y + 14.0
        if badge:
            self.add_text(GridBox(box.x + 16.0, y, box.w - 32.0, 17.0), badge.upper(), name=self._next_name("card_lbl"), size_pt=9.5, bold=True, color=bdgc)
            y += 20.0
        if title:
            self.add_text(GridBox(box.x + 16.0, y, box.w - 32.0, 26.0), title, name=self._next_name("card_title"), size_pt=14.0, bold=True, color=tc)
            y += 28.0
        if body:
            self.add_text(GridBox(box.x + 16.0, y, box.w - 32.0, max(20.0, box.bottom - y - 12.0)), body, name=self._next_name("card_body"), size_pt=12.0, color=bc, line_spacing=1.32)

    def add_takeaway_bar(self, text: str, *, label: str = "ACTION", box: GridBox | None = None) -> None:
        """Consulting 底部决策结论条（左强调竖条 + 软底块）。"""
        bx = box or GridBox(self.margin_x, self.footer_y - 46.0, self.content_w, 34.0)
        self.add_rect(bx, fill=self.sem["accent_soft"], name=self._next_name("takeaway_bg"))
        self.add_rect(GridBox(bx.x, bx.y, 4.0, bx.h), fill=self.sem["accent"], name=self._next_name("takeaway_bar"))
        self.add_text(GridBox(bx.x + 14.0, bx.y, 72.0, bx.h), label.upper(), name=self._next_name("takeaway_lbl"), size_pt=9.5, bold=True, color=self.sem["on_accent_soft"], valign=MSO_ANCHOR.MIDDLE)
        self.add_text(GridBox(bx.x + 92.0, bx.y, bx.w - 104.0, bx.h), text, name=self._next_name("takeaway_txt"), size_pt=12.2, bold=True, color=self.sem["on_surface"], valign=MSO_ANCHOR.MIDDLE)

    def add_citation_strip(self, text: str, *, box: GridBox | None = None) -> None:
        """Academic 证据口径与文献标注栏（贴近页脚上方）。"""
        bx = box or GridBox(self.margin_x, self.footer_y - 34.0, self.content_w, 24.0)
        self.add_rect(bx, fill=self.sem["surface_alt"], name=self._next_name("cite_bg"))
        self.add_rect(GridBox(bx.x, bx.y, bx.w, 0.75), fill=self.sem["border"], name=self._next_name("cite_rule"))
        self.add_text(GridBox(bx.x + 10.0, bx.y, bx.w - 20.0, bx.h), text, name=self._next_name("cite_footnote"), size_pt=9.2, color=self.sem["on_surface_muted"], valign=MSO_ANCHOR.MIDDLE)

    def add_panel_label(self, box: GridBox, label: str) -> None:
        """Academic 多面板图组角标 (a) / (b) / (c)。"""
        self.add_text(box, label, name=self._next_name("panel_lbl"), size_pt=11.0, bold=True, color=self.sem["on_surface"])

    def add_statement(self, box: GridBox, text: str, *, sub: str = "", size_pt: float = 34.0, align: PP_ALIGN = PP_ALIGN.LEFT) -> None:
        """Keynote 高冲击单句叙事块。"""
        self.add_text(GridBox(box.x, box.y, box.w, box.h * 0.62), text, name=self._next_name("stmt_main"), size_pt=size_pt, bold=True, color=self.sem["on_surface"], align=align, valign=MSO_ANCHOR.BOTTOM, line_spacing=1.18)
        if sub:
            self.add_text(GridBox(box.x, box.y + box.h * 0.66, box.w, box.h * 0.30), sub, name=self._next_name("stmt_sub"), size_pt=15.0, color=self.sem["on_surface_muted"], align=align, valign=MSO_ANCHOR.TOP, line_spacing=1.35)

    def add_bleed_image(
        self,
        box: GridBox,
        image_path: str | pathlib.Path,
        *,
        name: str = "bleed_img",
        focus: tuple[float, float] = (0.5, 0.5),
        scrim: str | None = None,
        scrim_hex: str = "#0B0D12",
        scrim_strength: float = 0.72,
        credit: str = "",
    ) -> Any:
        return add_bleed_image(
            self._ensure_slide(),
            self._resolve_path(image_path),
            box.x, box.y, box.w, box.h,
            name=name,
            focus=focus,
            scrim=scrim,
            scrim_hex=scrim_hex,
            scrim_strength=scrim_strength,
            credit=credit,
        )

    def add_node(self, box: GridBox, *, title: str, sub: str = "", badge: str = "", role: str = "normal") -> GridBox:
        """自由绘制语义色彩概念图节点（role: muted | normal | focal | soft | dark | inverse | accent）。"""
        s = self.sem
        if role == "focal":
            fill, bdr, bdr_w, tc, sc, bc = s["surface"], s["accent"], 1.8, s["accent"], s["on_surface"], s["accent"]
        elif role in ("dark", "inverse"):
            fill, bdr, bdr_w, tc, sc, bc = s["surface_inverse"], s["surface_inverse"], 1.0, s["on_surface_inverse"], s["on_surface_inverse_muted"], s["on_surface_inverse_accent"]
        elif role == "accent":
            fill, bdr, bdr_w, tc, sc, bc = s["accent_fill"], s["accent_fill"], 1.0, s["on_accent"], s["on_accent"], s["on_accent"]
        elif role == "soft":
            fill, bdr, bdr_w, tc, sc, bc = s["accent_soft"], s["accent"], 1.0, s["on_accent_soft"], s["on_surface"], s["on_accent_soft"]
        elif role == "muted":
            fill, bdr, bdr_w, tc, sc, bc = s["surface_alt"], s["border"], 0.75, s["on_surface_alt"], s["on_surface_muted"], s["on_surface_muted"]
        else:
            fill, bdr, bdr_w, tc, sc, bc = s["surface"], s["on_surface"], 1.1, s["on_surface"], s["on_surface_muted"], s["on_surface_muted"]

        self.add_rect(box, fill=fill, border=bdr, border_pt=bdr_w, name=self._next_name("diagram_node"))
        y = box.y + 11.0
        if badge:
            self.add_text(GridBox(box.x + 13.0, y, box.w - 26.0, 17.0), badge, name=self._next_name("diagram_nbadge"), size_pt=9.8, bold=True, color=bc)
            y += 20.0
        self.add_text(GridBox(box.x + 13.0, y, box.w - 26.0, 26.0), title, name=self._next_name("diagram_ntitle"), size_pt=14.0, bold=True, color=tc)
        if sub:
            self.add_text(GridBox(box.x + 13.0, y + 28.0, box.w - 26.0, max(18.0, box.bottom - y - 34.0)), sub, name=self._next_name("diagram_nsub"), size_pt=11.0, color=sc, line_spacing=1.24)
        return box

    def connect(self, src: GridBox, dst: GridBox, *, direction: str = "right", broken: bool = False, focal: bool = True) -> None:
        slide = self._ensure_slide()
        if direction == "right":
            gap = max(8.0, dst.x - src.right)
            aw, ah = min(22.0, gap - 6.0), 13.0
            ax, ay = src.right + (gap - aw) / 2.0, (src.cy + dst.cy) / 2.0 - ah / 2.0
            shape_t = MSO_SHAPE.RIGHT_ARROW
        elif direction == "down":
            gap = max(8.0, dst.y - src.bottom)
            aw, ah = 13.0, min(20.0, gap - 6.0)
            ax, ay = (src.cx + dst.cx) / 2.0 - aw / 2.0, src.bottom + (gap - ah) / 2.0
            shape_t = MSO_SHAPE.DOWN_ARROW
        else:
            raise ValueError(f"Unsupported direction: {direction}")

        if broken:
            self.add_text(GridBox(ax - 4.0, ay - 3.0, aw + 8.0, ah + 6.0), "✕", name=self._next_name("diagram_break"), size_pt=14.0, bold=True, color=self.sem["accent"], align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
            return
        arr = slide.shapes.add_shape(shape_t, Pt(ax), Pt(ay), Pt(aw), Pt(ah))
        arr.name = self._next_name("diagram_arrow")
        _clear_shadow(arr)
        arr.fill.solid()
        arr.fill.fore_color.rgb = hex_to_rgb(self.sem["accent"] if focal else self.sem["on_surface_muted"])
        arr.line.fill.background()

    def add_native_table(self, box: GridBox, spec: dict[str, Any], *, title: str = "", caption: str = "") -> Any:
        y, h = box.y, box.h
        if title:
            self.add_text(GridBox(box.x, y, box.w, 22.0), title, name=self._next_name("tbl_lbl"), size_pt=12.0, bold=True, color=self.sem["on_surface"])
            y += 26.0; h -= 26.0
        if caption:
            h -= 20.0
        s_copy = {"style": self.typo.get("table_style", "academic_three_line"), **spec}
        shp = add_styled_table(self._ensure_slide(), s_copy, box.x, y, box.w, h, self.theme, self.fonts)
        if caption:
            cap_italic = self.typo.get("caption_style") == "editorial_italic"
            self.add_text(GridBox(box.x, y + h + 5.0, box.w, 16.0), caption, name=self._next_name("tbl_cap"), size_pt=9.2, italic=cap_italic, color=self.sem["on_surface_muted"])
        return shp

    def add_native_chart(self, box: GridBox, spec: dict[str, Any], *, title: str = "", caption: str = "") -> Any:
        y, h = box.y, box.h
        if title:
            self.add_text(GridBox(box.x, y, box.w, 22.0), title, name=self._next_name("chart_lbl"), size_pt=12.0, bold=True, color=self.sem["on_surface"])
            y += 26.0; h -= 26.0
        if caption:
            h -= 20.0
        shp = add_styled_native_chart(self._ensure_slide(), spec, box.x, y, box.w, h, self.theme, self.fonts)
        if caption:
            cap_italic = self.typo.get("caption_style") == "editorial_italic"
            self.add_text(GridBox(box.x, y + h + 5.0, box.w, 16.0), caption, name=self._next_name("chart_cap"), size_pt=9.2, italic=cap_italic, color=self.sem["on_surface_muted"])
        return shp

    def add_matplotlib_figure(self, box: GridBox, spec: dict[str, Any], *, title: str = "", caption: str = "") -> Any:
        y, h = box.y, box.h
        if title:
            self.add_text(GridBox(box.x, y, box.w, 22.0), title, name=self._next_name("fig_lbl"), size_pt=12.0, bold=True, color=self.sem["on_surface"])
            y += 26.0; h -= 26.0
        if caption:
            h -= 20.0
        shp = add_matplotlib_figure(self._ensure_slide(), spec, box.x, y, box.w, h, self.theme)
        if caption:
            cap_italic = self.typo.get("caption_style") == "editorial_italic"
            self.add_text(GridBox(box.x, y + h + 5.0, box.w, 16.0), caption, name=self._next_name("fig_cap"), size_pt=9.2, italic=cap_italic, color=self.sem["on_surface_muted"])
        return shp

    def add_diagram(self, box: GridBox, spec: dict[str, Any]) -> None:
        add_native_diagram(self._ensure_slide(), spec, box.x, box.y, box.w, box.h, self.theme, self.fonts)

    # ── 母版占位符模式专用 API ──
    def _pop_ph_box(self, idx: int) -> GridBox:
        if idx not in self._ph_map:
            raise KeyError(f"Placeholder idx={idx} missing (available={sorted(self._ph_map.keys())})")
        self._used_ph.add(idx)
        ph = self._ph_map[idx]
        box = GridBox(ph.left / EMU_PER_PT, ph.top / EMU_PER_PT, ph.width / EMU_PER_PT, ph.height / EMU_PER_PT)
        ph._element.getparent().remove(ph._element)
        return box

    def fill_placeholder_text(self, idx: int, text: str, *, size_pt: float = 20.0, bold: bool = True, color: str | None = None) -> None:
        if idx not in self._ph_map:
            raise KeyError(f"Placeholder idx={idx} missing (available={sorted(self._ph_map.keys())})")
        self._used_ph.add(idx)
        tf = self._ph_map[idx].text_frame
        tf.clear(); tf.word_wrap = True
        r = tf.paragraphs[0].add_run(); r.text = str(text)
        set_run_font(r, size_pt, bold=bold, color_hex=color or self.sem["on_surface"], latin=self.fonts["latin"], ea=self.fonts["ea"])

    def fill_placeholder_table(self, idx: int, spec: dict[str, Any], *, title: str = "") -> Any:
        return self.add_native_table(self._pop_ph_box(idx), spec, title=title)

    def fill_placeholder_chart(self, idx: int, spec: dict[str, Any], *, title: str = "") -> Any:
        return self.add_native_chart(self._pop_ph_box(idx), spec, title=title)

    def fill_placeholder_figure(self, idx: int, spec: dict[str, Any], *, title: str = "") -> Any:
        return self.add_matplotlib_figure(self._pop_ph_box(idx), spec, title=title)


def _contrast_ratio_hex(fg_hex: str, bg_hex: str) -> float:
    l1 = _rel_lum(_hex_to_rgb_tuple(fg_hex))
    l2 = _rel_lum(_hex_to_rgb_tuple(bg_hex))
    hi, lo = max(l1, l2), min(l1, l2)
    return (hi + 0.05) / (lo + 0.05)


def _solid_fill_hex(shape: Any) -> str | None:
    try:
        fill = shape.fill
        if fill.type is None:
            return None
        from pptx.enum.dml import MSO_FILL
        if fill.type == MSO_FILL.SOLID and fill.fore_color and fill.fore_color.rgb is not None:
            return f"#{str(fill.fore_color.rgb).upper()}"
    except Exception:
        return None
    return None


def _run_color_hex(run: Any) -> str | None:
    try:
        if run.font.color and run.font.color.type is not None and run.font.color.rgb is not None:
            return f"#{str(run.font.color.rgb).upper()}"
    except Exception:
        return None
    return None


def apply_surgical_patch_text(slide: Any, edits: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """原位修改目标文本框/占位符文字，保留原始 run 样式与同页其余所有元素。"""
    if not edits:
        raise ValueError("PATCH_EDITS_EMPTY: 'edits' must be a non-empty list.")
    applied: list[dict[str, Any]] = []

    for edit in edits:
        target_name = str(edit.get("target_shape", "")).strip()
        ph_idx = edit.get("placeholder_idx", None)
        match_text = str(edit.get("match_text", ""))
        if "new_text" not in edit:
            raise ValueError(f"PATCH_NEW_TEXT_MISSING: {edit}")
        new_text = str(edit["new_text"])
        replace_mode = str(edit.get("replace_mode", "")).strip().lower()
        if not replace_mode:
            replace_mode = "substring" if (match_text and not target_name and ph_idx is None) else "shape"

        matched_shapes: list[Any] = []
        for sh in slide.shapes:
            if not sh.has_text_frame:
                continue
            if target_name and sh.name != target_name:
                continue
            if ph_idx is not None:
                if not sh.is_placeholder or int(sh.placeholder_format.idx) != int(ph_idx):
                    continue
            if match_text and match_text not in sh.text_frame.text:
                continue
            matched_shapes.append(sh)

        if not matched_shapes:
            raise ValueError(f"PATCH_TARGET_NOT_FOUND: {edit}")

        for sh in matched_shapes:
            tf = sh.text_frame
            old_text = tf.text
            if replace_mode == "substring" and match_text:
                replaced_any = False
                for p in tf.paragraphs:
                    full_p = p.text
                    if match_text not in full_p:
                        continue
                    # 优先在单个 run 内替换以完好保留混合格式
                    done_in_run = False
                    for r in p.runs:
                        if match_text in r.text:
                            r.text = r.text.replace(match_text, new_text)
                            done_in_run = True
                            replaced_any = True
                    if not done_in_run:
                        # 跨 run 子串：克隆首个非空 run 的 <a:rPr> 并重建该段落 run
                        first_rpr = None
                        for r in p.runs:
                            rpr_el = r._r.find(qn("a:rPr"))
                            if rpr_el is not None:
                                first_rpr = copy.deepcopy(rpr_el)
                                break
                        updated_p = full_p.replace(match_text, new_text)
                        for r_el in list(p._p.findall(qn("a:r"))):
                            p._p.remove(r_el)
                        nr = p.add_run()
                        nr.text = updated_p
                        if first_rpr is not None:
                            old_rpr = nr._r.find(qn("a:rPr"))
                            if old_rpr is not None:
                                nr._r.remove(old_rpr)
                            nr._r.insert(0, first_rpr)
                        replaced_any = True
                if not replaced_any:
                    raise ValueError(f"PATCH_TARGET_NOT_FOUND: match_text '{match_text}' in shape '{sh.name}'")
            else:
                # 整框替换：保留首个非空 run 的 <a:rPr> 与首段对齐属性
                p0 = tf.paragraphs[0]
                first_rpr = None
                for p in tf.paragraphs:
                    for r in p.runs:
                        if r.text:
                            rpr_el = r._r.find(qn("a:rPr"))
                            if rpr_el is not None:
                                first_rpr = copy.deepcopy(rpr_el)
                                break
                    if first_rpr is not None:
                        break
                if first_rpr is None:
                    for p in tf.paragraphs:
                        for r in p.runs:
                            rpr_el = r._r.find(qn("a:rPr"))
                            if rpr_el is not None:
                                first_rpr = copy.deepcopy(rpr_el)
                                break
                        if first_rpr is not None:
                            break
                p0_pPr = p0._p.find(qn("a:pPr"))
                saved_pPr = copy.deepcopy(p0_pPr) if p0_pPr is not None else None
                lines = new_text.split("\n")
                # 清除多余段落与 run，但保留首段 pPr
                for p_extra in list(tf.paragraphs[1:]):
                    p_extra._p.getparent().remove(p_extra._p)
                for child_el in list(p0._p):
                    if etree.QName(child_el).localname in ("r", "br", "fld"):
                        p0._p.remove(child_el)
                if saved_pPr is not None and p0._p.find(qn("a:pPr")) is None:
                    p0._p.insert(0, saved_pPr)
                for li, line_txt in enumerate(lines):
                    p_cur = p0 if li == 0 else tf.add_paragraph()
                    if li > 0 and saved_pPr is not None and p_cur._p.find(qn("a:pPr")) is None:
                        p_cur._p.insert(0, copy.deepcopy(saved_pPr))
                    nr = p_cur.add_run()
                    nr.text = line_txt
                    if first_rpr is not None:
                        old_rpr = nr._r.find(qn("a:rPr"))
                        if old_rpr is not None:
                            nr._r.remove(old_rpr)
                        nr._r.insert(0, copy.deepcopy(first_rpr))

            applied.append({"shape_name": sh.name, "replace_mode": replace_mode, "old_text": old_text, "new_text": tf.text})

    return applied


def apply_surgical_replace_asset(slide: Any, spec: dict[str, Any], workspace_dir: pathlib.Path) -> dict[str, Any]:
    """原位替换目标图片形状，精确保留坐标尺寸与 XML Z-order，不触动同页其余元素。"""
    from PIL import Image, ImageOps

    target_name = str(spec.get("target_shape", "")).strip()
    pic_index = int(spec.get("pic_index", 0))
    img_raw = str(spec.get("image_path", "")).strip()
    if not img_raw:
        raise ValueError("ASSET_IMAGE_PATH_MISSING: 'image_path' is required.")
    img_path = pathlib.Path(img_raw)
    if not img_path.is_absolute():
        img_path = (workspace_dir / img_path).resolve()
    if not img_path.is_file():
        raise FileNotFoundError(f"Replacement image not found: {img_path}")
    focus_raw = spec.get("focus", [0.5, 0.5])
    focus = (float(focus_raw[0]), float(focus_raw[1]))

    pics = [
        sh for sh in slide.shapes
        if sh.shape_type == MSO_SHAPE_TYPE.PICTURE or etree.QName(sh._element).localname == "pic"
    ]
    target_pic = None
    if target_name:
        target_pic = next((sh for sh in pics if sh.name == target_name), None)
    elif 0 <= pic_index < len(pics):
        target_pic = pics[pic_index]
    if target_pic is None:
        raise ValueError(f"ASSET_TARGET_NOT_FOUND: target_shape={target_name!r}, pic_index={pic_index}, available={[p.name for p in pics]}")

    left, top, width, height = int(target_pic.left), int(target_pic.top), int(target_pic.width), int(target_pic.height)
    orig_name = target_pic.name
    old_el = target_pic._element
    sp_tree = slide.shapes._spTree
    z_idx = list(sp_tree).index(old_el)

    target_w_px = max(120, int(round((width / EMU_PER_PT) / 72.0 * 300.0)))
    target_h_px = max(120, int(round((height / EMU_PER_PT) / 72.0 * 300.0)))
    with Image.open(img_path) as im:
        im_rgb = im.convert("RGBA") if im.mode in ("RGBA", "LA", "P") else im.convert("RGB")
        fitted = ImageOps.fit(im_rgb, (target_w_px, target_h_px), method=Image.Resampling.LANCZOS, centering=focus)
        buf = io.BytesIO()
        fitted.save(buf, format="PNG")
        buf.seek(0)

    new_pic = slide.shapes.add_picture(buf, left, top, width=width, height=height)
    new_pic.name = orig_name
    new_el = new_pic._element
    sp_tree.remove(new_el)
    sp_tree.insert(z_idx, new_el)
    sp_tree.remove(old_el)

    return {
        "shape_name": orig_name,
        "z_index": z_idx,
        "image_path": str(img_path),
        "box_pt": [round(left / EMU_PER_PT, 2), round(top / EMU_PER_PT, 2), round(width / EMU_PER_PT, 2), round(height / EMU_PER_PT, 2)],
    }


def apply_surgical_update_chart(slide: Any, spec: dict[str, Any]) -> dict[str, Any]:
    """原位调用 chart.replace_data 更新原生图表数据，保留图表样式与同页其余元素。"""
    target_name = str(spec.get("target_shape", "")).strip()
    chart_index = int(spec.get("chart_index", 0))
    series_list = spec.get("series", [])
    if not series_list:
        raise ValueError("CHART_SERIES_MISSING: 'series' must be a non-empty list.")

    charts = [sh for sh in slide.shapes if sh.has_chart]
    target_sh = None
    if target_name:
        target_sh = next((sh for sh in charts if sh.name == target_name), None)
    elif 0 <= chart_index < len(charts):
        target_sh = charts[chart_index]
    if target_sh is None:
        raise ValueError(f"CHART_TARGET_NOT_FOUND: target_shape={target_name!r}, chart_index={chart_index}, available={[c.name for c in charts]}")

    if "points" in series_list[0]:
        cd = XyChartData()
        for ser in series_list:
            s_obj = cd.add_series(str(ser.get("name", "Series")))
            for pt in ser["points"]:
                s_obj.add_data_point(float(pt[0]), float(pt[1]))
    else:
        categories = [str(c) for c in spec.get("categories", [])]
        if not categories:
            raise ValueError("CHART_CATEGORIES_MISSING: 'categories' is required for category charts.")
        cd = CategoryChartData()
        cd.categories = categories
        for ser in series_list:
            cd.add_series(str(ser.get("name", "Series")), [float(v) for v in ser.get("values", [])])

    target_sh.chart.replace_data(cd)
    return {
        "shape_name": target_sh.name,
        "series_count": len(series_list),
        "categories_count": len(spec.get("categories", [])),
    }


def apply_surgical_restyle(slide: Any, theme: dict[str, Any]) -> dict[str, Any]:
    """按 theme.json 语义色与字体原位刷新单页配色/对比度，保留全部文本内容、坐标与图表图片。"""
    sem = _sem_tokens(theme)
    fonts = theme.get("fonts", {"latin": "Calibri", "ea": "Microsoft YaHei"})
    bg_hex = sem["bg"]
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = hex_to_rgb(bg_hex)

    shapes_updated = 0
    runs_recolored = 0
    for sh in slide.shapes:
        if not sh.has_text_frame:
            continue
        local_bg = _solid_fill_hex(sh) or bg_hex
        local_dark = _rel_lum(_hex_to_rgb_tuple(local_bg)) < 0.25
        fallback_fg = sem["on_surface_inverse"] if (local_dark != (_rel_lum(_hex_to_rgb_tuple(bg_hex)) < 0.25)) else sem["on_surface"]
        if _contrast_ratio_hex(fallback_fg, local_bg) < 4.5:
            fallback_fg = "#FFFFFF" if local_dark else "#111111"

        touched = False
        for p in sh.text_frame.paragraphs:
            for r in p.runs:
                if not r.text:
                    continue
                cur_fg = _run_color_hex(r)
                need_recolor = (cur_fg is None) or (_contrast_ratio_hex(cur_fg, local_bg) < 4.5)
                target_fg = fallback_fg if need_recolor else cur_fg
                sz = r.font.size.pt if r.font.size is not None else 12.0
                set_run_font(
                    r,
                    sz,
                    bold=bool(r.font.bold),
                    italic=bool(r.font.italic),
                    color_hex=target_fg,
                    latin=fonts["latin"],
                    ea=fonts["ea"],
                )
                if need_recolor:
                    runs_recolored += 1
                touched = True
        if touched:
            shapes_updated += 1

    return {"bg": bg_hex, "shapes_updated": shapes_updated, "runs_recolored": runs_recolored}


def stamp_existing_slide_id(
    slide: Any,
    slide_id: str,
    page_num: int | None = None,
    *,
    slide_type: str | None = None,
    rhythm_role: str | None = None,
) -> None:
    """在 <p:cSld name="..."> 写入/更新稳定 lucid:id，不触碰幻灯片上的任何形状。"""
    cSld = slide._element.find(qn("p:cSld"))
    if cSld is None:
        return
    cur = cSld.get("name", "") or ""
    kv: dict[str, str] = {}
    if cur.startswith("lucid:"):
        for part in cur[len("lucid:"):].split(";"):
            if "=" in part:
                k, v = part.split("=", 1)
                kv[k.strip()] = v.strip()
    kv["id"] = str(slide_id).strip()
    if page_num is not None:
        kv["page"] = str(int(page_num))
    if slide_type is not None:
        kv["type"] = str(slide_type)
    if rhythm_role is not None:
        kv["rhythm"] = str(rhythm_role)
    ordered_keys = ["id", "page", "type", "rhythm"] + [k for k in kv if k not in ("id", "page", "type", "rhythm")]
    cSld.set("name", "lucid:" + ";".join(f"{k}={kv[k]}" for k in ordered_keys if k in kv))
