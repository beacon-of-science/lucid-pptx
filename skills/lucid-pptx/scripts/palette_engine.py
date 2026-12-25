#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
palette_engine.py — 零写死动态语义色彩派生引擎（纯 Python 3.12 标准库）。

输入用户选定的任意主题色（或参考图主色 / 母版色 / 经明确授权的自动派生色）、
亮/纸/暗底模式与解耦后的风格基调，基于 WCAG 2.1 相对亮度与 HSL 保持色相校准算法，
动态派生全套语义色 Token（surface / on_surface / surface_inverse / on_surface_inverse /
accent / on_accent / accent_soft / on_accent_soft）与风格构图文法 Token。
"""

from __future__ import annotations

import argparse
import colorsys
import hashlib
import json
import pathlib
from typing import Any

VALID_COLOR_SOURCES = (
    "user_specified",
    "image_extracted",
    "template_inherited",
    "authorized_auto",
)

STYLE_TYPO_TOKENS: dict[str, dict[str, Any]] = {
    "editorial": {
        "style_label": "极简编辑风（非对称跨栏标题、杂志式图注与瑞士留白）",
        "title_pt": 25.0,
        "kicker_pt": 9.5,
        "body_pt": 13.0,
        "hero_pt": 76.0,
        "table_style": "swiss_clean",
        "margin_x_pt": 50.0,
        "card_border_pt": 0.0,
        "use_hairline": True,
        "header_grammar": "editorial_overline",
        "accent_bar": "top_short",
        "caption_style": "editorial_italic",
        "split_bias": "asymmetric_4_8",
    },
    "academic": {
        "style_label": "严谨学术答辩风（结构化标签、三线表与证据链条）",
        "title_pt": 21.5,
        "kicker_pt": 9.8,
        "body_pt": 12.6,
        "hero_pt": 60.0,
        "table_style": "academic_three_line",
        "margin_x_pt": 44.0,
        "card_border_pt": 0.6,
        "use_hairline": True,
        "header_grammar": "academic_structured",
        "accent_bar": "section_pill",
        "caption_style": "academic_figure",
        "split_bias": "evidence_7_5",
    },
    "consulting": {
        "style_label": "战略咨询风（结论锚柱、卡片分区与决策条）",
        "title_pt": 22.0,
        "kicker_pt": 9.5,
        "body_pt": 12.5,
        "hero_pt": 60.0,
        "table_style": "modern_zebra",
        "margin_x_pt": 42.0,
        "card_border_pt": 0.6,
        "use_hairline": False,
        "header_grammar": "consulting_pillar",
        "accent_bar": "left_vertical",
        "caption_style": "consulting_footnote",
        "split_bias": "matrix_6_6",
    },
    "keynote": {
        "style_label": "高冲击发布会风（极端尺度反差、单句叙事与大留白）",
        "title_pt": 30.0,
        "kicker_pt": 10.5,
        "body_pt": 14.5,
        "hero_pt": 92.0,
        "table_style": "swiss_clean",
        "margin_x_pt": 58.0,
        "card_border_pt": 0.0,
        "use_hairline": False,
        "header_grammar": "keynote_minimal",
        "accent_bar": "none",
        "caption_style": "keynote_whisper",
        "split_bias": "single_focal",
    },
    "custom": {
        "style_label": "自定义风格（按用户品牌规范或参考材料自由覆写）",
        "title_pt": 24.0,
        "kicker_pt": 9.8,
        "body_pt": 13.0,
        "hero_pt": 72.0,
        "table_style": "swiss_clean",
        "margin_x_pt": 48.0,
        "card_border_pt": 0.75,
        "use_hairline": True,
        "header_grammar": "custom_frame",
        "accent_bar": "top_short",
        "caption_style": "academic_figure",
        "split_bias": "freeform",
    },
}

ALLOWED_STYLE_OVERRIDE_KEYS = {
    "style_label", "title_pt", "kicker_pt", "body_pt", "hero_pt", "table_style",
    "margin_x_pt", "card_border_pt", "use_hairline", "header_grammar",
    "accent_bar", "caption_style", "split_bias",
}

# 领域色相池：仅在用户显式传入 --allow-auto-color 时按选题派生，绝不静默默认
_DOMAIN_HUE_CANDIDATES: list[tuple[tuple[str, ...], str, str, str]] = [
    (("脑", "神经", "eeg", "bci", "医学", "临床", "生物", "基因", "免疫"), "#1D4E5F", "light", "冷矿石蓝绿偏理性严谨，契合神经工程与实证医学语境"),
    (("金融", "投资", "审计", "成本", "经营", "战略", "财报", "咨询"), "#7A1F2B", "paper", "低饱和勃艮第酒红沉稳克制，适合财务与经营决策"),
    (("芯片", "架构", "系统", "算法", "工程", "硬件", "机器人", "航天", "通信"), "#26466D", "light", "深钢青色工业感明确，突出系统可靠度与层次"),
    (("能源", "生态", "气候", "农业", "材料", "地质", "环保", "碳"), "#2E5E3E", "paper", "松针深绿自然稳重，适配能源环境与可持续发展议题"),
    (("历史", "文学", "艺术", "设计", "人文", "哲学", "建筑", "文化"), "#6D3B2C", "paper", "赤陶棕褐带纸张温润感，适合人文评述与编辑排版"),
    (("物理", "数学", "量子", "光学", "天文", "理论"), "#3D315B", "dark", "深靛紫配暗底具备强空间纵深，适合基础理论与光学专题"),
]


def _normalize_hex(hex_str: str) -> str:
    h = hex_str.strip().lstrip("#").upper()
    if len(h) == 3:
        h = "".join(ch * 2 for ch in h)
    if len(h) != 6 or any(ch not in "0123456789ABCDEF" for ch in h):
        raise ValueError(f"Expected 6-digit hex color, got: {hex_str}")
    return f"#{h}"


def _hex_to_rgb01(hex_str: str) -> tuple[float, float, float]:
    h = _normalize_hex(hex_str).lstrip("#")
    return int(h[0:2], 16) / 255.0, int(h[2:4], 16) / 255.0, int(h[4:6], 16) / 255.0


def _rgb01_to_hex(r: float, g: float, b: float) -> str:
    return (
        f"#{int(round(max(0.0, min(1.0, r)) * 255)):02X}"
        f"{int(round(max(0.0, min(1.0, g)) * 255)):02X}"
        f"{int(round(max(0.0, min(1.0, b)) * 255)):02X}"
    )


def _hsl_to_hex(h: float, s: float, l: float) -> str:
    r, g, b = colorsys.hls_to_rgb(h % 1.0, max(0.0, min(1.0, l)), max(0.0, min(1.0, s)))
    return _rgb01_to_hex(r, g, b)


def _hex_to_hsl(hex_str: str) -> tuple[float, float, float]:
    r, g, b = _hex_to_rgb01(hex_str)
    h, l, s = colorsys.rgb_to_hls(r, g, b)
    return h, s, l


def rel_luminance(hex_str: str) -> float:
    def _lin(c: float) -> float:
        return c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4

    r, g, b = _hex_to_rgb01(hex_str)
    return 0.2126 * _lin(r) + 0.7152 * _lin(g) + 0.0722 * _lin(b)


def contrast_ratio(c1: str, c2: str) -> float:
    l1, l2 = rel_luminance(c1), rel_luminance(c2)
    hi, lo = (l1, l2) if l1 >= l2 else (l2, l1)
    return (hi + 0.05) / (lo + 0.05)


def is_neutral_gray(hex_str: str, max_sat: float = 0.12) -> bool:
    _, s, l = _hex_to_hsl(hex_str)
    return s < max_sat or l < 0.05 or l > 0.95


def _best_on_color(bg_hex: str, light_cand: str = "#FFFFFF", dark_cand: str = "#0F1115") -> str:
    return light_cand if contrast_ratio(light_cand, bg_hex) >= contrast_ratio(dark_cand, bg_hex) else dark_cand


def _calibrate_contrast(color_hex: str, bg_hex: str, min_ratio: float, prefer_darker: bool) -> str:
    """保持色相 H 与饱和度倾向，沿明度 L 单调调节直至满足 WCAG 对比度。"""
    norm = _normalize_hex(color_hex)
    if contrast_ratio(norm, bg_hex) >= min_ratio:
        return norm
    h, s, l = _hex_to_hsl(norm)
    step = -0.015 if prefer_darker else 0.015
    for _ in range(72):
        l = max(0.02, min(0.98, l + step))
        cand = _hsl_to_hex(h, s, l)
        if contrast_ratio(cand, bg_hex) >= min_ratio:
            return cand
        if l in (0.02, 0.98):
            break
    # 极端饱和度或双边无法达到时回退至最高对比度极值
    return _best_on_color(bg_hex, "#F8FAFC", "#0F1115")


def _calibrate_contrast_against_many(color_hex: str, bgs: list[str], min_ratio: float, prefer_darker: bool) -> str:
    cand = _normalize_hex(color_hex)
    for bg in bgs:
        cand = _calibrate_contrast(cand, bg, min_ratio, prefer_darker)
    return cand


def extract_primary_from_image(image_path: pathlib.Path, fallback: str | None = None) -> str | None:
    """从参考图提取主导高饱和度色相；无有效色相时诚实返回 fallback（默认 None，零写死）。"""
    from PIL import Image

    if not image_path.is_file():
        return _normalize_hex(fallback) if fallback else None
    img = Image.open(image_path).convert("RGB")
    img.thumbnail((96, 96))
    bins: dict[int, list[tuple[int, int, int, float]]] = {}
    for r, g, b in img.getdata():
        h, s, v = colorsys.rgb_to_hsv(r / 255.0, g / 255.0, b / 255.0)
        if s >= 0.30 and 0.16 <= v <= 0.92:
            bins.setdefault(int(h * 24) % 24, []).append((r, g, b, s * v))
    if not bins:
        return _normalize_hex(fallback) if fallback else None
    best = max(bins.values(), key=lambda items: sum(w for _, _, _, w in items))
    tw = sum(w for _, _, _, w in best)
    if tw < 1.2:
        return _normalize_hex(fallback) if fallback else None
    return (
        f"#{int(round(sum(r * w for r, _, _, w in best) / tw)):02X}"
        f"{int(round(sum(g * w for _, g, _, w in best) / tw)):02X}"
        f"{int(round(sum(b * w for _, _, b, w in best) / tw)):02X}"
    )


def derive_authorized_auto_primary(topic: str, style: str = "editorial") -> tuple[str, str]:
    """仅在用户明确授权 --allow-auto-color 时，按选题关键词或稳定哈希派生主题色。"""
    low = (topic or "").lower()
    for keywords, hex_col, _mode, rationale in _DOMAIN_HUE_CANDIDATES:
        if any(k in low for k in keywords):
            return hex_col, f"authorized_auto({style}): {rationale}"
    # 未命中特定行业词时，基于选题摘要均匀分散色相，避免单一固定默认蓝色
    digest = hashlib.sha256(f"{topic}|{style}".encode("utf-8")).digest()
    hue = (digest[0] / 255.0 + 0.07) % 1.0
    hex_col = _hsl_to_hex(hue, 0.46, 0.34)
    return hex_col, f"authorized_auto({style}): 基于选题摘要动态分散色相（H={int(round(hue * 360))}°）"


def suggest_color_directions(topic: str = "", style: str = "editorial") -> list[dict[str, str]]:
    """当未提供颜色进入 PENDING_COLOR_SELECTION 时，给出 4 个异色相方向供用户拍板。"""
    auto_hex, auto_note = derive_authorized_auto_primary(topic or "general", style)
    candidates = [
        {"label": "主题匹配推荐", "primary_hex": auto_hex, "recommended_mode": "light", "rationale": auto_note.split(": ", 1)[-1]},
        {"label": "勃艮第酒红（纸感）", "primary_hex": "#7A1F2B", "recommended_mode": "paper", "rationale": "克制沉稳，适合深度评审、财务账本与学术辨析"},
        {"label": "松针深绿（冷白）", "primary_hex": "#285943", "recommended_mode": "light", "rationale": "自然清晰，适合生物医疗、工程生态与长期规划"},
        {"label": "深靛岩蓝（暗底）", "primary_hex": "#6BA3D6", "recommended_mode": "dark", "rationale": "强明暗反差，适合发布会、光学/信号与暗房演示"},
    ]
    # 若主题匹配色与某预设色相过于接近，替换为赤陶棕褐保证 4 个明显异色相
    h0, _, _ = _hex_to_hsl(auto_hex)
    seen_hues = [h0]
    fallback_alts = [
        ("赤陶棕褐（纸感）", "#7C3A21", "paper", "人文纸感鲜明，适合历史研究、架构复盘与叙事汇报"),
        ("炭梅暗紫（冷白）", "#5B3459", "light", "独特冷暖平衡，适合交叉学科与前沿探索"),
    ]
    alt_idx = 0
    for i in range(1, len(candidates)):
        hi, _, _ = _hex_to_hsl(candidates[i]["primary_hex"])
        if any(min(abs(hi - hs), 1.0 - abs(hi - hs)) < 0.08 for hs in seen_hues) and alt_idx < len(fallback_alts):
            lbl, hx, md, rat = fallback_alts[alt_idx]
            candidates[i] = {"label": lbl, "primary_hex": hx, "recommended_mode": md, "rationale": rat}
            hi, _, _ = _hex_to_hsl(hx)
            alt_idx += 1
        seen_hues.append(hi)
    return candidates


def generate_theme_tokens(
    primary_hex: str,
    *,
    mode: str = "light",
    style: str = "editorial",
    secondary_hex: str | None = None,
    latin_font: str = "Calibri",
    ea_font: str = "Microsoft YaHei",
    color_source: str = "user_specified",
    color_rationale: str = "",
    style_overrides: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """零写死动态生成整套语义化、全组合 WCAG 合规的幻灯片色彩与风格 Token。"""
    if not primary_hex or not primary_hex.strip():
        raise ValueError("primary_hex is required; silent hardcoded color fallback is forbidden.")
    mode = mode.lower()
    if mode not in ("light", "paper", "dark"):
        raise ValueError(f"Unsupported mode: {mode} (choose light | paper | dark)")
    style = style.lower()
    if style not in STYLE_TYPO_TOKENS:
        raise ValueError(f"Unsupported style: {style} (choose {', '.join(STYLE_TYPO_TOKENS)})")
    if color_source not in VALID_COLOR_SOURCES:
        raise ValueError(f"Unsupported color_source: {color_source} (choose {', '.join(VALID_COLOR_SOURCES)})")

    p_clean = _normalize_hex(primary_hex)
    h, s, _ = _hex_to_hsl(p_clean)
    tint_s = min(0.18, max(0.04, s * 0.25))

    if mode == "dark":
        bg = _hsl_to_hex(h, tint_s, 0.055)
        surface = _hsl_to_hex(h, tint_s, 0.085)
        surface_alt = _hsl_to_hex(h, tint_s, 0.13)
        on_surface = _calibrate_contrast_against_many(_hsl_to_hex(h, 0.06, 0.95), [bg, surface], 7.0, prefer_darker=False)
        on_surface_alt = _calibrate_contrast(_hsl_to_hex(h, 0.06, 0.95), surface_alt, 7.0, prefer_darker=False)
        on_surface_muted = _calibrate_contrast_against_many(_hsl_to_hex(h, tint_s, 0.72), [bg, surface, surface_alt], 4.6, prefer_darker=False)
        border = _hsl_to_hex(h, tint_s, 0.30)
        hairline = _hsl_to_hex(h, tint_s, 0.20)
        accent = _calibrate_contrast_against_many(p_clean, [bg, surface], 4.6, prefer_darker=False)
        # 暗底模式下的反色高亮块必须是浅色实体，文字必须是深色！彻底消灭白底白字
        surface_inverse = _hsl_to_hex(h, min(0.10, tint_s * 0.8), 0.92)
        on_surface_inverse = _calibrate_contrast(_hsl_to_hex(h, tint_s, 0.08), surface_inverse, 7.2, prefer_darker=True)
        on_surface_inverse_muted = _calibrate_contrast(_hsl_to_hex(h, tint_s, 0.32), surface_inverse, 4.8, prefer_darker=True)
        on_surface_inverse_accent = _calibrate_contrast(p_clean, surface_inverse, 4.7, prefer_darker=True)
        accent_soft = _hsl_to_hex(h, min(0.32, max(0.14, s * 0.45)), 0.17)
        on_accent_soft = _calibrate_contrast(p_clean, accent_soft, 4.8, prefer_darker=False)
        muted_series = [
            _hsl_to_hex(h, tint_s * 0.8, 0.32),
            _hsl_to_hex(h, tint_s * 0.8, 0.48),
            _hsl_to_hex(h, tint_s * 0.8, 0.64),
        ]
        secondary = _calibrate_contrast(secondary_hex, bg, 4.5, prefer_darker=False) if secondary_hex else _hsl_to_hex(h, tint_s, 0.82)
    else:
        bg = "#FFFFFF" if mode == "light" else _hsl_to_hex(h, min(0.22, tint_s * 1.4), 0.972)
        surface = bg
        surface_alt = _hsl_to_hex(h, min(0.14, tint_s * 1.1), 0.942)
        on_surface = _calibrate_contrast_against_many(_hsl_to_hex(h, tint_s, 0.09), [bg, surface], 7.0, prefer_darker=True)
        on_surface_alt = _calibrate_contrast(_hsl_to_hex(h, tint_s, 0.09), surface_alt, 7.0, prefer_darker=True)
        on_surface_muted = _calibrate_contrast_against_many(_hsl_to_hex(h, tint_s, 0.40), [bg, surface, surface_alt], 4.6, prefer_darker=True)
        border = _hsl_to_hex(h, tint_s, 0.78)
        hairline = _hsl_to_hex(h, tint_s, 0.88)
        accent = _calibrate_contrast_against_many(p_clean, [bg, surface], 4.6, prefer_darker=True)
        # 亮/纸底模式下的反色高亮块为深炭底，文字为高对比浅色
        surface_inverse = _hsl_to_hex(h, min(0.18, tint_s * 1.1), 0.11)
        on_surface_inverse = _calibrate_contrast(_hsl_to_hex(h, 0.05, 0.96), surface_inverse, 7.2, prefer_darker=False)
        on_surface_inverse_muted = _calibrate_contrast(_hsl_to_hex(h, tint_s, 0.78), surface_inverse, 4.8, prefer_darker=False)
        on_surface_inverse_accent = _calibrate_contrast(p_clean, surface_inverse, 4.7, prefer_darker=False)
        accent_soft = _hsl_to_hex(h, min(0.32, max(0.12, s * 0.42)), 0.935)
        on_accent_soft = _calibrate_contrast(p_clean, accent_soft, 4.8, prefer_darker=True)
        muted_series = [
            _hsl_to_hex(h, tint_s * 0.7, 0.80),
            _hsl_to_hex(h, tint_s * 0.7, 0.62),
            _hsl_to_hex(h, tint_s * 0.7, 0.45),
        ]
        secondary = _calibrate_contrast(secondary_hex, bg, 4.5, prefer_darker=True) if secondary_hex else _hsl_to_hex(h, tint_s, 0.30)

    # 实体强调块（accent_fill）与前景字（on_accent）成对校准，确保 >= 4.5:1
    accent_fill = accent
    on_accent = _best_on_color(accent_fill, "#FFFFFF", "#0F1115")
    if contrast_ratio(on_accent, accent_fill) < 4.5:
        prefer_dark_fill = on_accent == "#FFFFFF"
        accent_fill = _calibrate_contrast(accent_fill, on_accent, 4.6, prefer_darker=prefer_dark_fill)
        on_accent = _best_on_color(accent_fill, "#FFFFFF", "#0F1115")

    series_palette = [muted_series[0], muted_series[1], accent, secondary, on_surface]

    audit_pairs = {
        "on_surface_vs_bg": round(contrast_ratio(on_surface, bg), 2),
        "on_surface_alt_vs_surface_alt": round(contrast_ratio(on_surface_alt, surface_alt), 2),
        "muted_vs_bg": round(contrast_ratio(on_surface_muted, bg), 2),
        "muted_vs_surface_alt": round(contrast_ratio(on_surface_muted, surface_alt), 2),
        "accent_vs_bg": round(contrast_ratio(accent, bg), 2),
        "on_surface_inverse_vs_surface_inverse": round(contrast_ratio(on_surface_inverse, surface_inverse), 2),
        "on_surface_inverse_muted_vs_surface_inverse": round(contrast_ratio(on_surface_inverse_muted, surface_inverse), 2),
        "on_surface_inverse_accent_vs_surface_inverse": round(contrast_ratio(on_surface_inverse_accent, surface_inverse), 2),
        "on_accent_vs_accent_fill": round(contrast_ratio(on_accent, accent_fill), 2),
        "on_accent_soft_vs_accent_soft": round(contrast_ratio(on_accent_soft, accent_soft), 2),
    }
    all_aa_pass = (
        audit_pairs["on_surface_vs_bg"] >= 7.0
        and audit_pairs["on_surface_alt_vs_surface_alt"] >= 7.0
        and audit_pairs["muted_vs_bg"] >= 4.5
        and audit_pairs["muted_vs_surface_alt"] >= 4.5
        and audit_pairs["accent_vs_bg"] >= 4.5
        and audit_pairs["on_surface_inverse_vs_surface_inverse"] >= 7.0
        and audit_pairs["on_surface_inverse_muted_vs_surface_inverse"] >= 4.5
        and audit_pairs["on_surface_inverse_accent_vs_surface_inverse"] >= 4.5
        and audit_pairs["on_accent_vs_accent_fill"] >= 4.5
        and audit_pairs["on_accent_soft_vs_accent_soft"] >= 4.5
    )
    audit_pairs["all_aa_pass"] = all_aa_pass
    # 兼容旧字段名
    audit_pairs["ink_vs_bg"] = audit_pairs["on_surface_vs_bg"]

    typo_tokens = dict(STYLE_TYPO_TOKENS[style])
    if style_overrides:
        for k, v in style_overrides.items():
            if k in ALLOWED_STYLE_OVERRIDE_KEYS:
                typo_tokens[k] = v

    return {
        "schema": "lucid-pptx.theme.v3.5",
        "mode": mode,
        "style": style,
        "color_source": color_source,
        "color_rationale": color_rationale,
        "raw_primary": p_clean,
        "bg": bg,
        "surface": surface,
        "on_surface": on_surface,
        "on_surface_muted": on_surface_muted,
        "surface_alt": surface_alt,
        "on_surface_alt": on_surface_alt,
        "surface_inverse": surface_inverse,
        "on_surface_inverse": on_surface_inverse,
        "on_surface_inverse_muted": on_surface_inverse_muted,
        "on_surface_inverse_accent": on_surface_inverse_accent,
        "accent": accent,
        "accent_fill": accent_fill,
        "on_accent": on_accent,
        "accent_soft": accent_soft,
        "on_accent_soft": on_accent_soft,
        "border": border,
        "hairline": hairline,
        "secondary": secondary,
        # 兼容别名
        "ink": on_surface,
        "muted": on_surface_muted,
        "primary": on_surface,
        "muted_series": muted_series,
        "series_palette": series_palette,
        "fonts": {"latin": latin_font, "ea": ea_font},
        "typography": typo_tokens,
        "contrast_audit": audit_pairs,
    }


def _audit_theme_dict(tok: dict[str, Any]) -> dict[str, Any]:
    bg = tok["bg"]
    surf_alt = tok.get("surface_alt", bg)
    on_surf = tok.get("on_surface", tok.get("ink", "#111111"))
    muted = tok.get("on_surface_muted", tok.get("muted", "#555555"))
    accent = tok["accent"]
    audit: dict[str, Any] = {
        "on_surface_vs_bg": round(contrast_ratio(on_surf, bg), 2),
        "muted_vs_bg": round(contrast_ratio(muted, bg), 2),
        "muted_vs_surface_alt": round(contrast_ratio(muted, surf_alt), 2),
        "accent_vs_bg": round(contrast_ratio(accent, bg), 2),
    }
    passed = (
        audit["on_surface_vs_bg"] >= 7.0
        and audit["muted_vs_bg"] >= 4.5
        and audit["accent_vs_bg"] >= 4.5
    )
    if "surface_inverse" in tok and "on_surface_inverse" in tok:
        inv_bg = tok["surface_inverse"]
        audit["on_surface_inverse_vs_surface_inverse"] = round(contrast_ratio(tok["on_surface_inverse"], inv_bg), 2)
        passed = passed and audit["on_surface_inverse_vs_surface_inverse"] >= 7.0
        if "on_surface_inverse_muted" in tok:
            audit["on_surface_inverse_muted_vs_surface_inverse"] = round(contrast_ratio(tok["on_surface_inverse_muted"], inv_bg), 2)
            passed = passed and audit["on_surface_inverse_muted_vs_surface_inverse"] >= 4.5
    if "accent_fill" in tok and "on_accent" in tok:
        audit["on_accent_vs_accent_fill"] = round(contrast_ratio(tok["on_accent"], tok["accent_fill"]), 2)
        passed = passed and audit["on_accent_vs_accent_fill"] >= 4.5
    if "accent_soft" in tok and "on_accent_soft" in tok:
        audit["on_accent_soft_vs_accent_soft"] = round(contrast_ratio(tok["on_accent_soft"], tok["accent_soft"]), 2)
        passed = passed and audit["on_accent_soft_vs_accent_soft"] >= 4.5
    audit["all_aa_pass"] = passed
    return audit


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Dynamic WCAG-calibrated semantic palette engine for lucid-pptx.")
    sub = parser.add_subparsers(dest="cmd", required=True)

    p_b = sub.add_parser("build", help="Generate theme.json from explicit primary hex, image, or authorized auto-seed.")
    p_b.add_argument("--primary", default="", help="User-chosen primary hex color, e.g. #7A1F2B")
    p_b.add_argument("--from-image", default="", help="Optional reference image path to extract signal color")
    p_b.add_argument("--secondary", default="", help="Optional secondary hex color")
    p_b.add_argument("--mode", default="light", choices=("light", "paper", "dark"))
    p_b.add_argument("--style", default="editorial", choices=tuple(STYLE_TYPO_TOKENS.keys()))
    p_b.add_argument("--style-overrides", default="", help="Optional JSON string or file path overriding typography/header_grammar")
    p_b.add_argument("--allow-auto-color", action="store_true", help="Explicitly authorize deterministic topic-based color derivation")
    p_b.add_argument("--auto-topic", default="", help="Topic text used with --allow-auto-color")
    p_b.add_argument("--latin-font", default="Calibri")
    p_b.add_argument("--ea-font", default="Microsoft YaHei")
    p_b.add_argument("--out", default="", help="Output theme.json path")

    p_s = sub.add_parser("suggest", help="Suggest 4 distinct color directions for a topic without locking a theme.")
    p_s.add_argument("--topic", default="")
    p_s.add_argument("--style", default="editorial", choices=tuple(STYLE_TYPO_TOKENS.keys()))

    p_c = sub.add_parser("check", help="Audit WCAG contrast ratios of all semantic tokens in theme.json.")
    p_c.add_argument("theme_json")

    args = parser.parse_args(argv)
    if args.cmd == "suggest":
        print(json.dumps({"status": "PENDING_COLOR_SELECTION", "suggestions": suggest_color_directions(args.topic, args.style)}, ensure_ascii=False, indent=2))
        return 0

    if args.cmd == "build":
        prim = args.primary.strip()
        color_source = "user_specified"
        color_rationale = ""
        if args.from_image:
            extracted = extract_primary_from_image(pathlib.Path(args.from_image), fallback=None)
            if extracted:
                prim = extracted
                color_source = "image_extracted"
                color_rationale = f"从参考图 {pathlib.Path(args.from_image).name} 提取高饱和主导色相"
            elif not prim:
                print(json.dumps({
                    "status": "PENDING_COLOR_SELECTION",
                    "reason": "参考图未检测到足够饱和的主导色，且未提供 --primary 或 --allow-auto-color。",
                    "suggested_directions": suggest_color_directions(args.auto_topic, args.style),
                }, ensure_ascii=False, indent=2))
                return 2
        if not prim:
            if args.allow_auto_color:
                prim, color_rationale = derive_authorized_auto_primary(args.auto_topic, args.style)
                color_source = "authorized_auto"
            else:
                print(json.dumps({
                    "status": "PENDING_COLOR_SELECTION",
                    "reason": "未指定主题色（零默认蓝色回退）。请传入 --primary / --from-image 或显式授权 --allow-auto-color。",
                    "suggested_directions": suggest_color_directions(args.auto_topic, args.style),
                }, ensure_ascii=False, indent=2))
                return 2

        overrides = None
        if args.style_overrides:
            sp = pathlib.Path(args.style_overrides)
            overrides = json.loads(sp.read_text(encoding="utf-8") if sp.is_file() else args.style_overrides)
        tok = generate_theme_tokens(
            prim,
            mode=args.mode,
            style=args.style,
            secondary_hex=(args.secondary.strip() or None),
            latin_font=args.latin_font,
            ea_font=args.ea_font,
            color_source=color_source,
            color_rationale=color_rationale,
            style_overrides=overrides,
        )
        rendered = json.dumps(tok, ensure_ascii=False, indent=2)
        if args.out:
            op = pathlib.Path(args.out)
            op.parent.mkdir(parents=True, exist_ok=True)
            op.write_text(rendered, encoding="utf-8")
            print(f"THEME_SAVED: {op.resolve()} | source={color_source} | aa_pass={tok['contrast_audit']['all_aa_pass']} | accent={tok['accent']}")
        else:
            print(rendered)
        return 0 if tok["contrast_audit"]["all_aa_pass"] else 1

    tok = json.loads(pathlib.Path(args.theme_json).read_text(encoding="utf-8"))
    audit = _audit_theme_dict(tok)
    print(json.dumps(audit, ensure_ascii=False, indent=2))
    return 0 if audit["all_aa_pass"] else 1


if __name__ == "__main__":
    raise SystemExit(main())
