#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
layout_gate.py — lucid-pptx v3.3 纯标准库零依赖 OOXML 结构 / 组件对比度 / 视觉节奏 / 学术证据门禁。

核心升级：
  1. 显式页面类型（cover | section | content | evidence | closing）与真实逻辑页码：
     彻底废除 `or s_num == 1` 与 `hero_` 前缀整页豁免漏洞，单页检查与全册组装检查结果严格一致！
  2. 组件级真实 WCAG 2.1 对比度硬审计（LOW_TEXT_CONTRAST）：
     沿 Z 序解析形状填充、表格单元格填充、图表背景与对应文字 run 色值，
     常规文字 < 4.5:1 或大号文字 < 3.0:1 直接触发 hard_error！
  3. 制作痕迹探针（META_AUTHORING_HINT_ON_SLIDE）：
     检测“右键图表”“编辑数据”“原生可编辑”“TODO:”等演示说明残留在投屏面上的问题。
  4. 整册视觉节奏建议（RHYTHM_* advisories）：
     检查连续同构图、发丝线滥用、巨数滥用、缺少视觉停顿与信息密度扁平化。
  5. 可选学术证据完整性建议（--academic-check）：
     检查样本量/数据性质披露、统计口径/误差带说明与文献来源引用。
"""

from __future__ import annotations

import argparse
import json
import math
import pathlib
import re
import struct
import sys
import unicodedata
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import asdict, dataclass
from typing import Any

_SCRIPT_DIR = pathlib.Path(__file__).resolve().parent
if str(_SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(_SCRIPT_DIR))

from evidence_engine import EMBED_DATA_RE, audit_pptx_evidence  # noqa: E402

EMU_PER_PT = 12700.0
NS = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
}
VALID_SLIDE_TYPES = ("cover", "section", "content", "evidence", "closing")

NO_LINE_START = set("，。、；：？！’”）】》」』〉—…·.,;:?!)]}")
NO_LINE_END = set("‘“（【《「『〈([{")
NON_ASSERTION_TITLES = {
    "overview", "results", "summary", "conclusion", "background", "methods",
    "实验结果", "概述", "背景", "方法", "结论", "总结", "目录",
}
CH_PRED_RE = re.compile(
    r"(提升|降低|减少|增加|消除|突破|达到|优于|超过|低于|高于|导致|揭示|表明|实现|收敛|避免|锁定|取代|保持|完成|通过|拦截|覆盖|保留|兼容|补齐|消灭|拉满|压到|压低|省下|稳定|呈现|拉回|跌落|缓解|抑制|上升|下降|改善|是|能|可|不|比|较|达|降|升|稳|快|清)"
)
EN_VERB_RE = re.compile(
    r"\b(is|are|was|were|be|has|have|had|can|will|should|raises?|cuts?|reduces?|improves?|eliminates?|beats?|outperforms?|achieves?|prevents?|preserves?|blocks?|causes?|shows?|proves?|remains?|fails?|drops?|grows?|stabilizes?)\b",
    re.I,
)
COLON_LEAD_RE = re.compile(r"^[\s▪•—\-·]*[^\n：:]{2,10}[：:]")
META_HINT_RE = re.compile(
    r"(右键图表|编辑数据|原生可编辑|点击任意单元格|100%\s*原生矢量|占位符示意|lorem ipsum|\btodo\s*:|\bfixme\s*:|模板占位)",
    re.I,
)
CSLD_META_RE = re.compile(r"lucid:page=(\d+);type=([a-z]+);rhythm=([a-z0-9_\-]*)")

SAMPLE_OR_DATA_RE = re.compile(
    r"(\bn\s*=\s*\d+|\bN\s*=\s*\d+|被试|样本|trials?|subjects?|模拟|仿真|示意|simulated|synthetic|schematic|实测|empirical)",
    re.I,
)
STAT_SCOPE_RE = re.compile(
    r"(95%\s*CI|\bCI\b|\bSEM\b|\bSD\b|\bIQR\b|p\s*[<≤=]\s*0?\.\d+|d\s*=\s*\d|Wilcoxon|ANOVA|t-test|Mann-Whitney|口径|均值|中位数|误差带|±|Bonferroni|FDR|Macro-F1)",
    re.I,
)
QUANT_TRIGGER_RE = re.compile(r"(P99|%|±|\bvs\b|对比|消融|显著|准确率|AUC|F1|延迟|误差)", re.I)
PROVENANCE_RE = re.compile(r"(doi\s*[:/]|10\.\d{4,}/|et al\.|来源|参考文献|references|数据集|IEEE|Nature|Science|NeurIPS|arXiv|20\d{2})", re.I)
ALLOWED_CAPS_ACRONYMS = {
    "EEG", "BCI", "ERP", "ERSP", "ERD", "ERS", "LOSO", "CSP", "LDA", "SPD", "LW", "QPS",
    "CPU", "GPU", "RAM", "API", "SDK", "CLI", "SQL", "HTTP", "JSON", "YAML", "XML", "OOXML",
    "PDF", "PNG", "DPI", "WCAG", "RGB", "HSL", "CJK", "DOI", "IEEE", "ACM", "BIDS", "MNE",
    "RBF", "TPS", "FDR", "ANOVA", "IQR", "SEM", "AUC", "ROC", "MACRO", "MICRO", "PASS",
    "FAIL", "FAULT", "IMPACT", "P300", "N170", "N200", "P99", "UUID", "UTF", "HTML", "CSS",
    "COMPETITION", "METHOD", "FEATURE", "ACTION", "DECISION",
}
DECORATIVE_CAPS_RE = re.compile(r"\b[A-Z]{4,}\b")

CLASS_BOUNDS = {
    "ZERO": (0.00, 0.00), "SPACE": (0.21, 0.34), "NARROW": (0.22, 0.44),
    "STD": (0.43, 0.69), "WIDE": (0.68, 1.02), "DIGIT": (0.48, 0.63),
    "CJK": (0.95, 1.06), "OTHER": (0.50, 1.08),
}
NARROW_CHARS = set("ijltfrI.,:;!|'`")
WIDE_CHARS = set("mwMWQGO@#%&")


def _rel_luminance(hex_str: str) -> float:
    h = hex_str.lstrip("#")
    if len(h) != 6:
        return 1.0

    def _lin(c: float) -> float:
        return c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4

    r, g, b = int(h[0:2], 16) / 255.0, int(h[2:4], 16) / 255.0, int(h[4:6], 16) / 255.0
    return 0.2126 * _lin(r) + 0.7152 * _lin(g) + 0.0722 * _lin(b)


def _contrast_ratio(c1: str, c2: str) -> float:
    l1, l2 = _rel_luminance(c1), _rel_luminance(c2)
    hi, lo = (l1, l2) if l1 >= l2 else (l2, l1)
    return (hi + 0.05) / (lo + 0.05)


def _char_class(ch: str) -> str:
    if unicodedata.category(ch) in ("Mn", "Me", "Cf") or ch == "\r":
        return "ZERO"
    if ch in (" ", "\u00a0", "\t"):
        return "SPACE"
    if unicodedata.east_asian_width(ch) in ("W", "F"):
        return "CJK"
    if ch.isdigit():
        return "DIGIT"
    if ch in NARROW_CHARS:
        return "NARROW"
    if ch in WIDE_CHARS:
        return "WIDE"
    return "STD" if ord(ch) < 128 else "OTHER"


def _run_width_bounds(text: str, font_pt: float, bold: bool = False) -> tuple[float, float]:
    lo = hi = 0.0
    prev_cjk = None
    m_trans = 0
    for ch in text:
        cls = _char_class(ch)
        a_lo, a_hi = CLASS_BOUNDS[cls]
        mult = 4.0 if ch == "\t" else 1.0
        lo += a_lo * mult
        hi += a_hi * (1.07 if bold else 1.0) * mult
        if cls not in ("SPACE", "ZERO"):
            is_cjk = cls == "CJK"
            if prev_cjk is not None and is_cjk != prev_cjk:
                m_trans += 1
            prev_cjk = is_cjk
    return font_pt * max(0.0, lo), font_pt * (hi + 0.14 * m_trans) + 0.12 * font_pt


def _tokenize_kinsoku(para: str) -> list[tuple[str, bool]]:
    raw: list[tuple[str, bool]] = []
    i, n = 0, len(para)
    while i < n:
        ch = para[i]
        if ch in (" ", "\t", "\u00a0"):
            j = i
            while j < n and para[j] in (" ", "\t", "\u00a0"):
                j += 1
            raw.append((para[i:j], True)); i = j
        elif unicodedata.east_asian_width(ch) in ("W", "F"):
            raw.append((ch, False)); i += 1
        else:
            j = i
            while j < n and para[j] not in (" ", "\t", "\u00a0") and unicodedata.east_asian_width(para[j]) not in ("W", "F"):
                j += 1
            raw.append((para[i:j], False)); i = j
    merged: list[tuple[str, bool]] = []
    for tok, is_sp in raw:
        if not is_sp and merged and not merged[-1][1]:
            if tok[0] in NO_LINE_START or merged[-1][0][-1] in NO_LINE_END:
                merged[-1] = (merged[-1][0] + tok, False); continue
        merged.append((tok, is_sp))
    return merged


def estimate_wrapped_height(
    paragraphs: list[str], avail_w_pt: float, font_pt: float, *,
    bold: bool = False, line_spacing: float = 1.25, pad_t_pt: float = 2.0, pad_b_pt: float = 2.0,
) -> dict[str, Any]:
    if avail_w_pt <= 1.0:
        return {"lines_lo": 999, "lines_hi": 999, "h_lo": 9999.0, "h_hi": 9999.0, "overflow_tokens": ["<zero_width>"]}

    def _wrap(bound: str) -> tuple[int, list[str]]:
        total, ov = 0, []
        for p in paragraphs:
            if not p.strip():
                total += 1; continue
            cur = pending = 0.0; has = False; lines = 1
            for tok, is_sp in _tokenize_kinsoku(p):
                lo, hi = _run_width_bounds(tok, font_pt, bold=bold)
                tw = hi if bound == "hi" else lo
                if is_sp:
                    if has: pending = tw
                    continue
                if not has:
                    if tw > avail_w_pt:
                        if bound == "hi" and len(tok) > 8 and all(ord(c) < 128 for c in tok):
                            ov.append(tok[:36])
                        extra = max(0, math.ceil(tw / avail_w_pt) - 1)
                        lines += extra; cur = tw - extra * avail_w_pt
                    else:
                        cur = tw
                    has = True; pending = 0.0
                elif cur + pending + tw <= avail_w_pt:
                    cur += pending + tw; pending = 0.0
                else:
                    lines += 1; pending = 0.0
                    if tw > avail_w_pt:
                        if bound == "hi" and len(tok) > 8 and all(ord(c) < 128 for c in tok):
                            ov.append(tok[:36])
                        extra = max(0, math.ceil(tw / avail_w_pt) - 1)
                        lines += extra; cur = tw - extra * avail_w_pt
                    else:
                        cur = tw
            total += lines
        return total, ov

    l_lo, _ = _wrap("lo")
    l_hi, ov_tokens = _wrap("hi")
    h_lo = pad_t_pt + pad_b_pt + l_lo * (font_pt * min(line_spacing, 1.15))
    h_hi = pad_t_pt + pad_b_pt + l_hi * (font_pt * max(line_spacing, 1.32)) + 0.16 * font_pt
    return {"lines_lo": l_lo, "lines_hi": l_hi, "h_lo": h_lo, "h_hi": h_hi, "overflow_tokens": ov_tokens}


def count_eq_words(text: str) -> float:
    cjk = sum(1 for ch in text if unicodedata.east_asian_width(ch) in ("W", "F"))
    latin_words = len(re.findall(r"[A-Za-z0-9]+(?:[._-][A-Za-z0-9]+)*", text))
    return cjk / 1.8 + latin_words


def _png_jpeg_dims(data: bytes) -> tuple[int, int] | None:
    if data[:8] == b"\x89PNG\r\n\x1a\n" and len(data) >= 24:
        return tuple(int(v) for v in struct.unpack(">II", data[16:24]))  # type: ignore[return-value]
    if data[:2] == b"\xff\xd8":
        i = 2
        while i + 9 < len(data):
            if data[i] != 0xFF: i += 1; continue
            m = data[i + 1]
            if m in (0xC0, 0xC1, 0xC2):
                h, w = struct.unpack(">HH", data[i + 5:i + 9])
                return int(w), int(h)
            i += 2 if m in (0xD8, 0xD9) else 2 + struct.unpack(">H", data[i + 2:i + 4])[0]
    return None


@dataclass
class Issue:
    slide_number: int
    shape_name: str
    code: str
    severity: str  # "hard_error" | "advisory"
    actual: Any
    limit: Any
    atomic_fix: str
    message: str


def _parse_xfrm(el: ET.Element | None) -> tuple[float, float, float, float] | None:
    if el is None: return None
    off, ext = el.find("a:off", NS), el.find("a:ext", NS)
    if off is None or ext is None: return None
    return (
        float(off.get("x", "0")) / EMU_PER_PT,
        float(off.get("y", "0")) / EMU_PER_PT,
        float(ext.get("cx", "0")) / EMU_PER_PT,
        float(ext.get("cy", "0")) / EMU_PER_PT,
    )


def _box_intersection(b1: tuple[float, float, float, float], b2: tuple[float, float, float, float]) -> float:
    return max(0.0, min(b1[0] + b1[2], b2[0] + b2[2]) - max(b1[0], b2[0])) * max(0.0, min(b1[1] + b1[3], b2[1] + b2[3]) - max(b1[1], b2[1]))


def _contains(outer: tuple[float, float, float, float], inner: tuple[float, float, float, float], tol: float = 3.0) -> bool:
    return (
        inner[0] >= outer[0] - tol
        and inner[1] >= outer[1] - tol
        and inner[0] + inner[2] <= outer[0] + outer[2] + tol
        and inner[1] + inner[3] <= outer[1] + outer[3] + tol
    )


def _load_theme_scheme_map(zf: zipfile.ZipFile) -> dict[str, str]:
    scheme: dict[str, str] = {}
    theme_files = sorted(n for n in zf.namelist() if n.startswith("ppt/theme/theme") and n.endswith(".xml"))
    if not theme_files:
        return scheme
    root = ET.fromstring(zf.read(theme_files[0]))
    clr = root.find(".//a:clrScheme", NS)
    if clr is None:
        return scheme
    for ch in clr:
        tag = ch.tag.split("}")[-1]
        srgb = ch.find("a:srgbClr", NS)
        sys_c = ch.find("a:sysClr", NS)
        if srgb is not None and srgb.get("val"):
            scheme[tag] = "#" + srgb.get("val").upper()
        elif sys_c is not None and sys_c.get("lastClr"):
            scheme[tag] = "#" + sys_c.get("lastClr").upper()
    # 常见别名映射
    if "dk1" in scheme: scheme.setdefault("tx1", scheme["dk1"])
    if "lt1" in scheme: scheme.setdefault("bg1", scheme["lt1"])
    if "dk2" in scheme: scheme.setdefault("tx2", scheme["dk2"])
    if "lt2" in scheme: scheme.setdefault("bg2", scheme["lt2"])
    return scheme


def _extract_solid_fill_hex(parent: ET.Element | None, scheme_map: dict[str, str]) -> str | None:
    if parent is None:
        return None
    if parent.find("a:noFill", NS) is not None:
        return None
    sf = parent.find("a:solidFill", NS)
    if sf is None:
        return None
    srgb = sf.find("a:srgbClr", NS)
    if srgb is not None and srgb.get("val"):
        # 若有明显透明度则无法简单当作不透明纯色
        alpha_el = srgb.find("a:alpha", NS)
        if alpha_el is not None:
            try:
                if int(alpha_el.get("val", "100000")) < 85000:
                    return None
            except ValueError:
                pass
        return "#" + srgb.get("val").upper()
    sch = sf.find("a:schemeClr", NS)
    if sch is not None and sch.get("val") in scheme_map:
        return scheme_map[sch.get("val")]
    return None


def _resolve_underlying_bg(
    box: tuple[float, float, float, float],
    bg_stack: list[tuple[tuple[float, float, float, float], str]],
    slide_bg_hex: str,
) -> str:
    """从 Z 序顶部向下查找覆盖当前文字块中心或面积 >= 65% 的实色背景。"""
    cx, cy = box[0] + box[2] / 2.0, box[1] + box[3] / 2.0
    area = max(1.0, box[2] * box[3])
    for b_box, b_hex in reversed(bg_stack):
        in_center = (b_box[0] - 1.0 <= cx <= b_box[0] + b_box[2] + 1.0) and (b_box[1] - 1.0 <= cy <= b_box[1] + b_box[3] + 1.0)
        if in_center or (_box_intersection(box, b_box) / area >= 0.65):
            return b_hex
    return slide_bg_hex


def _extract_paragraphs(txbody: ET.Element | None, scheme_map: dict[str, str]) -> tuple[list[str], list[float], bool, float, float, float, float, float, list[dict[str, Any]]]:
    if txbody is None:
        return [], [], False, 4.0, 4.0, 2.0, 2.0, 1.25, []
    bpr = txbody.find("a:bodyPr", NS)
    pad_l = float(bpr.get("lIns", "91440")) / EMU_PER_PT if bpr is not None else 7.2
    pad_r = float(bpr.get("rIns", "91440")) / EMU_PER_PT if bpr is not None else 7.2
    pad_t = float(bpr.get("tIns", "45720")) / EMU_PER_PT if bpr is not None else 3.6
    pad_b = float(bpr.get("bIns", "45720")) / EMU_PER_PT if bpr is not None else 3.6
    paras, fonts, any_bold, spacings, runs_info = [], [], False, [], []
    for p in txbody.findall("a:p", NS):
        paras.append("".join(t.text or "" for t in p.findall(".//a:t", NS)))
        ppr = p.find("a:pPr", NS)
        def_rpr = ppr.find("a:defRPr", NS) if ppr is not None else None
        if ppr is not None:
            ln_spc = ppr.find("a:lnSpc/a:spcPct", NS)
            if ln_spc is not None and ln_spc.get("val"):
                spacings.append(float(ln_spc.get("val")) / 100000.0)
        for r in p.findall("a:r", NS):
            t_el = r.find("a:t", NS)
            r_text = (t_el.text or "") if t_el is not None else ""
            rpr = r.find("a:rPr", NS)
            sz = None
            is_b = False
            fg_hex = None
            if rpr is not None:
                if rpr.get("sz"):
                    sz = float(rpr.get("sz")) / 100.0
                    fonts.append(sz)
                is_b = rpr.get("b") == "1"
                if is_b:
                    any_bold = True
                fg_hex = _extract_solid_fill_hex(rpr, scheme_map)
            if fg_hex is None and def_rpr is not None:
                fg_hex = _extract_solid_fill_hex(def_rpr, scheme_map)
            if sz is None and def_rpr is not None and def_rpr.get("sz"):
                sz = float(def_rpr.get("sz")) / 100.0
            if r_text.strip():
                runs_info.append({"text": r_text.strip(), "sz": sz or 12.0, "bold": is_b, "fg": fg_hex})
    return paras, fonts, any_bold, pad_l, pad_r, pad_t, pad_b, (sum(spacings) / len(spacings) if spacings else 1.25), runs_info


def _is_assertion_sentence(title: str) -> bool:
    t = title.strip()
    if not t or t.lower() in NON_ASSERTION_TITLES:
        return False
    cjk = sum(1 for ch in t if unicodedata.east_asian_width(ch) in ("W", "F"))
    if cjk >= 4:
        return sum(1 for ch in t if ch.isalnum() or unicodedata.east_asian_width(ch) in ("W", "F")) >= 7 and bool(CH_PRED_RE.search(t))
    return len(t.split()) >= 4 and bool(EN_VERB_RE.search(t))


def _load_slide_rels(zf: zipfile.ZipFile, slide_path: str) -> dict[str, str]:
    p = pathlib.PurePosixPath(slide_path)
    rels_path = str(p.parent / "_rels" / (p.name + ".rels"))
    if rels_path not in zf.namelist():
        return {}
    return {
        rel.get("Id"): str((p.parent / rel.get("Target")).as_posix())
        for rel in ET.fromstring(zf.read(rels_path))
        if rel.get("Id") and rel.get("Target")
    }


def _norm_zip_path(raw: str) -> str:
    parts: list[str] = []
    for seg in raw.split("/"):
        if seg in ("", "."): continue
        if seg == "..":
            if parts: parts.pop()
        else:
            parts.append(seg)
    return "/".join(parts)


def _check_run_contrast(
    issues: list[Issue],
    logical_page: int,
    shape_name: str,
    runs: list[dict[str, Any]],
    bg_hex: str,
    *,
    is_table: bool = False,
) -> None:
    if not bg_hex:
        return
    # 相同前景色每形状只报一次最差条，避免刷屏
    reported_fgs: set[str] = set()
    for ri in runs:
        fg = ri.get("fg")
        if not fg or fg in reported_fgs:
            continue
        sz = float(ri.get("sz", 12.0))
        is_large = sz >= 18.0 or (sz >= 14.0 and bool(ri.get("bold")))
        min_req = 3.0 if is_large else 4.5
        cr = _contrast_ratio(fg, bg_hex)
        if cr < min_req:
            reported_fgs.add(fg)
            kind = "Table cell" if is_table else "Text"
            issues.append(Issue(
                logical_page, shape_name, "LOW_TEXT_CONTRAST", "hard_error",
                round(cr, 2), min_req, "USE_SEMANTIC_ON_SURFACE_TOKEN",
                f"{kind} '{shape_name}' ({ri['text'][:18]}) fg={fg} on bg={bg_hex} contrast {cr:.2f}:1 < {min_req:.1f}:1.",
            ))


def _audit_chart_contrast(
    zf: zipfile.ZipFile,
    chart_zip_path: str,
    logical_page: int,
    shape_name: str,
    underlying_bg: str,
    scheme_map: dict[str, str],
    issues: list[Issue],
) -> None:
    if chart_zip_path not in zf.namelist():
        return
    root = ET.fromstring(zf.read(chart_zip_path))
    c_sp = root.find("c:spPr", NS)
    chart_bg = _extract_solid_fill_hex(c_sp, scheme_map) or underlying_bg
    checks = [
        ("legend", root.find(".//c:legend/c:txPr//a:defRPr", NS)),
        ("catAx", root.find(".//c:catAx/c:txPr//a:defRPr", NS)),
        ("valAx", root.find(".//c:valAx/c:txPr//a:defRPr", NS)),
        ("dataLabels", root.find(".//c:dLbls/c:txPr//a:defRPr", NS)),
    ]
    for label, def_rpr in checks:
        if def_rpr is None:
            continue
        fg = _extract_solid_fill_hex(def_rpr, scheme_map)
        if not fg:
            continue
        cr = _contrast_ratio(fg, chart_bg)
        if cr < 3.0:
            issues.append(Issue(
                logical_page, f"{shape_name}:{label}", "LOW_TEXT_CONTRAST", "hard_error",
                round(cr, 2), 3.0, "FIX_CHART_LABEL_COLOR",
                f"Chart '{shape_name}' {label} fg={fg} on bg={chart_bg} contrast {cr:.2f}:1 < 3.0:1.",
            ))
        elif cr < 4.5:
            issues.append(Issue(
                logical_page, f"{shape_name}:{label}", "CHART_CONTRAST_ADVISORY", "advisory",
                round(cr, 2), 4.5, "BOOST_CHART_LABEL_CONTRAST",
                f"Chart '{shape_name}' {label} fg={fg} on bg={chart_bg} contrast {cr:.2f}:1 (< 4.5:1 recommended).",
            ))


def audit_pptx(
    pptx_path: pathlib.Path,
    *,
    strict_anti_slop: bool = True,
    slide_type_override: str = "",
    logical_page_override: int = 0,
    rhythm_role_override: str = "",
    manifest_data: dict[str, Any] | None = None,
    theme_data: dict[str, Any] | None = None,
    facts_data: dict[str, Any] | None = None,
    academic_check: bool = False,
    only_page: int = 0,
) -> dict[str, Any]:
    issues: list[Issue] = []
    slides_summary: list[dict[str, Any]] = []
    any_provenance_cited = False

    with zipfile.ZipFile(pptx_path, "r") as zf:
        scheme_map = _load_theme_scheme_map(zf)
        pres_root = ET.fromstring(zf.read("ppt/presentation.xml"))
        sld_sz = pres_root.find("p:sldSz", NS)
        slide_w = float(sld_sz.get("cx", "12192000")) / EMU_PER_PT if sld_sz is not None else 960.0
        slide_h = float(sld_sz.get("cy", "6858000")) / EMU_PER_PT if sld_sz is not None else 540.0
        slide_files = sorted(
            [n for n in zf.namelist() if re.match(r"^ppt/slides/slide\d+\.xml$", n)],
            key=lambda s: int(re.findall(r"\d+", s)[-1]),
        )
        manifest_slides = manifest_data.get("slides", []) if manifest_data else []
        theme_bg_default = (theme_data or {}).get("bg", "#FFFFFF")

        for s_idx, s_file in enumerate(slide_files, start=1):
            if only_page > 0 and s_idx != only_page:
                continue
            rels = _load_slide_rels(zf, s_file)
            slide_root = ET.fromstring(zf.read(s_file))
            csld = slide_root.find("p:cSld", NS)
            sp_tree = csld.find("p:spTree", NS) if csld is not None else None
            if sp_tree is None:
                continue

            # 1) 解析页面类型与真实逻辑页码（绝不再用 s_num == 1 或 hero_ 猜测！）
            csld_name = csld.get("name", "") if csld is not None else ""
            meta_match = CSLD_META_RE.search(csld_name)
            m_page = int(meta_match.group(1)) if meta_match else 0
            m_type = meta_match.group(2) if (meta_match and meta_match.group(2) in VALID_SLIDE_TYPES) else ""
            m_rhythm = meta_match.group(3) if meta_match else ""

            man_entry = manifest_slides[s_idx - 1] if (len(manifest_slides) == len(slide_files)) else None

            if len(slide_files) == 1 and logical_page_override > 0:
                logical_page = int(logical_page_override)
            elif man_entry and man_entry.get("page"):
                logical_page = int(man_entry["page"])
            elif m_page > 0:
                logical_page = m_page
            else:
                logical_page = s_idx

            if len(slide_files) == 1 and slide_type_override in VALID_SLIDE_TYPES:
                slide_type = slide_type_override
            elif man_entry and man_entry.get("slide_type") in VALID_SLIDE_TYPES:
                slide_type = str(man_entry["slide_type"])
            elif m_type:
                slide_type = m_type
            else:
                slide_type = ""  # 稍后只允许 cover_ / sec_ 显式前缀兜底，默认 content

            if len(slide_files) == 1 and rhythm_role_override:
                rhythm_role = rhythm_role_override
            elif man_entry and man_entry.get("rhythm_role"):
                rhythm_role = str(man_entry["rhythm_role"])
            else:
                rhythm_role = m_rhythm

            # 2) 解析幻灯片背景色
            bg_pr = csld.find("p:bg/p:bgPr", NS) if csld is not None else None
            slide_bg_hex = _extract_solid_fill_hex(bg_pr, scheme_map) or theme_bg_default

            shapes_info: list[dict[str, Any]] = []
            bg_stack: list[tuple[tuple[float, float, float, float], str]] = []

            def _walk(node: ET.Element, dx: float = 0.0, dy: float = 0.0) -> None:
                for child in node:
                    local = child.tag.split("}")[-1]
                    if local == "sp":
                        cnv = child.find("p:nvSpPr/p:cNvPr", NS)
                        ph = child.find("p:nvSpPr/p:nvPr/p:ph", NS)
                        sp_pr = child.find("p:spPr", NS)
                        box = _parse_xfrm(sp_pr.find("a:xfrm", NS) if sp_pr is not None else None)
                        if box is None:
                            continue
                        abs_box = (box[0] + dx, box[1] + dy, box[2], box[3])
                        own_fill = _extract_solid_fill_hex(sp_pr, scheme_map)
                        if own_fill:
                            bg_stack.append((abs_box, own_fill))
                        paras, fonts, bold, pl, pr, pt_p, pb_p, lspc, runs_info = _extract_paragraphs(child.find("p:txBody", NS), scheme_map)
                        shapes_info.append({
                            "kind": "sp",
                            "name": cnv.get("name", "shape") if cnv is not None else "shape",
                            "ph_type": ph.get("type", "") if ph is not None else "",
                            "box": abs_box,
                            "own_fill": own_fill,
                            "bg_snapshot": list(bg_stack[:-1] if own_fill else bg_stack),
                            "text": "\n".join(paras).strip(),
                            "paras": paras,
                            "fonts": fonts,
                            "bold": bold,
                            "pads": (pl, pr, pt_p, pb_p),
                            "line_spacing": lspc,
                            "runs": runs_info,
                        })
                    elif local == "graphicFrame":
                        cnv = child.find("p:nvGraphicFramePr/p:cNvPr", NS)
                        box = _parse_xfrm(child.find("p:xfrm", NS))
                        if box is None:
                            continue
                        abs_box = (box[0] + dx, box[1] + dy, box[2], box[3])
                        tbl = child.find(".//a:tbl", NS)
                        chart_el = child.find(".//c:chart", NS)
                        gkind = "table" if tbl is not None else ("chart" if chart_el is not None else "graphic")
                        tbl_meta = None
                        chart_zip_path = ""
                        if tbl is not None:
                            col_ws = [float(gc.get("w", "0")) / EMU_PER_PT for gc in tbl.findall("a:tblGrid/a:gridCol", NS)]
                            t_fonts, req_h = [], 0.0
                            t_cells: list[dict[str, Any]] = []
                            t_texts: list[str] = []
                            for r_i, tr in enumerate(tbl.findall("a:tr", NS)):
                                row_need = 18.0
                                for c_i, tc in enumerate(tr.findall("a:tc", NS)):
                                    ps, fs, bd, lp, rp, tp, bp, _, c_runs = _extract_paragraphs(tc.find("a:txBody", NS), scheme_map)
                                    t_fonts.extend(fs)
                                    t_texts.append(" ".join(ps))
                                    cw = col_ws[c_i] if c_i < len(col_ws) else (box[2] / max(1, len(col_ws)))
                                    row_need = max(row_need, estimate_wrapped_height(ps, max(8.0, cw - lp - rp), min(fs) if fs else 11.5, bold=bd, line_spacing=1.18, pad_t_pt=tp, pad_b_pt=bp)["h_lo"])
                                    c_fill = _extract_solid_fill_hex(tc.find("a:tcPr", NS), scheme_map)
                                    t_cells.append({"pos": f"r{r_i}c{c_i}", "fill": c_fill, "runs": c_runs})
                                req_h += row_need
                            tbl_meta = {"fonts": t_fonts, "min_req_h_pt": req_h, "cells": t_cells, "text": " ".join(t_texts)}
                        elif chart_el is not None:
                            rid = chart_el.get(f"{{{NS['r']}}}id")
                            if rid and rid in rels:
                                chart_zip_path = _norm_zip_path(rels[rid])
                        shapes_info.append({
                            "kind": gkind,
                            "name": cnv.get("name", "graphic") if cnv is not None else "graphic",
                            "ph_type": "",
                            "box": abs_box,
                            "bg_snapshot": list(bg_stack),
                            "text": tbl_meta["text"] if tbl_meta else "",
                            "tbl_meta": tbl_meta,
                            "chart_zip_path": chart_zip_path,
                        })
                    elif local == "pic":
                        cnv = child.find("p:nvPicPr/p:cNvPr", NS)
                        box = _parse_xfrm(child.find("p:spPr/a:xfrm", NS))
                        if box is None:
                            continue
                        abs_box = (box[0] + dx, box[1] + dy, box[2], box[3])
                        blip = child.find(".//a:blip", NS)
                        rid = blip.get(f"{{{NS['r']}}}embed") if blip is not None else None
                        dpi = None
                        if rid and rid in rels:
                            zp = _norm_zip_path(rels[rid])
                            if zp in zf.namelist():
                                dims = _png_jpeg_dims(zf.read(zp))
                                if dims and box[2] > 1 and box[3] > 1:
                                    dpi = round(min(dims[0] / (box[2] / 72.0), dims[1] / (box[3] / 72.0)), 1)
                        # 图片视作不透明背景层（便于检测叠在图片上的文字）
                        shapes_info.append({
                            "kind": "pic",
                            "name": cnv.get("name", "pic") if cnv is not None else "pic",
                            "ph_type": "",
                            "box": abs_box,
                            "text": "",
                            "img_dpi": dpi,
                        })
                    elif local == "grpSp":
                        gb = _parse_xfrm(child.find("p:grpSpPr/a:xfrm", NS))
                        _walk(child, dx + (gb[0] if gb else 0.0), dy + (gb[1] if gb else 0.0))

            _walk(sp_tree)

            # 仅当无显式 slide_type 时，允许 legacy 的 cover_ / sec_ 前缀；绝不豁免 hero_ 或第 1 页！
            if not slide_type:
                if any(s["name"].startswith("cover_") for s in shapes_info):
                    slide_type = "cover"
                elif any(s["name"].startswith("sec_") for s in shapes_info):
                    slide_type = "section"
                else:
                    slide_type = "content"

            is_summary = any(s["name"].startswith("sum_num_") for s in shapes_info)
            has_diagram = any(s["name"].startswith("diagram_") for s in shapes_info)
            has_visual_obj = has_diagram
            has_header_hairline = any(s["name"] in ("header_hairline", "header_pillar") for s in shapes_info)
            has_vrule = any(s["name"].startswith("vrule") for s in shapes_info)
            has_hero_num = False
            body_words = 0.0
            colon_lines = 0
            title_text = ""
            all_slide_text_parts: list[str] = []
            content_boxes: list[dict[str, Any]] = []
            visual_xs: list[float] = []

            for s in shapes_info:
                x, y, w, h = s["box"]
                name = s["name"]
                is_hairline = (min(w, h) <= 10.0 and s["kind"] == "sp" and not s["text"])
                is_footer = ("footer_" in name) or (y >= slide_h - 36.0 and s["kind"] == "sp" and h <= 26.0)
                is_title = ("title" in name.lower() and not name.startswith(("diagram_", "card_"))) or s.get("ph_type") in ("title", "ctrTitle")
                is_bg_rect = (
                    s["kind"] == "sp"
                    and not s["text"]
                    and not is_hairline
                    and not name.startswith("diagram_")
                    and (w * h) > 1500.0
                )
                is_diagram_bg = (name.startswith(("diagram_node_", "diagram_step_", "diagram_layer_", "diagram_q_")) and not s["text"])

                if is_title and s["text"] and not title_text:
                    title_text = s["text"]
                if s["text"]:
                    all_slide_text_parts.append(s["text"])

                # 越界检查
                if not is_hairline and (x < -2.5 or y < -2.5 or (x + w) > slide_w + 2.5 or (y + h) > slide_h + 2.5):
                    issues.append(Issue(logical_page, name, "OUT_OF_BOUNDS", "hard_error", [round(x, 1), round(y, 1), round(x + w, 1), round(y + h, 1)], [0, 0, slide_w, slide_h], "SHIFT_OR_RESIZE_INTO_CANVAS", f"Shape '{name}' exceeds slide canvas bounds."))

                if s.get("ph_type") and not s["text"] and s["kind"] == "sp":
                    issues.append(Issue(logical_page, name, "EMPTY_PLACEHOLDER_LEFTOVER", "advisory", "empty", "filled_or_removed", "REMOVE_UNUSED_PLACEHOLDER", f"Unused placeholder '{name}' left on slide."))

                if s["kind"] == "pic":
                    has_visual_obj = True
                    visual_xs.append(x + w / 2.0)
                    if s.get("img_dpi") is not None and s["img_dpi"] < 150.0:
                        issues.append(Issue(logical_page, name, "LOW_DPI_IMAGE", "hard_error", s["img_dpi"], 150.0, "REEXPORT_HIGH_DPI_ASSET", f"Image '{name}' effective resolution {s['img_dpi']} DPI < 150 DPI."))

                if s["kind"] in ("table", "chart"):
                    has_visual_obj = True
                    visual_xs.append(x + w / 2.0)

                if s["kind"] == "table" and s.get("tbl_meta"):
                    tm = s["tbl_meta"]
                    if tm["fonts"] and min(tm["fonts"]) < 9.0:
                        issues.append(Issue(logical_page, name, "FONT_BELOW_FLOOR", "hard_error", min(tm["fonts"]), 9.0, "RAISE_TABLE_FONT", f"Table '{name}' font {min(tm['fonts'])}pt < 9.0pt."))
                    if tm["min_req_h_pt"] > h + 6.0:
                        issues.append(Issue(logical_page, name, "TEXT_OVERFLOW", "hard_error", round(tm["min_req_h_pt"], 1), round(h, 1), "REDUCE_ROWS_OR_EXPAND_TABLE", f"Table '{name}' min height {tm['min_req_h_pt']:.1f}pt > frame {h:.1f}pt."))
                    base_bg = _resolve_underlying_bg(s["box"], s["bg_snapshot"], slide_bg_hex)
                    for cell_info in tm["cells"]:
                        cell_bg = cell_info["fill"] or base_bg
                        _check_run_contrast(issues, logical_page, f"{name}:{cell_info['pos']}", cell_info["runs"], cell_bg, is_table=True)

                if s["kind"] == "chart" and s.get("chart_zip_path"):
                    chart_bg = _resolve_underlying_bg(s["box"], s["bg_snapshot"], slide_bg_hex)
                    _audit_chart_contrast(zf, s["chart_zip_path"], logical_page, name, chart_bg, scheme_map, issues)

                if s["kind"] == "sp" and s["text"]:
                    # 组件级对比度硬检查：跳过完全压在图片上的透明框（由 scrim 保障，无法仅凭 XML 像素知底色）
                    eff_bg = s["own_fill"] or _resolve_underlying_bg(s["box"], s["bg_snapshot"], slide_bg_hex)
                    over_pic = any(_box_intersection(s["box"], p["box"]) / max(1.0, w * h) >= 0.5 for p in shapes_info if p["kind"] == "pic")
                    if not (over_pic and not s["own_fill"]):
                        _check_run_contrast(issues, logical_page, name, s["runs"], eff_bg)

                    if META_HINT_RE.search(s["text"]):
                        issues.append(Issue(
                            logical_page, name, "META_AUTHORING_HINT_ON_SLIDE", "advisory",
                            s["text"][:40], "clean presentation copy", "MOVE_META_NOTE_TO_DELIVERY_NOTES",
                            f"Authoring/demo hint detected on slide '{name}': move editing instructions out of slide face.",
                        ))

                    is_minor = (
                        is_footer
                        or any(k in name.lower() for k in ("kicker", "_cap", "_lbl", "_meta", "_footnote", "header_pill", "header_tag", "header_frame_tag", "takeaway_lbl"))
                        or name.startswith(("diagram_n", "diagram_q", "callout_txt", "panel_lbl", "cite_", "ed_cap"))
                        or ("_callout_txt" in name)
                    )
                    if s["fonts"]:
                        min_f = min(s["fonts"])
                        max_f = max(s["fonts"])
                        if max_f >= 44.0 and not is_title and slide_type not in ("cover", "section"):
                            has_hero_num = True
                        if is_minor:
                            if min_f < 8.5:
                                issues.append(Issue(logical_page, name, "FONT_BELOW_FLOOR", "hard_error", min_f, 8.5, "RAISE_CAPTION_FONT", f"Minor label '{name}' font {min_f}pt < 8.5pt."))
                        else:
                            if min_f < 11.5:
                                issues.append(Issue(logical_page, name, "FONT_BELOW_FLOOR", "hard_error", min_f, 11.5, "RAISE_BODY_FONT_TO_12PT", f"Body text '{name}' font {min_f}pt < 11.5pt floor."))

                    if (
                        not is_footer
                        and not is_title
                        and "kicker" not in name.lower()
                        and not name.startswith(("sum_num_", "diagram_nbadge_", "diagram_snum_", "diagram_break_", "header_pill", "header_tag", "header_frame_tag", "panel_lbl", "cite_"))
                    ):
                        body_words += count_eq_words(s["text"])
                        for line in s["paras"]:
                            if COLON_LEAD_RE.match(line.strip()):
                                colon_lines += 1

                    if not is_footer and not is_hairline and not name.startswith(("diagram_", "header_pill", "header_tag", "header_frame_tag", "takeaway_lbl")) and len(s["text"]) >= 4:
                        eff_f = max(s["fonts"]) if s["fonts"] else (24.0 if is_title else 13.0)
                        pl, pr, tp, bp = s["pads"]
                        wh = estimate_wrapped_height(s["paras"], max(8.0, w - pl - pr), eff_f, bold=s["bold"], line_spacing=s["line_spacing"], pad_t_pt=tp, pad_b_pt=bp)
                        if wh["overflow_tokens"]:
                            issues.append(Issue(logical_page, name, "HARD_TOKEN_OVERFLOW", "hard_error", wh["overflow_tokens"][0], round(w - pl - pr, 1), "SHORTEN_OR_BREAK_LONG_TOKEN", f"Unbreakable token '{wh['overflow_tokens'][0]}' exceeds box width in '{name}'."))
                        elif wh["h_lo"] > h + 7.0:
                            issues.append(Issue(logical_page, name, "TEXT_OVERFLOW", "hard_error", round(wh["h_lo"], 1), round(h, 1), "TRIM_TEXT_OR_EXPAND_BOX", f"Text '{name}' wrapped height {wh['h_lo']:.1f}pt > box {h:.1f}pt."))

                if not is_bg_rect and not is_diagram_bg and not is_hairline and not is_footer and (s["text"] or s["kind"] in ("table", "chart", "pic")):
                    content_boxes.append(s)

            # 硬碰撞审计（允许嵌套容器、封面背景图叠字、图表标注框）
            for i in range(len(content_boxes)):
                for j in range(i + 1, len(content_boxes)):
                    a, b = content_boxes[i], content_boxes[j]
                    if _contains(a["box"], b["box"]) or _contains(b["box"], a["box"]):
                        continue
                    if ("_callout_" in a["name"] and b["kind"] == "chart") or ("_callout_" in b["name"] and a["kind"] == "chart"):
                        continue
                    if (a["kind"] == "pic" and b["kind"] == "sp" and slide_type in ("cover", "section")) or (b["kind"] == "pic" and a["kind"] == "sp" and slide_type in ("cover", "section")):
                        continue
                    ov = _box_intersection(a["box"], b["box"])
                    if ov > 18.0:
                        issues.append(Issue(logical_page, f"{a['name']}<->{b['name']}", "SHAPE_COLLISION", "hard_error", round(ov, 1), 18.0, "SEPARATE_OR_SHRINK_COLLIDING_SHAPES", f"Shapes '{a['name']}' and '{b['name']}' overlap by {ov:.1f} pt^2."))

            all_slide_text = "\n".join(all_slide_text_parts)
            if PROVENANCE_RE.search(all_slide_text):
                any_provenance_cited = True

            # 3) 按显式 slide_type 严格执行字数预算与反 AI 味探针
            if slide_type == "cover":
                pass
            elif slide_type == "section":
                if strict_anti_slop and body_words > 55.0:
                    issues.append(Issue(logical_page, "slide_body", "WORD_BUDGET_EXCEEDED", "hard_error", round(body_words, 1), 55.0, "KEEP_SECTION_SLIDE_MINIMAL", f"Section slide {logical_page} has ~{body_words:.1f} eq-words (> 55 cap)."))
            else:
                warn_cap = 65.0 if has_diagram else (55.0 if (is_summary or slide_type == "closing") else (50.0 if slide_type == "evidence" else 45.0))
                hard_cap = 95.0 if has_diagram else (85.0 if (is_summary or slide_type == "closing") else (80.0 if slide_type == "evidence" else 75.0))
                if strict_anti_slop:
                    if body_words > hard_cap:
                        issues.append(Issue(logical_page, "slide_body", "WORD_BUDGET_EXCEEDED", "hard_error", round(body_words, 1), hard_cap, "MOVE_DETAILS_TO_SPEAKER_NOTES", f"Slide {logical_page} ({slide_type}) has ~{body_words:.1f} eq-words (> {hard_cap:.0f} hard cap)."))
                    elif body_words > warn_cap:
                        issues.append(Issue(logical_page, "slide_body", "WORD_BUDGET_ADVISORY", "advisory", round(body_words, 1), warn_cap, "TIGHTEN_MICROCOPY", f"Slide {logical_page} ({slide_type}) has ~{body_words:.1f} eq-words (> {warn_cap:.0f} recommended)."))
                elif body_words > 125.0:
                    issues.append(Issue(logical_page, "slide_body", "WORD_BUDGET_EXCEEDED", "hard_error", round(body_words, 1), 125.0, "TRIM_TEXT_OR_SPLIT_SLIDE", f"Slide {logical_page} body ~{body_words:.1f} > 125."))

                if strict_anti_slop and colon_lines >= 3:
                    issues.append(Issue(logical_page, "slide_body", "AI_COLON_CLICHE_DETECTED", "advisory", colon_lines, 2, "CONVERT_TO_NATIVE_DIAGRAM", f"Slide {logical_page} contains {colon_lines} 'Keyword: sentence' cliché lines."))

                if strict_anti_slop and not has_visual_obj and not is_summary and slide_type in ("content", "evidence"):
                    sev = "hard_error" if slide_type == "evidence" else "advisory"
                    issues.append(Issue(logical_page, "slide_body", "TEXT_WALL_MISSING_VISUAL", sev, "no_visual", "chart/table/image/diagram", "ADD_DIAGRAM_OR_VISUAL", f"Slide {logical_page} ({slide_type}) has no chart, table, image, or native diagram."))

                if slide_type in ("content", "evidence") and title_text and not _is_assertion_sentence(title_text):
                    issues.append(Issue(logical_page, "slide_title", "TITLE_STYLE_ADVISORY", "advisory", title_text, "full assertion sentence", "REWRITE_AS_ASSERTION", f"Title '{title_text}' reads like a topic label rather than a claim."))

            # 4) 投影字号、多面板拥挤度与语言统一性审计（读取备注中的 Matplotlib 元数据）
            panel_count_slide = 0
            notes_rel_path = str(pathlib.PurePosixPath(s_file).parent / "_rels" / (pathlib.PurePosixPath(s_file).name + ".rels"))
            if notes_rel_path in zf.namelist():
                for rel in ET.fromstring(zf.read(notes_rel_path)):
                    tgt = rel.get("Target", "")
                    if "notesSlide" in tgt:
                        nzp = _norm_zip_path(str((pathlib.PurePosixPath(s_file).parent / tgt).as_posix()))
                        if nzp in zf.namelist():
                            n_root = ET.fromstring(zf.read(nzp))
                            n_txt = "\n".join("".join(t.text or "" for t in pr.findall(".//a:t", NS)) for pr in n_root.findall(".//a:p", NS))
                            for mm in EMBED_DATA_RE.finditer(n_txt):
                                try:
                                    pl = json.loads(mm.group(2))
                                except json.JSONDecodeError:
                                    continue
                                pc = int(pl.get("panel_count", 1))
                                panel_count_slide = max(panel_count_slide, pc)
                                mf = pl.get("min_font_pt")
                                if mf is not None:
                                    mf_val = float(mf)
                                    if mf_val < 8.5:
                                        issues.append(Issue(logical_page, mm.group(1).strip(), "PROJECTION_FONT_TOO_SMALL", "hard_error", mf_val, 8.5, "RAISE_FIGURE_FONT_FOR_PROJECTION", f"Embedded figure '{mm.group(1).strip()}' uses {mf_val}pt font (< 8.5pt floor for projection)."))
                                    elif mf_val < 9.2:
                                        issues.append(Issue(logical_page, mm.group(1).strip(), "PROJECTION_FONT_ADVISORY", "advisory", mf_val, 9.2, "RAISE_FIGURE_FONT_FOR_PROJECTION", f"Embedded figure '{mm.group(1).strip()}' uses {mf_val}pt font (< 9.2pt recommended for projection)."))
                        break

            if panel_count_slide >= 3:
                issues.append(Issue(logical_page, "slide_body", "PROJECTION_MULTIPANEL_DENSE_ADVISORY", "advisory", panel_count_slide, 2, "SPLIT_PANELS_ACROSS_SLIDES", f"Slide {logical_page} packs {panel_count_slide} scientific panels onto one slide; consider splitting for classroom projection readability."))

            cjk_count = sum(1 for ch in all_slide_text if unicodedata.east_asian_width(ch) in ("W", "F"))
            if cjk_count > 25:
                caps_tokens = {w for w in DECORATIVE_CAPS_RE.findall(all_slide_text) if w not in ALLOWED_CAPS_ACRONYMS}
                if len(caps_tokens) >= 4:
                    issues.append(Issue(logical_page, "language_unity", "LANGUAGE_MIX_ADVISORY", "advisory", sorted(caps_tokens)[:8], "< 4 decorative English caps tokens", "UNIFY_AUDIENCE_LANGUAGE", f"Chinese slide {logical_page} contains {len(caps_tokens)} decorative all-caps English UI words: {sorted(caps_tokens)[:6]}."))

            # 5) 可选学术证据审计
            if academic_check and slide_type == "evidence":
                if not SAMPLE_OR_DATA_RE.search(all_slide_text):
                    issues.append(Issue(logical_page, "academic_audit", "ACADEMIC_MISSING_SAMPLE_OR_DATA_TAG", "advisory", "missing", "n= / data nature tag", "DISCLOSE_SAMPLE_AND_DATA_NATURE", f"Evidence slide {logical_page} lacks sample-size (n=) or data-nature disclosure (empirical/simulated/schematic)."))
                if QUANT_TRIGGER_RE.search(all_slide_text) and not STAT_SCOPE_RE.search(all_slide_text):
                    issues.append(Issue(logical_page, "academic_audit", "ACADEMIC_MISSING_STAT_OR_UNIT_SCOPE", "advisory", "missing", "CI/SEM/p/effect size/scope", "ADD_STATISTICAL_SCOPE_CAPTION", f"Evidence slide {logical_page} presents quantitative comparisons without error-bar, CI, or test-scope notation."))

            # 计算简化构图签名（用于整册节奏单一性检测）
            if visual_xs:
                avg_vx = sum(visual_xs) / len(visual_xs)
                layout_sig = "split_right" if avg_vx > slide_w * 0.57 else ("split_left" if avg_vx < slide_w * 0.43 else "centered_full")
            else:
                layout_sig = "text_only"

            slides_summary.append({
                "slide_number": logical_page,
                "slide_type": slide_type,
                "rhythm_role": rhythm_role,
                "layout_sig": layout_sig,
                "has_header_hairline": has_header_hairline,
                "has_vrule": has_vrule,
                "has_hero_num": has_hero_num,
                "panel_count": panel_count_slide,
                "shape_count": len(shapes_info),
                "body_eq_words": round(body_words, 1),
                "colon_cliche_lines": colon_lines,
                "has_visual_evidence": has_visual_obj,
                "hard_errors": sum(1 for x in issues if x.slide_number == logical_page and x.severity == "hard_error"),
                "advisories": sum(1 for x in issues if x.slide_number == logical_page and x.severity == "advisory"),
            })

        # 5) 整册视觉节奏建议（仅在多页文稿中触发，全部为 advisory）
        if len(slides_summary) >= 3:
            non_cover = [s for s in slides_summary if s["slide_type"] != "cover"]
            # 连续 3 页同构图/同 rhythm_role
            run_sig = 1
            for i in range(1, len(non_cover)):
                prev_s, cur_s = non_cover[i - 1], non_cover[i]
                both_have_roles = bool(prev_s["rhythm_role"]) and bool(cur_s["rhythm_role"])
                if both_have_roles:
                    is_repeat = prev_s["rhythm_role"] == cur_s["rhythm_role"]
                else:
                    is_repeat = prev_s["layout_sig"] == cur_s["layout_sig"] and cur_s["slide_type"] in ("content", "evidence")
                if is_repeat:
                    run_sig += 1
                    if run_sig == 3:
                        issues.append(Issue(
                            cur_s["slide_number"], "deck_rhythm", "RHYTHM_MONOTONY_LAYOUT", "advisory",
                            cur_s["rhythm_role"] or cur_s["layout_sig"], "varied adjacent layouts",
                            "VARY_LAYOUT_RHYTHM",
                            f"3+ consecutive slides share layout '{cur_s['rhythm_role'] or cur_s['layout_sig']}' ending at slide {cur_s['slide_number']}.",
                        ))
                else:
                    run_sig = 1

            if len(non_cover) >= 5:
                hair_ratio = sum(1 for s in non_cover if s["has_header_hairline"] and s["has_vrule"]) / len(non_cover)
                if hair_ratio > 0.85:
                    issues.append(Issue(0, "deck_rhythm", "RHYTHM_REPETITIVE_HAIRLINE", "advisory", round(hair_ratio, 2), 0.85, "REDUCE_REPETITIVE_DIVIDERS", f"{hair_ratio * 100:.0f}% of slides repeat identical header + vertical divider lines."))

            if len(non_cover) >= 4:
                hero_ratio = sum(1 for s in non_cover if s["has_hero_num"]) / len(non_cover)
                if hero_ratio > 0.45:
                    issues.append(Issue(0, "deck_rhythm", "RHYTHM_HERO_OVERUSE", "advisory", round(hero_ratio, 2), 0.45, "LIMIT_GIANT_NUMBERS", f"{hero_ratio * 100:.0f}% of content slides use >=44pt giant hero numbers."))

            if len(slides_summary) >= 8:
                has_pause = any(s["slide_type"] == "section" or (s["slide_type"] != "cover" and s["body_eq_words"] < 20.0) for s in slides_summary)
                if not has_pause:
                    issues.append(Issue(0, "deck_rhythm", "RHYTHM_NO_BREATHING_PAUSE", "advisory", 0, 1, "INSERT_SECTION_OR_PAUSE_SLIDE", "Deck has >=8 slides with zero section breaks or low-density visual pause slides."))

            if len(non_cover) >= 4:
                for i in range(len(non_cover) - 3):
                    win = [s["body_eq_words"] for s in non_cover[i:i + 4]]
                    if max(win) - min(win) < 8.0 and min(win) > 12.0:
                        issues.append(Issue(non_cover[i + 3]["slide_number"], "deck_rhythm", "RHYTHM_FLAT_DENSITY", "advisory", win, "spread >= 8 eq-words", "VARY_INFORMATION_DENSITY", f"Slides {non_cover[i]['slide_number']}-{non_cover[i + 3]['slide_number']} show flat word density {win}."))
                        break

        if academic_check and len(slides_summary) >= 3 and not any_provenance_cited:
            issues.append(Issue(0, "academic_audit", "ACADEMIC_MISSING_PROVENANCE_CITATION", "advisory", 0, 1, "ADD_SOURCE_OR_DOI", "Academic deck has no detectable source, DOI, or citation on any slide."))

        # 6) 连续高密度多面板证据页检测
        dense_run = 0
        for s in slides_summary:
            if s["slide_type"] == "evidence" and s.get("panel_count", 0) >= 2:
                dense_run += 1
                if dense_run >= 3:
                    issues.append(Issue(s["slide_number"], "deck_rhythm", "RHYTHM_CONSECUTIVE_DENSE_EVIDENCE", "advisory", dense_run, 2, "INSERT_FOCAL_SINGLE_PLOT_OR_BREAK", f"3+ consecutive multi-panel evidence slides ending at slide {s['slide_number']}; insert a single-focus plot or pause slide."))
            else:
                dense_run = 0

    # 7) 联动 evidence_engine 执行单源统计核验、试次总数、跨页事实一致性与数据性质红线审计
    if only_page == 0:
        ev_issues = audit_pptx_evidence(pptx_path, facts_data, academic_check=academic_check)
        for ei in ev_issues:
            issues.append(Issue(**ei))

    hard_errors = [asdict(x) for x in issues if x.severity == "hard_error"]
    advisories = [asdict(x) for x in issues if x.severity == "advisory"]
    return {
        "file": str(pptx_path.resolve()),
        "slide_count": len(slides_summary),
        "status": "PASS" if len(hard_errors) == 0 else "FAIL",
        "hard_error_count": len(hard_errors),
        "advisory_count": len(advisories),
        "slides": slides_summary,
        "hard_errors": hard_errors,
        "advisories": advisories,
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Zero-dependency OOXML geometry, contrast, rhythm & academic gate for .pptx.")
    parser.add_argument("pptx_path", help="Path to .pptx file")
    parser.add_argument("--out", default="", help="Optional JSON report path")
    parser.add_argument("--relaxed", action="store_true", help="Relax anti-slop word budget for legacy templates")
    parser.add_argument("--slide-type", default="", choices=("", *VALID_SLIDE_TYPES))
    parser.add_argument("--logical-page", type=int, default=0)
    parser.add_argument("--rhythm-role", default="")
    parser.add_argument("--manifest", default="", help="Optional manifest.json path for full-deck slide types")
    parser.add_argument("--theme", default="", help="Optional theme.json path for default slide background")
    parser.add_argument("--facts", default="", help="Optional facts.json path for single-source evidence integrity audit")
    parser.add_argument("--only-page", type=int, default=0, help="Audit only 1-indexed slide K (used by revise-page)")
    parser.add_argument("--academic-check", action="store_true", help="Enable academic evidence advisories")
    args = parser.parse_args(argv)

    man = json.loads(pathlib.Path(args.manifest).read_text(encoding="utf-8")) if args.manifest and pathlib.Path(args.manifest).is_file() else None
    thm = json.loads(pathlib.Path(args.theme).read_text(encoding="utf-8")) if args.theme and pathlib.Path(args.theme).is_file() else None
    fct = json.loads(pathlib.Path(args.facts).read_text(encoding="utf-8")) if args.facts and pathlib.Path(args.facts).is_file() else None

    res = audit_pptx(
        pathlib.Path(args.pptx_path),
        strict_anti_slop=not args.relaxed,
        slide_type_override=args.slide_type,
        logical_page_override=args.logical_page,
        rhythm_role_override=args.rhythm_role,
        manifest_data=man,
        theme_data=thm,
        facts_data=fct,
        academic_check=args.academic_check,
        only_page=args.only_page,
    )
    if args.out:
        op = pathlib.Path(args.out)
        op.parent.mkdir(parents=True, exist_ok=True)
        op.write_text(json.dumps(res, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps({k: res[k] for k in ("file", "status", "slide_count", "hard_error_count", "advisory_count", "hard_errors", "advisories")}, ensure_ascii=False, indent=2))
    return 0 if res["hard_error_count"] == 0 else 1


if __name__ == "__main__":
    raise SystemExit(main())
