#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
evidence_engine.py — lucid-pptx v3.4 单源真实性统计派生与跨页事实一致性审计引擎（纯 Python 3.12 标准库）。

核心职责：
  1. 从同一份原始数据自动派生全部统计指标、效应量（严格区分配对 d_z 与 d_av）、
     中位数差（严格区分“个体提升量的中位数 median_of_diffs”与“两组中位数之差 diff_of_medians”）、
     精确双侧 Wilcoxon 符号秩检验、混淆矩阵（校验全队列试次总数与精确 Macro-F1）与消融表差值。
  2. 提供 facts.json 全局事实表 Schema（lucid-pptx.facts.v3.4）。
  3. 对生成后的 .pptx 执行六项证据完整性审计（EVIDENCE_*）：
     - EVIDENCE_STAT_MISMATCH（标题/正文/证据条数值与图表底层数据重算结果不符 -> hard_error）
     - EVIDENCE_TRIAL_COUNT_MISMATCH（混淆矩阵试次总数与实验协议不符且未披露口径 -> hard_error）
     - EVIDENCE_CROSS_SLIDE_CONFLICT（跨页样本量或锁定指标前后矛盾 -> hard_error）
     - EVIDENCE_PERCENT_VS_PP_AMBIGUITY（把百分点误写作 % -> advisory）
     - EVIDENCE_DATA_NATURE_VIOLATION（将模拟/示意数据宣称为临床实测或真实实验证实 -> hard_error）
     - EVIDENCE_OVERCLAIM_LANGUAGE（无逐被试显著性检验却声称“N 名被试显著提升”等越界表述）
"""

from __future__ import annotations

import json
import math
import pathlib
import random
import re
import statistics
import xml.etree.ElementTree as ET
import zipfile
from typing import Any

NS = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}
CSLD_META_RE = re.compile(r"lucid:page=(\d+);type=([a-z]+);rhythm=([a-z0-9_\-]*)")
EMBED_DATA_RE = re.compile(r"\[可复现图表数据\s*\|\s*([^\]]+)\]\s*(\{.*?\})(?=\n\s*\n|\n\[|$)", re.S)

VALID_DATA_NATURES = ("empirical", "simulated", "schematic")
VALID_CONFUSION_SCOPES = ("pooled_all_subjects", "per_subject_mean", "single_subject_representative")


def percentile_linear(vals: list[float], q: float) -> float:
    """与 numpy.percentile(..., method='linear') 完全一致的线性插值百分位数。"""
    if not vals:
        raise ValueError("Cannot compute percentile of empty list.")
    s = sorted(float(v) for v in vals)
    if len(s) == 1:
        return s[0]
    pos = (max(0.0, min(100.0, float(q))) / 100.0) * (len(s) - 1)
    lo = int(math.floor(pos))
    hi = int(math.ceil(pos))
    if lo == hi:
        return s[lo]
    return s[lo] + (pos - lo) * (s[hi] - s[lo])


def _average_ranks(abs_vals: list[float]) -> tuple[list[float], bool]:
    indexed = sorted(enumerate(abs_vals), key=lambda x: x[1])
    ranks = [0.0] * len(abs_vals)
    has_ties = False
    i = 0
    while i < len(indexed):
        j = i
        while j + 1 < len(indexed) and abs(indexed[j + 1][1] - indexed[i][1]) <= 1e-12:
            j += 1
        if j > i:
            has_ties = True
        avg_r = (i + j) / 2.0 + 1.0
        for k in range(i, j + 1):
            ranks[indexed[k][0]] = avg_r
        i = j + 1
    return ranks, has_ties


def wilcoxon_signed_rank(before: list[float], after: list[float]) -> dict[str, Any]:
    """双侧 Wilcoxon 符号秩检验：n_eff<=25 无并列秩时用动态规划精确分布，否则用并列修正正态近似。"""
    if len(before) != len(after):
        raise ValueError("before and after must have equal length.")
    diffs = [float(a) - float(b) for b, a in zip(before, after)]
    nz = [d for d in diffs if abs(d) > 1e-12]
    n_eff = len(nz)
    if n_eff == 0:
        return {"w_stat": 0.0, "w_plus": 0.0, "w_minus": 0.0, "n_eff": 0, "p_value": 1.0, "method": "degenerate"}

    abs_d = [abs(d) for d in nz]
    ranks, has_ties = _average_ranks(abs_d)
    w_plus = sum(r for d, r in zip(nz, ranks) if d > 0)
    w_minus = sum(r for d, r in zip(nz, ranks) if d < 0)
    w_stat = min(w_plus, w_minus)

    if n_eff <= 25 and not has_ties:
        # 动态规划计算无并列秩情况下 1..n_eff 子集和分布（零随机误差精确解）
        max_sum = n_eff * (n_eff + 1) // 2
        dp = [0] * (max_sum + 1)
        dp[0] = 1
        for k in range(1, n_eff + 1):
            for s in range(max_sum, k - 1, -1):
                dp[s] += dp[s - k]
        w_int = int(round(w_stat))
        tail = sum(dp[s] for s in range(0, min(w_int, max_sum) + 1))
        total_ways = 1 << n_eff
        p_val = min(1.0, 2.0 * tail / total_ways)
        method = "exact_dp"
    else:
        # 带并列秩方差修正的正态近似（含连续性修正）
        sorted_abs = sorted(abs_d)
        tie_corr = 0.0
        i = 0
        while i < len(sorted_abs):
            j = i
            while j + 1 < len(sorted_abs) and abs(sorted_abs[j + 1] - sorted_abs[i]) <= 1e-12:
                j += 1
            t = j - i + 1
            if t > 1:
                tie_corr += t * (t ** 2 - 1)
            i = j + 1
        mu = n_eff * (n_eff + 1) / 4.0
        var = (n_eff * (n_eff + 1) * (2 * n_eff + 1) - tie_corr / 2.0) / 24.0
        if var <= 0:
            p_val = 1.0
        else:
            z = (abs(w_plus - mu) - 0.5) / math.sqrt(var)
            p_val = min(1.0, math.erfc(max(0.0, z) / math.sqrt(2.0)))
        method = "normal_approx_tie_corrected"

    return {
        "w_stat": round(w_stat, 4),
        "w_plus": round(w_plus, 4),
        "w_minus": round(w_minus, 4),
        "n_eff": n_eff,
        "p_value": p_val,
        "method": method,
    }


def _bootstrap_ci(vals: list[float], stat_fn: Any, *, n_boot: int = 2000, seed: int = 42) -> list[float]:
    rng = random.Random(seed)
    n = len(vals)
    stats = [stat_fn([vals[rng.randrange(n)] for _ in range(n)]) for _ in range(n_boot)]
    return [round(percentile_linear(stats, 2.5), 3), round(percentile_linear(stats, 97.5), 3)]


def compute_paired_stats(
    before: list[float],
    after: list[float],
    *,
    metric_name: str = "准确率",
    unit: str = "percentage_points",
    data_nature: str = "simulated",
    seed: int = 42,
) -> dict[str, Any]:
    """从原始配对数组计算全部精确统计量与可直接插入幻灯片的单源文案。"""
    b = [float(v) for v in before]
    a = [float(v) for v in after]
    if len(b) != len(a) or len(b) < 2:
        raise ValueError("before and after must have identical length >= 2.")
    n = len(b)
    diffs = [ai - bi for bi, ai in zip(b, a)]
    improved = sum(1 for d in diffs if d > 1e-12)
    declined = sum(1 for d in diffs if d < -1e-12)
    tied = n - improved - declined

    b_mean = statistics.mean(b)
    a_mean = statistics.mean(a)
    b_sd = statistics.stdev(b)
    a_sd = statistics.stdev(a)
    b_med = statistics.median(b)
    a_med = statistics.median(a)
    b_iqr = [round(percentile_linear(b, 25), 2), round(percentile_linear(b, 75), 2)]
    a_iqr = [round(percentile_linear(a, 25), 2), round(percentile_linear(a, 75), 2)]

    diff_of_medians = a_med - b_med
    median_of_diffs = statistics.median(diffs)
    diff_iqr = [round(percentile_linear(diffs, 25), 2), round(percentile_linear(diffs, 75), 2)]
    mean_diff = statistics.mean(diffs)
    sd_diff = statistics.stdev(diffs)
    cohens_dz = mean_diff / sd_diff if sd_diff > 1e-12 else 0.0
    pooled_sd = math.sqrt((b_sd ** 2 + a_sd ** 2) / 2.0)
    cohens_dav = mean_diff / pooled_sd if pooled_sd > 1e-12 else 0.0

    wx = wilcoxon_signed_rank(b, a)
    p_val = wx["p_value"]
    p_text = "p < 0.001" if p_val < 0.001 else f"p = {p_val:.3f}"
    unit_zh = "个百分点" if unit == "percentage_points" else ("%" if unit == "percent" else "")
    nature_zh = {"empirical": "实测数据", "simulated": "模拟基准", "schematic": "示意数据"}.get(data_nature, data_nature)

    mean_diff_ci = _bootstrap_ci(diffs, statistics.mean, seed=seed)
    med_diff_ci = _bootstrap_ci(diffs, statistics.median, seed=seed + 1)

    return {
        "metric_name": metric_name,
        "unit": unit,
        "unit_zh": unit_zh,
        "n": n,
        "improved_count": improved,
        "declined_count": declined,
        "tied_count": tied,
        "before_mean": round(b_mean, 2),
        "after_mean": round(a_mean, 2),
        "before_sd": round(b_sd, 2),
        "after_sd": round(a_sd, 2),
        "before_median": round(b_med, 2),
        "after_median": round(a_med, 2),
        "before_iqr": b_iqr,
        "after_iqr": a_iqr,
        "diff_of_medians": round(diff_of_medians, 2),
        "median_of_diffs": round(median_of_diffs, 2),
        "diff_iqr": diff_iqr,
        "mean_diff": round(mean_diff, 2),
        "sd_diff": round(sd_diff, 2),
        "mean_diff_ci95": mean_diff_ci,
        "median_of_diffs_ci95": med_diff_ci,
        "cohens_dz": round(cohens_dz, 2),
        "cohens_dav": round(cohens_dav, 2),
        "wilcoxon_w": wx["w_stat"],
        "wilcoxon_p": p_val,
        "wilcoxon_method": wx["method"],
        "p_text": p_text,
        "max_decline": round(min(diffs), 2),
        "stat_bracket_zh": f"Wilcoxon {p_text}, d_z = {cohens_dz:.2f} (n = {n})",
        "headline_zh": f"对齐使 {n} 名被试中有 {improved} 名{metric_name}上升，个体提升量中位数 {median_of_diffs:+.2f} {unit_zh}",
        "strip_zh": (
            f"数据性质：{nature_zh} · 双侧 Wilcoxon 符号秩检验（{p_text}）· "
            f"配对效应量 d_z = {cohens_dz:.2f} · 两组中位数 {b_med:.1f}% → {a_med:.1f}%（差值 {diff_of_medians:+.1f} {unit_zh}）"
        ),
    }


def compute_confusion_metrics(
    matrix: list[list[int | float]],
    classes: list[str],
    *,
    scope: str = "pooled_all_subjects",
    expected_total_trials: int | None = None,
) -> dict[str, Any]:
    """从原始混淆矩阵精确计算准确率、每类 P/R/F1、Macro-F1 与 Cohen's kappa，并校验试次总数。"""
    if scope not in VALID_CONFUSION_SCOPES:
        raise ValueError(f"Invalid confusion scope: {scope}")
    k = len(classes)
    if len(matrix) != k or any(len(row) != k for row in matrix):
        raise ValueError("Confusion matrix shape must match len(classes) x len(classes).")

    mat = [[float(v) for v in row] for row in matrix]
    total = sum(sum(r) for r in mat)
    if total <= 0:
        raise ValueError("Confusion matrix total count must be > 0.")
    if scope == "pooled_all_subjects" and expected_total_trials is not None:
        if int(round(total)) != int(expected_total_trials):
            raise ValueError(
                f"Pooled confusion matrix total ({int(round(total))}) != expected_total_trials ({int(expected_total_trials)})."
            )

    correct = sum(mat[i][i] for i in range(k))
    acc = correct / total
    per_class = []
    f1s = []
    pe = 0.0
    for i in range(k):
        row_s = sum(mat[i])
        col_s = sum(mat[r][i] for r in range(k))
        tp = mat[i][i]
        prec = tp / col_s if col_s > 0 else 0.0
        rec = tp / row_s if row_s > 0 else 0.0
        f1 = (2 * prec * rec / (prec + rec)) if (prec + rec) > 0 else 0.0
        f1s.append(f1)
        pe += (row_s * col_s) / (total * total)
        per_class.append({"class": classes[i], "support": int(round(row_s)), "precision": round(prec, 4), "recall": round(rec, 4), "f1": round(f1, 4)})
    macro_f1 = statistics.mean(f1s)
    kappa = (acc - pe) / (1.0 - pe) if abs(1.0 - pe) > 1e-12 else 1.0
    total_int = int(round(total))
    scope_zh = {
        "pooled_all_subjects": f"全队列汇总（共 {total_int:,} 试次）",
        "per_subject_mean": f"单被试平均矩阵（每被试约 {total_int:,} 试次）",
        "single_subject_representative": f"代表性单被试矩阵（共 {total_int:,} 试次）",
    }[scope]
    return {
        "classes": classes,
        "scope": scope,
        "matrix_total": total_int,
        "accuracy_pct": round(acc * 100.0, 2),
        "macro_f1": round(macro_f1, 4),
        "macro_f1_2dp": f"{macro_f1:.2f}",
        "kappa": round(kappa, 4),
        "per_class": per_class,
        "scope_caption_zh": scope_zh,
    }


def compute_ablation_metrics(variants: list[dict[str, Any]], *, unit: str = "percentage_points") -> dict[str, Any]:
    """由同一份消融数据同步生成绘图字典与表格行，消除手抄差值误差。"""
    full_item = next((v for v in variants if v.get("is_full")), None)
    if full_item is None:
        raise ValueError("Ablation variants must include one entry with is_full=True.")
    full_mean = float(full_item["mean"])
    rows = []
    worst_drop_name = ""
    worst_drop_delta = 0.0
    for v in variants:
        m = float(v["mean"])
        err = float(v.get("err", 0.0))
        is_full = bool(v.get("is_full"))
        delta = round(m - full_mean, 1)
        if (not is_full) and delta < worst_drop_delta:
            worst_drop_delta = delta
            worst_drop_name = str(v["name"])
        rows.append([str(v["name"]), f"{m:.1f}%", f"{err:.1f}", "基准" if is_full else f"{delta:+.1f}"])
    return {
        "full_mean": round(full_mean, 2),
        "unit": unit,
        "worst_drop_name": worst_drop_name,
        "worst_drop_pp": worst_drop_delta,
        "mpl_variants": variants,
        "table_rows": rows,
    }


# ── PPTX 证据完整性与跨页一致性审计 ─────────────────────────────────────────

def _extract_slide_texts_and_notes(pptx_path: pathlib.Path) -> list[dict[str, Any]]:
    records: list[dict[str, Any]] = []
    with zipfile.ZipFile(pptx_path, "r") as zf:
        names = set(zf.namelist())
        slide_files = sorted(
            [n for n in names if re.match(r"^ppt/slides/slide\d+\.xml$", n)],
            key=lambda s: int(re.findall(r"\d+", s)[-1]),
        )
        for idx, s_file in enumerate(slide_files, start=1):
            s_root = ET.fromstring(zf.read(s_file))
            csld = s_root.find("p:cSld", NS)
            csld_name = csld.get("name", "") if csld is not None else ""
            m_meta = CSLD_META_RE.search(csld_name)
            logical_page = int(m_meta.group(1)) if m_meta else idx
            slide_type = m_meta.group(2) if m_meta else ""

            sp_texts: list[str] = []
            title_text = ""
            for sp in s_root.findall(".//p:sp", NS):
                cnv = sp.find("p:nvSpPr/p:cNvPr", NS)
                sname = cnv.get("name", "") if cnv is not None else ""
                txt = "".join(t.text or "" for t in sp.findall(".//a:t", NS)).strip()
                if not txt:
                    continue
                sp_texts.append(txt)
                if sname == "slide_title" and not title_text:
                    title_text = txt
            # 表格文本也纳入审计
            tbl_texts = ["".join(t.text or "" for t in tc.findall(".//a:t", NS)).strip() for tc in s_root.findall(".//a:tc", NS)]
            all_slide_text = "\n".join(x for x in (sp_texts + tbl_texts) if x)

            # 查找关联演讲者备注 XML
            notes_text = ""
            p = pathlib.PurePosixPath(s_file)
            rels_path = str(p.parent / "_rels" / (p.name + ".rels"))
            if rels_path in names:
                for rel in ET.fromstring(zf.read(rels_path)):
                    target = rel.get("Target", "")
                    if "notesSlide" in target:
                        np_parts: list[str] = []
                        for seg in str((p.parent / target).as_posix()).split("/"):
                            if seg in ("", "."):
                                continue
                            if seg == "..":
                                if np_parts:
                                    np_parts.pop()
                            else:
                                np_parts.append(seg)
                        nzp = "/".join(np_parts)
                        if nzp in names:
                            n_root = ET.fromstring(zf.read(nzp))
                            notes_text = "\n".join("".join(t.text or "" for t in pr.findall(".//a:t", NS)) for pr in n_root.findall(".//a:p", NS))
                        break

            embedded_payloads: list[dict[str, Any]] = []
            for m in EMBED_DATA_RE.finditer(notes_text):
                try:
                    embedded_payloads.append(json.loads(m.group(2)))
                except json.JSONDecodeError:
                    continue

            records.append({
                "page": logical_page,
                "slide_type": slide_type,
                "title": title_text,
                "slide_text": all_slide_text,
                "notes_text": notes_text,
                "payloads": embedded_payloads,
            })
    return records


def _iter_sub_specs(payload: dict[str, Any]) -> list[tuple[str, dict[str, Any]]]:
    data_nature = str(payload.get("data_nature", "unspecified"))
    sd = payload.get("spec_data", {})
    ft = sd.get("figure_type") or payload.get("figure_type", "")
    if ft == "multipanel_grid":
        return [(data_nature, p) for p in sd.get("panels", []) if isinstance(p, dict)]
    return [(data_nature, sd)] if isinstance(sd, dict) else []


def _mk_issue(page: int, shape: str, code: str, severity: str, actual: Any, limit: Any, fix: str, msg: str) -> dict[str, Any]:
    return {
        "slide_number": page,
        "shape_name": shape,
        "code": code,
        "severity": severity,
        "actual": actual,
        "limit": limit,
        "atomic_fix": fix,
        "message": msg,
    }


def audit_pptx_evidence(
    pptx_path: pathlib.Path,
    facts_data: dict[str, Any] | None = None,
    *,
    academic_check: bool = False,
) -> list[dict[str, Any]]:
    """执行跨页事实一致性、统计值重算校验、试次总数核验、数据性质红线与越界表述审计。"""
    issues: list[dict[str, Any]] = []
    slides = _extract_slide_texts_and_notes(pptx_path)
    study = (facts_data or {}).get("study", {})
    locked = (facts_data or {}).get("locked_metrics", {})

    expected_n = study.get("sample_size")
    expected_total_trials = study.get("total_trials")
    if expected_total_trials is None and study.get("sample_size") and study.get("class_count") and study.get("trials_per_class"):
        expected_total_trials = int(study["sample_size"]) * int(study["class_count"]) * int(study["trials_per_class"])
    deck_data_nature = str(study.get("data_nature", "")).lower()
    delta_unit = str(study.get("delta_unit", "")).lower()
    subj_sig_tested = bool(locked.get("subject_level_significance_tested", False))

    seen_sample_sizes: dict[int, list[int]] = {}
    deck_has_simulated = deck_data_nature in ("simulated", "schematic")

    for rec in slides:
        page = rec["page"]
        s_txt = rec["slide_text"]
        n_txt = rec["notes_text"]
        # 剔除内嵌 JSON 块，只对人类可读备注做自然语言宣称检查
        clean_notes = EMBED_DATA_RE.sub("", n_txt)
        combined_text = f"{s_txt}\n{clean_notes}"

        # 收集样本量用于跨页一致性核查（忽略 JSON 内部）
        for m in re.finditer(r"(?:\bn\s*=\s*(\d+)|(\d+)\s*名(?:模拟)?被试)", s_txt, re.I):
            val = int(m.group(1) or m.group(2))
            if 2 <= val <= 100000:
                seen_sample_sizes.setdefault(val, []).append(page)

        # 检查 1 & 2：底层图表数据重算核验
        for payload in rec["payloads"]:
            for p_nature, spec in _iter_sub_specs(payload):
                if p_nature.startswith(("simulated", "schematic")):
                    deck_has_simulated = True
                ft = spec.get("figure_type", "")

                if ft == "paired_scatter" and "before" in spec and "after" in spec:
                    ps = compute_paired_stats(spec["before"], spec["after"])
                    # 同时核验幻灯片文本与图内标注 stat_text（防止错的效应量只画进位图逃逸审计）
                    check_scope = f"{s_txt}\n{spec.get('stat_text', '')}"
                    seen_d_claims: set[tuple[str, float]] = set()
                    # 校验 Cohen's d / d_z
                    for dm in re.finditer(r"(?:Cohen'?s\s*)?(d_z|d)\s*=\s*(\d+(?:\.\d+)?)", check_scope, re.I):
                        sym, raw_val = dm.group(1).lower(), float(dm.group(2))
                        if (sym, raw_val) in seen_d_claims:
                            continue
                        seen_d_claims.add((sym, raw_val))
                        if sym == "d_z":
                            if abs(raw_val - ps["cohens_dz"]) > 0.05:
                                issues.append(_mk_issue(
                                    page, "paired_scatter", "EVIDENCE_STAT_MISMATCH", "hard_error",
                                    raw_val, ps["cohens_dz"], "USE_EVIDENCE_ENGINE_STATS",
                                    f"Slide {page} claims d_z = {raw_val}, but recomputed paired d_z = {ps['cohens_dz']}.",
                                ))
                        else:
                            if abs(raw_val - ps["cohens_dz"]) > 0.05 and abs(raw_val - ps["cohens_dav"]) > 0.05:
                                issues.append(_mk_issue(
                                    page, "paired_scatter", "EVIDENCE_STAT_MISMATCH", "hard_error",
                                    raw_val, ps["cohens_dz"], "USE_EVIDENCE_ENGINE_STATS",
                                    f"Slide {page} claims Cohen's d = {raw_val}, but recomputed d_z = {ps['cohens_dz']} (d_av = {ps['cohens_dav']}).",
                                ))

                    # 校验提升人数比例
                    for cm in re.finditer(r"(\d+)\s*名(?:模拟)?被试中有\s*(\d+)\s*名", s_txt):
                        denom, numer = int(cm.group(1)), int(cm.group(2))
                        if (numer, denom) != (ps["improved_count"], ps["n"]):
                            issues.append(_mk_issue(
                                page, "paired_scatter", "EVIDENCE_STAT_MISMATCH", "hard_error",
                                f"{numer}/{denom}", f"{ps['improved_count']}/{ps['n']}", "USE_EVIDENCE_ENGINE_STATS",
                                f"Slide {page} claims {numer}/{denom} improved, recomputed {ps['improved_count']}/{ps['n']}.",
                            ))

                    # 校验中位数提升 / 差值宣称
                    for mm in re.finditer(r"(个体[^，。；\n]{0,6}中位(?:提升|增幅)|中位(?:数)?(?:提升|增幅|上升)|两组中位数(?:之)?差(?:值)?)\s*[:：]?\s*[+\-]?(\d+(?:\.\d+)?)", s_txt):
                        phrase, raw_val = mm.group(1), float(mm.group(2))
                        if "两组中位数" in phrase:
                            target = abs(ps["diff_of_medians"])
                            if abs(raw_val - target) > 0.12:
                                issues.append(_mk_issue(
                                    page, "paired_scatter", "EVIDENCE_STAT_MISMATCH", "hard_error",
                                    raw_val, target, "USE_DIFF_OF_MEDIANS",
                                    f"Slide {page} claims '{phrase} {raw_val}', recomputed |diff_of_medians| = {target:.2f}.",
                                ))
                        else:
                            if abs(raw_val - abs(ps["median_of_diffs"])) > 0.12:
                                issues.append(_mk_issue(
                                    page, "paired_scatter", "EVIDENCE_STAT_MISMATCH", "hard_error",
                                    raw_val, abs(ps["median_of_diffs"]), "USE_MEDIAN_OF_DIFFS",
                                    f"Slide {page} claims '{phrase} {raw_val}', recomputed median_of_diffs = {ps['median_of_diffs']:.2f} (diff_of_medians = {ps['diff_of_medians']:.2f}).",
                                ))

                    # 校验 Wilcoxon p 值宣称量级（同步核验图内 stat_text）
                    pm = re.search(r"Wilcoxon\s*p\s*([<≤=])\s*(0?\.\d+)", check_scope, re.I)
                    if pm:
                        op, p_claimed = pm.group(1), float(pm.group(2))
                        if op in ("<", "≤") and ps["wilcoxon_p"] > p_claimed + 1e-6:
                            issues.append(_mk_issue(
                                page, "paired_scatter", "EVIDENCE_STAT_MISMATCH", "hard_error",
                                f"p {op} {p_claimed}", f"p = {ps['wilcoxon_p']:.4f}", "USE_EXACT_WILCOXON_P",
                                f"Slide {page} claims Wilcoxon p {op} {p_claimed}, recomputed p = {ps['wilcoxon_p']:.4f}.",
                            ))

                elif ft == "confusion_matrix" and "matrix" in spec and "classes" in spec:
                    cm_stats = compute_confusion_metrics(spec["matrix"], spec["classes"], scope="single_subject_representative")
                    for fm in re.finditer(r"(?:Macro[-\s]*F1|宏平均\s*F1)\s*[=≈:：]\s*(\d+\.\d+)", s_txt, re.I):
                        raw_str = fm.group(1)
                        dec = len(raw_str.split(".")[1])
                        expected_rounded = round(cm_stats["macro_f1"], dec)
                        if abs(float(raw_str) - expected_rounded) > (0.5 * (10 ** -dec) + 1e-9):
                            issues.append(_mk_issue(
                                page, "confusion_matrix", "EVIDENCE_STAT_MISMATCH", "hard_error",
                                raw_str, f"{cm_stats['macro_f1']:.{dec}f}", "USE_EXACT_MACRO_F1",
                                f"Slide {page} claims Macro-F1 = {raw_str}, recomputed exact Macro-F1 = {cm_stats['macro_f1']:.4f} (rounds to {cm_stats['macro_f1']:.{dec}f}).",
                            ))

                    # 检查试次总数是否与全局事实表冲突（未声明单被试/平均口径时判硬错误！）
                    if expected_total_trials is not None and cm_stats["matrix_total"] != int(expected_total_trials):
                        disclosed_non_pooled = bool(re.search(r"(单被试|被试平均|代表性被试|平均矩阵|per[-\s]?subject|single[-\s]?subject)", s_txt, re.I))
                        if not disclosed_non_pooled:
                            issues.append(_mk_issue(
                                page, "confusion_matrix", "EVIDENCE_TRIAL_COUNT_MISMATCH", "hard_error",
                                cm_stats["matrix_total"], int(expected_total_trials), "DISCLOSE_OR_POOL_MATRIX_TRIALS",
                                f"Confusion matrix sums to {cm_stats['matrix_total']} trials, expected pooled total {int(expected_total_trials)} without per-subject disclosure.",
                            ))

                elif ft == "ablation_comparison" and "variants" in spec:
                    ab_stats = compute_ablation_metrics(spec["variants"])
                    valid_deltas = {round(float(v["mean"]) - ab_stats["full_mean"], 1) for v in spec["variants"] if not v.get("is_full")}
                    for dm in re.finditer(r"([\-−]\d+\.\d+)\s*(?:%|个百分点|pp)", rec["title"]):
                        val = float(dm.group(1).replace("−", "-"))
                        if valid_deltas and all(abs(val - vd) > 0.12 for vd in valid_deltas):
                            issues.append(_mk_issue(
                                page, "ablation_comparison", "EVIDENCE_STAT_MISMATCH", "hard_error",
                                val, sorted(valid_deltas), "USE_ABLATION_DERIVED_DELTA",
                                f"Slide {page} title claims drop {val}, not matching computed ablation deltas {sorted(valid_deltas)}.",
                            ))

        # 检查 4：百分点 vs % 混用提示
        if delta_unit == "percentage_points" or re.search(r"(准确率|命中率|中位数|F1)", s_txt):
            for pm in re.finditer(r"(?:准确率|命中率|中位数)[^。；\n]{0,14}(?:增幅|提升|上升|跌落|下降)\s*[+\-−]?\d+(?:\.\d+)?%", s_txt):
                issues.append(_mk_issue(
                    page, "unit_consistency", "EVIDENCE_PERCENT_VS_PP_AMBIGUITY", "advisory",
                    pm.group(0), "使用“个百分点”或 pp", "REPLACE_PERCENT_WITH_PP",
                    f"Slide {page} expresses an absolute accuracy change using '%': '{pm.group(0)}'. Prefer '个百分点' or 'pp'.",
                ))

        # 检查 5：模拟数据被宣称为真实临床/实测证实（排除否定/未来计划语境）
        if deck_has_simulated:
            for m in re.finditer(r"(临床实测|真实患者实测|真实被试实验证实|实测结果证实|临床验证证实)", combined_text):
                start = max(0, m.start() - 12)
                ctx = combined_text[start:m.end() + 8]
                if re.search(r"(非|未|尚未|并非|不代表|复现|计划|待)", ctx):
                    continue
                issues.append(_mk_issue(
                    page, "data_nature", "EVIDENCE_DATA_NATURE_VIOLATION", "hard_error",
                    m.group(0), "simulated/schematic disclosure", "ALIGN_CLAIM_WITH_DATA_NATURE",
                    f"Slide {page} (simulated/schematic deck) contains empirical claim '{m.group(0)}'.",
                ))

        # 检查 6：缺乏逐被试显著性检验却宣称“N 名被试显著提升”
        if not subj_sig_tested:
            for m in re.finditer(r"(\d+)\s*名(?:模拟)?(?:被试|患者|受试者|个体)[^，。；\n]{0,6}显著(?:提升|上升|改善|优于)", combined_text):
                issues.append(_mk_issue(
                    page, "statistical_claim", "EVIDENCE_OVERCLAIM_LANGUAGE",
                    "hard_error" if academic_check else "advisory",
                    m.group(0), "group-level Wilcoxon only; say '准确率上升'", "CALIBRATE_SUBJECT_LEVEL_CLAIM",
                    f"Slide {page} claims '{m.group(0)}' without subject-level significance testing.",
                ))

        for m in re.finditer(r"(全面超越所有|彻底解决了|100%\s*消除)", combined_text):
            issues.append(_mk_issue(
                page, "statistical_claim", "EVIDENCE_OVERCLAIM_LANGUAGE", "advisory",
                m.group(0), "scoped scientific wording", "NARROW_CLAIM_SCOPE",
                f"Slide {page} uses uncalibrated absolute wording '{m.group(0)}'.",
            ))

    # 检查 3：跨页样本量冲突（与 facts.json 或其他页冲突）
    if expected_n is not None:
        exp_n_int = int(expected_n)
        for found_n, pages in sorted(seen_sample_sizes.items()):
            if found_n != exp_n_int:
                issues.append(_mk_issue(
                    pages[0], "facts_consistency", "EVIDENCE_CROSS_SLIDE_CONFLICT", "hard_error",
                    f"n={found_n} (pages {sorted(set(pages))})", f"facts.json sample_size={exp_n_int}",
                    "SYNC_SAMPLE_SIZE_FROM_FACTS",
                    f"Sample size n={found_n} on page(s) {sorted(set(pages))} conflicts with facts.json sample_size={exp_n_int}.",
                ))
    elif len(seen_sample_sizes) > 1:
        conflict_desc = {f"n={k}": sorted(set(v)) for k, v in sorted(seen_sample_sizes.items())}
        first_p = min(p for ps in seen_sample_sizes.values() for p in ps)
        issues.append(_mk_issue(
            first_p, "facts_consistency", "EVIDENCE_CROSS_SLIDE_CONFLICT", "hard_error",
            conflict_desc, "single consistent sample size across slides", "SYNC_SAMPLE_SIZE_FROM_FACTS",
            f"Multiple conflicting sample sizes found across slides: {conflict_desc}.",
        ))

    # 若 facts.json 锁定了 paired_stats，复查总结/结尾页引用的中位提升数值是否一致
    ps_locked = locked.get("paired_stats")
    if isinstance(ps_locked, dict) and "median_of_diffs" in ps_locked:
        true_md = abs(float(ps_locked["median_of_diffs"]))
        true_dm = abs(float(ps_locked.get("diff_of_medians", true_md)))
        for rec in slides:
            if rec["slide_type"] != "closing":
                continue
            for mm in re.finditer(r"(个体[^，。；\n]{0,6}中位(?:提升|增幅)|中位(?:数)?(?:提升|增幅|上升)|两组中位数(?:之)?差(?:值)?)\s*[:：]?\s*[+\-]?(\d+(?:\.\d+)?)", rec["slide_text"]):
                phrase, val = mm.group(1), float(mm.group(2))
                expect = true_dm if "两组中位数" in phrase else true_md
                if abs(val - expect) > 0.12:
                    issues.append(_mk_issue(
                        rec["page"], "closing_consistency", "EVIDENCE_CROSS_SLIDE_CONFLICT", "hard_error",
                        val, round(expect, 2), "SYNC_CLOSING_FROM_FACTS",
                        f"Closing slide {rec['page']} claims '{phrase} {val}', conflicting with locked facts ({expect:.2f}).",
                    ))

    return issues


def main() -> int:
    import argparse

    parser = argparse.ArgumentParser(description="Single-source evidence & statistics engine for lucid-pptx v3.4.")
    parser.add_argument("pptx_path", help="Path to .pptx to audit")
    parser.add_argument("--facts", default="", help="Optional facts.json path")
    parser.add_argument("--academic-check", action="store_true")
    args = parser.parse_args()
    facts = json.loads(pathlib.Path(args.facts).read_text(encoding="utf-8")) if args.facts and pathlib.Path(args.facts).is_file() else None
    found = audit_pptx_evidence(pathlib.Path(args.pptx_path), facts, academic_check=args.academic_check)
    hard = [x for x in found if x["severity"] == "hard_error"]
    print(json.dumps({"status": "PASS" if not hard else "FAIL", "hard_error_count": len(hard), "issues": found}, ensure_ascii=False, indent=2))
    return 0 if not hard else 1


if __name__ == "__main__":
    raise SystemExit(main())
