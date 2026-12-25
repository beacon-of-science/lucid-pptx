#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# /// script
# requires-python = ">=3.10"
# dependencies = [
#   "python-pptx>=1.0.2",
#   "lxml>=5.0.0",
# ]
# ///
"""
inspect_template.py — 嗅探 .pptx / .potx 母版布局、占位符与主题色，并提供多维（内容/几何/样式）diff 引擎。

原生攻克 python-pptx 直接打开 .potx 时因 Content-Type 为
presentationml.template.main+xml 而报错的问题（内存重标，不改动原文件）。
"""

from __future__ import annotations

import argparse
import hashlib
import io
import json
import pathlib
import sys
import zipfile
from typing import Any

from lxml import etree
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.oxml.ns import qn

EMU_PER_PT = 12700.0
TEMPLATE_CT = "application/vnd.openxmlformats-officedocument.presentationml.template.main+xml"
PRES_CT = "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"


def open_presentation_or_template(path: pathlib.Path) -> Presentation:
    """无损打开 .pptx 或 .potx 文件（内存重写 [Content_Types].xml 中的 template main 类型）。"""
    if not path.is_file():
        raise FileNotFoundError(f"Template/presentation not found: {path}")
    raw = path.read_bytes()
    with zipfile.ZipFile(io.BytesIO(raw), "r") as zin:
        ct_xml = zin.read("[Content_Types].xml").decode("utf-8", errors="replace")
        if TEMPLATE_CT not in ct_xml:
            return Presentation(io.BytesIO(raw))
        patched_ct = ct_xml.replace(TEMPLATE_CT, PRES_CT).encode("utf-8")
        out_buf = io.BytesIO()
        with zipfile.ZipFile(out_buf, "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = patched_ct if item.filename == "[Content_Types].xml" else zin.read(item.filename)
                zout.writestr(item, data)
        out_buf.seek(0)
        return Presentation(out_buf)


def extract_theme_colors(path: pathlib.Path) -> dict[str, str]:
    """尝试从 ppt/theme/theme1.xml 提取主题色板（hex）。"""
    colors: dict[str, str] = {}
    with zipfile.ZipFile(path, "r") as zf:
        theme_names = sorted(n for n in zf.namelist() if n.startswith("ppt/theme/theme") and n.endswith(".xml"))
        if not theme_names:
            return colors
        root = etree.fromstring(zf.read(theme_names[0]))
        clr_scheme = root.find(f".//{{{A_NS}}}clrScheme")
        if clr_scheme is None:
            return colors
        for child in clr_scheme:
            tag = etree.QName(child).localname
            srgb = child.find(f"{{{A_NS}}}srgbClr")
            sys_clr = child.find(f"{{{A_NS}}}sysClr")
            if srgb is not None and srgb.get("val"):
                colors[tag] = "#" + srgb.get("val").upper()
            elif sys_clr is not None and sys_clr.get("lastClr"):
                colors[tag] = "#" + sys_clr.get("lastClr").upper()
    return colors


def parse_cSld_lucid_meta(slide: Any) -> dict[str, str]:
    """解析幻灯片 <p:cSld name="lucid:id=...;page=...;type=...;rhythm=..."> 元数据。"""
    cSld = slide._element.find(qn("p:cSld"))
    if cSld is None:
        return {}
    raw = cSld.get("name", "") or ""
    if not raw.startswith("lucid:"):
        return {}
    out: dict[str, str] = {}
    for part in raw[len("lucid:"):].split(";"):
        if "=" in part:
            k, v = part.split("=", 1)
            out[k.strip()] = v.strip()
    return out


def _slide_xml_id_map(prs: Presentation) -> dict[int, str]:
    mapping: dict[int, str] = {}
    for idx, el in enumerate(prs.slides._sldIdLst, start=1):
        val = el.get("id")
        if val:
            mapping[idx] = str(val)
    return mapping


def _inventory_existing_slides(prs: Presentation) -> list[dict[str, Any]]:
    inventory: list[dict[str, Any]] = []
    xml_ids = _slide_xml_id_map(prs)
    used_ids: set[str] = set()
    for idx, slide in enumerate(prs.slides, start=1):
        lmeta = parse_cSld_lucid_meta(slide)
        if lmeta.get("id"):
            sid = lmeta["id"]
        else:
            xid = xml_ids.get(idx, "")
            sid = f"orig_s{idx:02d}_{xid}" if xid else f"orig_s{idx:02d}"
        if sid in used_ids:
            sid = f"{sid}_{idx}"
        used_ids.add(sid)

        title = ""
        texts: list[str] = []
        has_table = has_chart = has_pic = False
        for shp in slide.shapes:
            if shp.has_table:
                has_table = True
            if shp.has_chart:
                has_chart = True
            if shp.shape_type == MSO_SHAPE_TYPE.PICTURE or etree.QName(shp._element).localname == "pic":
                has_pic = True
            if shp.has_text_frame:
                t = shp.text_frame.text.strip().replace("\n", " ")
                if t:
                    if not title and ("title" in shp.name.lower() or (shp.is_placeholder and shp.placeholder_format.idx == 0)):
                        title = t[:80]
                    texts.append(t)
        if not title and texts:
            title = texts[0][:60]
        inventory.append({
            "page": idx,
            "slide_id": sid,
            "layout_name": slide.slide_layout.name if slide.slide_layout else "",
            "title": title,
            "shape_count": len(slide.shapes),
            "has_table": has_table,
            "has_chart": has_chart,
            "has_picture": has_pic,
            "text_preview": " | ".join(texts)[:180],
        })
    return inventory


def _xml_fill_sig(el: Any) -> str:
    if el is None:
        return ""
    for tag in ("solidFill", "gradFill", "noFill", "pattFill", "blipFill"):
        node = el.find(qn(f"a:{tag}"))
        if node is not None:
            return etree.tostring(node, encoding="unicode")
    return ""


def _safe_color_hex(color_obj: Any) -> str | None:
    try:
        if color_obj is not None and color_obj.type is not None and color_obj.rgb is not None:
            return f"#{str(color_obj.rgb).upper()}"
    except Exception:
        pass
    return None


def _safe_fill_sig(shape_or_bg: Any) -> str:
    try:
        el = getattr(shape_or_bg, "_element", None)
        if el is not None:
            spPr = el.find(qn("p:spPr"))
            if spPr is not None:
                fs = _xml_fill_sig(spPr)
                if fs:
                    return hashlib.sha256(fs.encode("utf-8")).hexdigest()[:16]
        fill = shape_or_bg.fill
        ftype = str(fill.type) if fill.type is not None else "NONE"
        rgb = _safe_color_hex(getattr(fill, "fore_color", None))
        return f"{ftype}:{rgb or ''}"
    except Exception:
        return ""


def _safe_line_sig(shape: Any) -> str:
    try:
        el = shape._element
        spPr = el.find(qn("p:spPr"))
        if spPr is not None:
            ln = spPr.find(qn("a:ln"))
            if ln is not None:
                return hashlib.sha256(etree.tostring(ln, encoding="unicode").encode("utf-8")).hexdigest()[:16]
    except Exception:
        pass
    return ""


def _extract_bg_sig(slide: Any) -> str:
    try:
        cSld = slide._element.find(qn("p:cSld"))
        if cSld is not None:
            bg = cSld.find(qn("p:bg"))
            if bg is not None:
                return hashlib.sha256(etree.tostring(bg, encoding="unicode").encode("utf-8")).hexdigest()[:16]
    except Exception:
        pass
    return _safe_fill_sig(slide.background)


def _walk_shapes(shapes_container: Any, group_path: str = "") -> list[tuple[Any, int, str]]:
    """递归遍历普通形状与群组子形状，记录父 _spTree 中的 Z-order 索引与群组路径。"""
    out: list[tuple[Any, int, str]] = []
    try:
        sp_tree_els = list(shapes_container._spTree)
    except Exception:
        sp_tree_els = []
    for idx, sh in enumerate(shapes_container):
        z_idx = sp_tree_els.index(sh._element) if sh._element in sp_tree_els else idx
        out.append((sh, z_idx, group_path))
        try:
            if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
                sub_path = f"{group_path}/{sh.name}" if group_path else sh.name
                out.extend(_walk_shapes(sh.shapes, sub_path))
        except Exception:
            pass
    return out


def _sha256_json(obj: Any) -> str:
    return hashlib.sha256(json.dumps(obj, sort_keys=True, ensure_ascii=False).encode("utf-8")).hexdigest()


def _extract_slide_snapshot(slide: Any, page_idx: int) -> dict[str, Any]:
    lmeta = parse_cSld_lucid_meta(slide)
    stamped_id = lmeta.get("id") or None
    layout_name = slide.slide_layout.name if slide.slide_layout else ""
    bg_sig = _extract_bg_sig(slide)

    shapes_data: dict[str, dict[str, Any]] = {}
    name_counts: dict[str, int] = {}
    texts_summary: list[dict[str, Any]] = []
    pictures_summary: list[dict[str, Any]] = []
    charts_summary: list[dict[str, Any]] = []
    tables_summary: list[dict[str, Any]] = []

    for sh, z_idx, grp_path in _walk_shapes(slide.shapes):
        base_nm = f"{grp_path}/{sh.name}" if grp_path else (sh.name or "unnamed")
        occ = name_counts.get(base_nm, 0)
        name_counts[base_nm] = occ + 1
        key = base_nm if occ == 0 else f"{base_nm}#{occ}"

        try:
            box_emu = [
                int(sh.left) if sh.left is not None else 0,
                int(sh.top) if sh.top is not None else 0,
                int(sh.width) if sh.width is not None else 0,
                int(sh.height) if sh.height is not None else 0,
            ]
        except Exception:
            box_emu = [0, 0, 0, 0]
        try:
            rot = round(float(sh.rotation), 2) if sh.rotation is not None else 0.0
        except Exception:
            rot = 0.0
        stype_str = str(sh.shape_type).split(".")[-1].split(" ")[0] if getattr(sh, "shape_type", None) is not None else "UNKNOWN"

        geom = {
            "box_emu": box_emu,
            "rotation": rot,
            "z_index": z_idx,
            "group_path": grp_path,
            "shape_type": stype_str,
        }
        style_info: dict[str, Any] = {
            "fill_sig": _safe_fill_sig(sh),
            "line_sig": _safe_line_sig(sh),
        }
        content_info: dict[str, Any] = {}

        if sh.has_text_frame:
            paras_content = []
            paras_style = []
            for p in sh.text_frame.paragraphs:
                p_align = str(p.alignment) if p.alignment is not None else ""
                p_ls = round(float(p.line_spacing), 3) if isinstance(p.line_spacing, (int, float)) else str(p.line_spacing or "")
                runs_c = []
                runs_s = []
                for r in p.runs:
                    hl = ""
                    try:
                        if r.hyperlink and r.hyperlink.address:
                            hl = str(r.hyperlink.address)
                    except Exception:
                        hl = ""
                    runs_c.append({"text": r.text, "hyperlink": hl})
                    f_sz = round(float(r.font.size.pt), 2) if r.font.size is not None else None
                    runs_s.append({
                        "font_name": r.font.name or "",
                        "size_pt": f_sz,
                        "bold": bool(r.font.bold) if r.font.bold is not None else None,
                        "italic": bool(r.font.italic) if r.font.italic is not None else None,
                        "underline": bool(r.font.underline) if r.font.underline is not None else None,
                        "color_rgb": _safe_color_hex(r.font.color),
                    })
                paras_content.append({"text": p.text, "runs": runs_c})
                paras_style.append({"align": p_align, "line_spacing": p_ls, "runs": runs_s})
            content_info["text"] = sh.text_frame.text
            content_info["paragraphs"] = paras_content
            style_info["paragraphs"] = paras_style
            texts_summary.append({"key": key, "text": sh.text_frame.text, "style": paras_style})

        is_pic = (getattr(sh, "shape_type", None) == MSO_SHAPE_TYPE.PICTURE) or (etree.QName(sh._element).localname == "pic")
        if is_pic:
            try:
                blob_hash = hashlib.sha256(sh.image.blob).hexdigest()
            except Exception:
                blob_hash = ""
            try:
                crop = [round(float(sh.crop_left), 5), round(float(sh.crop_top), 5), round(float(sh.crop_right), 5), round(float(sh.crop_bottom), 5)]
            except Exception:
                crop = [0.0, 0.0, 0.0, 0.0]
            content_info["picture_sha256"] = blob_hash
            style_info["picture_crop"] = crop
            pictures_summary.append({"key": key, "sha256": blob_hash, "crop": crop, "geom": geom})

        if sh.has_chart:
            ch = sh.chart
            cats: list[str] = []
            try:
                cats = [str(c.label) for c in ch.plots[0].categories]
            except Exception:
                cats = []
            sers: list[dict[str, Any]] = []
            try:
                for ser in ch.series:
                    vals = [float(v) if v is not None else None for v in ser.values]
                    sers.append({"name": str(ser.name), "values": vals})
            except Exception:
                pass
            ch_obj = {
                "chart_type": str(ch.chart_type).split(".")[-1].split(" ")[0],
                "categories": cats,
                "series": sers,
            }
            content_info["chart"] = ch_obj
            charts_summary.append({"key": key, **ch_obj})

        if sh.has_table:
            rows_data = [[cell.text for cell in row.cells] for row in sh.table.rows]
            content_info["table_cells"] = rows_data
            tables_summary.append({"key": key, "cells": rows_data})

        shapes_data[key] = {
            "geometry": geom,
            "style": style_info,
            "content": content_info,
        }

    notes = ""
    if slide.has_notes_slide and slide.notes_slide.notes_text_frame is not None:
        notes = slide.notes_slide.notes_text_frame.text

    content_sig = _sha256_json({
        "shapes": {k: v["content"] for k, v in shapes_data.items()},
        "notes": notes,
    })
    layout_sig = _sha256_json({
        "shapes": {k: v["geometry"] for k, v in shapes_data.items()},
    })
    style_sig = _sha256_json({
        "layout_name": layout_name,
        "bg_sig": bg_sig,
        "shapes": {k: v["style"] for k, v in shapes_data.items()},
    })
    overall_sig = _sha256_json({"c": content_sig, "l": layout_sig, "s": style_sig})

    return {
        "page": page_idx,
        "slide_id": stamped_id,
        "layout_name": layout_name,
        "bg_sig": bg_sig,
        "content_sig": content_sig,
        "layout_sig": layout_sig,
        "style_sig": style_sig,
        "overall_sig": overall_sig,
        "shapes": shapes_data,
        "texts": texts_summary,
        "pictures": pictures_summary,
        "charts": charts_summary,
        "tables": tables_summary,
        "notes": notes,
    }


def snapshot_presentation(path: pathlib.Path) -> list[dict[str, Any]]:
    prs = open_presentation_or_template(path)
    return [_extract_slide_snapshot(sl, idx) for idx, sl in enumerate(prs.slides, start=1)]


def _diff_two_slides(b: dict[str, Any], a: dict[str, Any]) -> dict[str, Any]:
    b_sh, a_sh = b["shapes"], a["shapes"]
    all_keys = sorted(set(b_sh.keys()) | set(a_sh.keys()))

    text_updated: list[str] = []
    text_unchanged = 0
    geometry_updated: list[str] = []
    z_order_updated: list[str] = []
    style_updated: list[str] = []
    pics_changed: list[str] = []
    pics_unchanged = 0
    chs_changed: list[str] = []
    chs_unchanged = 0
    tbs_changed: list[str] = []
    tbs_unchanged = 0

    if b["bg_sig"] != a["bg_sig"]:
        style_updated.append("__slide_background__")
    if b["layout_name"] != a["layout_name"]:
        style_updated.append("__slide_layout__")

    for k in all_keys:
        bs, as_ = b_sh.get(k), a_sh.get(k)
        if bs is None:
            text_updated.append(f"+{k}") if "text" in as_["content"] else None
            geometry_updated.append(f"+{k}")
            if "picture_sha256" in as_["content"]:
                pics_changed.append(f"+{k}")
            if "chart" in as_["content"]:
                chs_changed.append(f"+{k}")
            if "table_cells" in as_["content"]:
                tbs_changed.append(f"+{k}")
            continue
        if as_ is None:
            text_updated.append(f"-{k}") if "text" in bs["content"] else None
            geometry_updated.append(f"-{k}")
            if "picture_sha256" in bs["content"]:
                pics_changed.append(f"-{k}")
            if "chart" in bs["content"]:
                chs_changed.append(f"-{k}")
            if "table_cells" in bs["content"]:
                tbs_changed.append(f"-{k}")
            continue

        bg, ag = bs["geometry"], as_["geometry"]
        if bg["box_emu"] != ag["box_emu"] or bg["rotation"] != ag["rotation"]:
            geometry_updated.append(k)
        if bg["z_index"] != ag["z_index"] or bg["group_path"] != ag["group_path"]:
            z_order_updated.append(k)
        if bs["style"] != as_["style"]:
            style_updated.append(k)

        bc, ac = bs["content"], as_["content"]
        if "text" in ac or "text" in bc:
            if bc.get("text") != ac.get("text") or bc.get("paragraphs") != ac.get("paragraphs"):
                text_updated.append(k)
            else:
                text_unchanged += 1
        if "picture_sha256" in ac or "picture_sha256" in bc:
            if (bc.get("picture_sha256") != ac.get("picture_sha256")) or (bs["style"].get("picture_crop") != as_["style"].get("picture_crop")):
                pics_changed.append(k)
            else:
                pics_unchanged += 1
        if "chart" in ac or "chart" in bc:
            if bc.get("chart") != ac.get("chart"):
                chs_changed.append(k)
            else:
                chs_unchanged += 1
        if "table_cells" in ac or "table_cells" in bc:
            if bc.get("table_cells") != ac.get("table_cells"):
                tbs_changed.append(k)
            else:
                tbs_unchanged += 1

    notes_changed = b["notes"] != a["notes"]
    content_modified = b["content_sig"] != a["content_sig"]
    layout_modified = b["layout_sig"] != a["layout_sig"]
    style_modified = b["style_sig"] != a["style_sig"]
    any_modified = b["overall_sig"] != a["overall_sig"]

    return {
        "slide_id": a.get("slide_id") or b.get("slide_id"),
        "before_page": b["page"],
        "after_page": a["page"],
        "any_modified": any_modified,
        "content_modified": content_modified,
        "layout_modified": layout_modified,
        "style_modified": style_modified,
        "text_updated": text_updated,
        "text_unchanged_count": text_unchanged,
        "geometry_updated": geometry_updated,
        "z_order_updated": z_order_updated,
        "style_updated": style_updated,
        "pictures_changed": pics_changed,
        "pictures_unchanged_count": pics_unchanged,
        "charts_changed": chs_changed,
        "charts_unchanged_count": chs_unchanged,
        "tables_changed": tbs_changed,
        "tables_unchanged_count": tbs_unchanged,
        "notes_changed": notes_changed,
    }


def diff_presentations(before_path: pathlib.Path, after_path: pathlib.Path) -> dict[str, Any]:
    """基于 slide_id 优先 + overall_sig 次之 + 页码兜底，输出内容/几何/样式多维差异报告。"""
    before = snapshot_presentation(before_path)
    after = snapshot_presentation(after_path)

    matched_b: set[int] = set()
    matched_a: set[int] = set()
    pairs: list[tuple[dict[str, Any], dict[str, Any]]] = []

    b_by_id = {b["slide_id"]: b for b in before if b.get("slide_id")}
    for a in after:
        sid = a.get("slide_id")
        if sid and sid in b_by_id and b_by_id[sid]["page"] not in matched_b:
            b = b_by_id[sid]
            pairs.append((b, a))
            matched_b.add(b["page"])
            matched_a.add(a["page"])

    rem_b_by_sig: dict[str, list[dict[str, Any]]] = {}
    for b in before:
        if b["page"] not in matched_b:
            rem_b_by_sig.setdefault(b["overall_sig"], []).append(b)
    for a in after:
        if a["page"] in matched_a:
            continue
        cands = rem_b_by_sig.get(a["overall_sig"], [])
        if cands:
            b = cands.pop(0)
            pairs.append((b, a))
            matched_b.add(b["page"])
            matched_a.add(a["page"])

    rem_b_by_pg = {b["page"]: b for b in before if b["page"] not in matched_b}
    for a in after:
        if a["page"] in matched_a:
            continue
        if a["page"] in rem_b_by_pg:
            b = rem_b_by_pg[a["page"]]
            pairs.append((b, a))
            matched_b.add(b["page"])
            matched_a.add(a["page"])

    unchanged_pages: list[int] = []
    modified_pages: list[int] = []
    moved_pages: list[dict[str, Any]] = []
    content_chg: list[int] = []
    layout_chg: list[int] = []
    style_chg: list[int] = []
    per_page: dict[str, Any] = {}

    for b, a in sorted(pairs, key=lambda x: x[1]["page"]):
        d = _diff_two_slides(b, a)
        per_page[str(a["page"])] = d
        if b["page"] != a["page"]:
            moved_pages.append({
                "slide_id": d["slide_id"],
                "from_page": b["page"],
                "to_page": a["page"],
                "content_modified": d["content_modified"],
                "layout_modified": d["layout_modified"],
                "style_modified": d["style_modified"],
            })
        if d["any_modified"]:
            modified_pages.append(a["page"])
            if d["content_modified"]:
                content_chg.append(a["page"])
            if d["layout_modified"]:
                layout_chg.append(a["page"])
            if d["style_modified"]:
                style_chg.append(a["page"])
        elif b["page"] == a["page"]:
            unchanged_pages.append(a["page"])

    removed_pages = [b["page"] for b in before if b["page"] not in matched_b]
    added_pages = [a["page"] for a in after if a["page"] not in matched_a]

    return {
        "before_file": str(before_path.resolve()),
        "after_file": str(after_path.resolve()),
        "before_pages": len(before),
        "after_pages": len(after),
        "unchanged_pages": sorted(unchanged_pages),
        "modified_pages": sorted(modified_pages),
        "moved_pages": moved_pages,
        "added_pages": sorted(added_pages),
        "removed_pages": sorted(removed_pages),
        "summary_by_dimension": {
            "content_changed_pages": sorted(content_chg),
            "layout_changed_pages": sorted(layout_chg),
            "style_changed_pages": sorted(style_chg),
        },
        "unchecked_attributes": [
            "animations",
            "slide_transitions",
            "3d_scene_props",
            "media_playback_settings",
        ],
        "per_page": per_page,
    }


def inspect_template(path: pathlib.Path, *, include_slides: bool = False) -> dict[str, Any]:
    prs = open_presentation_or_template(path)
    slide_w_pt = round(prs.slide_width / EMU_PER_PT, 2)
    slide_h_pt = round(prs.slide_height / EMU_PER_PT, 2)
    layouts: list[dict[str, Any]] = []
    for idx, layout in enumerate(prs.slide_layouts):
        phs: list[dict[str, Any]] = []
        for ph in layout.placeholders:
            ph_fmt = ph.placeholder_format
            phs.append({
                "idx": ph_fmt.idx,
                "name": ph.name,
                "type": str(ph_fmt.type).split(".")[-1].split(" ")[0],
                "x_pt": round(ph.left / EMU_PER_PT, 2) if ph.left is not None else None,
                "y_pt": round(ph.top / EMU_PER_PT, 2) if ph.top is not None else None,
                "w_pt": round(ph.width / EMU_PER_PT, 2) if ph.width is not None else None,
                "h_pt": round(ph.height / EMU_PER_PT, 2) if ph.height is not None else None,
            })
        layouts.append({
            "layout_index": idx,
            "layout_name": layout.name,
            "placeholder_count": len(phs),
            "placeholders": phs,
        })
    res: dict[str, Any] = {
        "file": str(path.resolve()),
        "slide_size_pt": {"w": slide_w_pt, "h": slide_h_pt},
        "slide_size_in": {"w": round(slide_w_pt / 72.0, 4), "h": round(slide_h_pt / 72.0, 4)},
        "existing_slides": len(prs.slides),
        "theme_colors": extract_theme_colors(path),
        "layouts": layouts,
    }
    if include_slides:
        res["slides_inventory"] = _inventory_existing_slides(prs)
    return res


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Inspect .pptx or .potx layouts, placeholders, theme colors, and optional slide inventory.")
    parser.add_argument("template_path", help="Path to .pptx or .potx file")
    parser.add_argument("--out", default="", help="Optional path to save JSON report")
    parser.add_argument("--include-slides", action="store_true", help="Include per-slide inventory for revising existing .pptx decks")
    args = parser.parse_args(argv)

    info = inspect_template(pathlib.Path(args.template_path), include_slides=args.include_slides)
    rendered = json.dumps(info, ensure_ascii=False, indent=2)
    if args.out:
        out_p = pathlib.Path(args.out)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        out_p.write_text(rendered, encoding="utf-8")
        print(f"INSPECTED: {out_p} (layouts={len(info['layouts'])})")
    else:
        print(rendered)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
