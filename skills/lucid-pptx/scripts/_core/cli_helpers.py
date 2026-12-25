#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Non-CLI presentation/IO helpers extracted from deck_cli.py to keep the entry CLI compact."""

from __future__ import annotations

import importlib.util
import io
import json
import pathlib
import zipfile
from typing import Any

from _core.io_utils import read_json, write_json
from inspect_template import extract_theme_colors, open_presentation_or_template
from lxml import etree
from lucid_kit import SLIDE_H_PT, SLIDE_W_PT
from palette_engine import (
    derive_authorized_auto_primary,
    extract_primary_from_image,
    is_neutral_gray,
)
from pptx import Presentation
from pptx.util import Pt


def sync_theme_accents_in_zip(pptx_path: pathlib.Path, theme: dict[str, Any]) -> None:
    palette = theme.get("series_palette", [])
    if not palette:
        return
    a_ns = "http://schemas.openxmlformats.org/drawingml/2006/main"
    raw = pptx_path.read_bytes()
    out_buf = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(raw), "r") as zin, zipfile.ZipFile(
        out_buf, "w", compression=zipfile.ZIP_DEFLATED
    ) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "ppt/theme/theme1.xml":
                root = etree.fromstring(data)
                clr = root.find(f".//{{{a_ns}}}clrScheme")
                if clr is not None:
                    for i in range(6):
                        el = clr.find(f"{{{a_ns}}}accent{i + 1}")
                        if el is not None:
                            for ch in list(el):
                                el.remove(ch)
                            srgb = etree.SubElement(el, f"{{{a_ns}}}srgbClr")
                            srgb.set("val", palette[i % len(palette)].lstrip("#").upper())
                data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
            zout.writestr(item, data)
    pptx_path.write_bytes(out_buf.getvalue())


def load_page_module(script_path: pathlib.Path) -> Any:
    spec = importlib.util.spec_from_file_location(f"lucid_page_{script_path.stem}", str(script_path))
    if spec is None or spec.loader is None:
        raise RuntimeError(f"Cannot load slide module: {script_path}")
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    if not hasattr(mod, "build") or not callable(mod.build):
        raise AttributeError(
            f"Slide script '{script_path.name}' must define callable build(s: SlideCanvas) -> None"
        )
    return mod


def new_prs(meta: dict[str, Any]) -> tuple[Presentation, bool]:
    tpl = meta.get("template_path")
    if tpl:
        prs = open_presentation_or_template(pathlib.Path(tpl))
        while len(prs.slides) > 0:
            rId = prs.slides._sldIdLst[0].rId
            prs.part.drop_rel(rId)
            del prs.slides._sldIdLst[0]
        return prs, True
    prs = Presentation()
    prs.slide_width = Pt(SLIDE_W_PT)
    prs.slide_height = Pt(SLIDE_H_PT)
    return prs, False


def resolve_color_choice(
    *,
    primary: str,
    from_image: str,
    template_path: pathlib.Path | None,
    allow_auto_color: bool,
    auto_topic: str,
    style: str,
) -> tuple[str | None, str, str]:
    if primary.strip():
        return primary.strip(), "user_specified", "用户显式指定主色"
    if from_image.strip():
        extracted = extract_primary_from_image(pathlib.Path(from_image).resolve(), fallback=None)
        if extracted:
            return extracted, "image_extracted", f"从参考图 {pathlib.Path(from_image).name} 提取主导色相"
    if template_path is not None and template_path.is_file():
        t_colors = extract_theme_colors(template_path)
        for key in ("accent1", "dk2", "accent2"):
            cand = t_colors.get(key, "")
            if cand and not is_neutral_gray(cand):
                return cand, "template_inherited", f"从母版 {template_path.name} 主题色 {key} 无损继承"
    if allow_auto_color:
        auto_hex, rationale = derive_authorized_auto_primary(auto_topic, style)
        return auto_hex, "authorized_auto", rationale
    return None, "", ""


def load_style_overrides(raw: str, ws: pathlib.Path) -> dict[str, Any] | None:
    if not raw.strip():
        default_f = ws / "custom_style.json"
        return read_json(default_f) if default_f.is_file() else None
    sp = pathlib.Path(raw)
    data = json.loads(sp.read_text(encoding="utf-8-sig") if sp.is_file() else raw)
    write_json(ws / "custom_style.json", data)
    return data


def load_patch_spec(raw: str) -> dict[str, Any]:
    if not raw.strip():
        return {}
    pp = pathlib.Path(raw)
    txt = pp.read_text(encoding="utf-8-sig") if pp.is_file() else raw
    parsed = json.loads(txt)
    return {"edits": parsed} if isinstance(parsed, list) else parsed
