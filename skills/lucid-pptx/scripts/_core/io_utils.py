# -*- coding: utf-8 -*-
"""Workspace IO, SHA-256 asset-aware fingerprinting, and slide registry helpers."""

from __future__ import annotations

import hashlib
import json
import pathlib
import re
from typing import Any

ASSET_REF_RE = re.compile(
    r"""['"]([^'"\r\n]+?\.(?:png|jpg|jpeg|webp|bmp|gif|svg|csv|tsv|json|npy|npz))['"]""",
    re.IGNORECASE,
)
_EXCLUDED_AUTO_DEPS = {
    "theme.json", "facts.json", "manifest.json", "deck_meta.json",
    "custom_style.json", "source_map.json", "template_map.json",
}


def read_json(path: pathlib.Path) -> dict[str, Any]:
    return json.loads(path.read_text(encoding="utf-8-sig"))


def write_json(path: pathlib.Path, data: Any) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def file_sha256(p: pathlib.Path | None) -> str:
    if p is None or not p.is_file():
        return ""
    return hashlib.sha256(p.read_bytes()).hexdigest()


def parse_int_list(raw: str) -> list[int]:
    return sorted({int(x.strip()) for x in str(raw).split(",") if x.strip()})


def load_manifest(ws: pathlib.Path) -> dict[str, Any] | None:
    mp = ws / "manifest.json"
    return read_json(mp) if mp.is_file() else None


def scan_slide_scripts(ws: pathlib.Path) -> list[tuple[int, pathlib.Path]]:
    slides_dir = ws / "slides"
    items: list[tuple[int, pathlib.Path]] = []
    if not slides_dir.is_dir():
        return items
    for p in slides_dir.glob("slide_*.py"):
        m = re.match(r"^slide_(\d+)\.py$", p.name)
        if m:
            items.append((int(m.group(1)), p))
    return sorted(items, key=lambda x: x[0])


def collect_script_asset_deps(ws: pathlib.Path, script_path: pathlib.Path | None) -> list[pathlib.Path]:
    if script_path is None or not script_path.is_file():
        return []
    try:
        src = script_path.read_text(encoding="utf-8-sig", errors="replace")
    except Exception:
        return []
    seen: set[pathlib.Path] = set()
    deps: list[pathlib.Path] = []
    for m in ASSET_REF_RE.finditer(src):
        raw = m.group(1).strip()
        if not raw or raw.startswith(("http://", "https://")):
            continue
        p = pathlib.Path(raw)
        cands = [p] if p.is_absolute() else [(ws / p), (script_path.parent / p)]
        for cand in cands:
            try:
                rc = cand.resolve()
            except Exception:
                continue
            if rc.is_file() and rc.name.lower() not in _EXCLUDED_AUTO_DEPS and rc not in seen:
                seen.add(rc)
                deps.append(rc)
                break
    return sorted(deps, key=lambda x: str(x).lower())


def compute_page_input_hash(ws: pathlib.Path, script_path: pathlib.Path | None, extra_bytes: bytes = b"") -> str:
    h = hashlib.sha256()
    if script_path is not None and script_path.is_file():
        h.update(b"SCRIPT:")
        h.update(script_path.read_bytes())
    else:
        h.update(b"SCRIPT:<MISSING>")
    for dep_name in ("theme.json", "facts.json"):
        dp = ws / dep_name
        h.update(f"\n{dep_name}:".encode("utf-8"))
        h.update(dp.read_bytes() if dp.is_file() else b"<NONE>")
    for ap in collect_script_asset_deps(ws, script_path):
        try:
            rel_lbl = str(ap.relative_to(ws)).replace("\\", "/")
        except ValueError:
            rel_lbl = str(ap)
        h.update(f"\nASSET:{rel_lbl}:".encode("utf-8"))
        h.update(ap.read_bytes())
    if extra_bytes:
        h.update(b"\nEXTRA:")
        h.update(extra_bytes)
    return h.hexdigest()


def resolve_slide_registry(
    ws: pathlib.Path,
    meta: dict[str, Any],
    manifest: dict[str, Any] | None,
) -> list[dict[str, Any]]:
    if manifest and manifest.get("slides"):
        return [
            {
                "slide_id": str(s.get("slide_id") or f"s{int(s['page']):02d}"),
                "page": int(s["page"]),
                "script": str(s.get("script", "")),
                "title": str(s.get("title", "")),
            }
            for s in sorted(manifest["slides"], key=lambda x: int(x["page"]))
        ]
    reg = meta.get("slide_registry")
    if isinstance(reg, list) and reg:
        return sorted(
            [
                {
                    "slide_id": str(e.get("slide_id") or f"s{int(e['page']):02d}"),
                    "page": int(e["page"]),
                    "script": str(e.get("script", "")),
                    "title": str(e.get("title", "")),
                }
                for e in reg
            ],
            key=lambda x: x["page"],
        )
    return [
        {"slide_id": f"s{p:02d}", "page": p, "script": f"slides/slide_{p:02d}.py", "title": ""}
        for p, _ in scan_slide_scripts(ws)
    ]


def page_to_entry(reg: list[dict[str, Any]], page: int) -> dict[str, Any] | None:
    return next((e for e in reg if int(e["page"]) == int(page)), None)


def sid_to_entry(reg: list[dict[str, Any]], slide_id: str) -> dict[str, Any] | None:
    return next((e for e in reg if str(e["slide_id"]) == str(slide_id)), None)


def derive_task_profile(
    *,
    task_type: str,
    style: str,
    execution_mode: str,
    has_template: bool,
    has_source_pptx: bool,
    operation_override: str = "",
    content_source: str = "",
    design_source: str = "",
    scope: str = "",
    preserve_outline: bool = False,
    no_restructure: bool = False,
    target_pages: list[int] | None = None,
    allowed_pages: list[int] | None = None,
    allow_delete: bool | None = None,
) -> tuple[dict[str, Any], dict[str, Any]]:
    if operation_override:
        operation = operation_override
    elif task_type == "plan" or scope == "outline_only":
        operation = "plan"
    elif task_type == "revise" or (has_source_pptx and task_type == "create" and not has_template):
        operation = "revise"
    else:
        operation = "create"

    c_src = content_source or (
        "existing_deck" if has_source_pptx else ("document" if task_type == "transform" else "scratch")
    )
    d_src = design_source or (
        "existing_deck"
        if (has_source_pptx and not has_template)
        else ("template" if (has_template or task_type == "template") else ("custom" if style == "custom" else "preset"))
    )
    sc = scope or (
        "outline_only" if operation == "plan" else ("selected_slides" if operation == "revise" else "full_deck")
    )
    deliverables = (
        ["outline"]
        if operation == "plan"
        else (["revised_pptx", "diff_report"] if operation == "revise" else ["outline", "storyboard", "pptx"])
    )
    profile = {
        "operation": operation,
        "content_source": c_src,
        "design_source": d_src,
        "execution_mode": execution_mode,
        "scope": sc,
        "deliverables": deliverables,
    }
    t_pages = list(target_pages or [])
    a_pages = list(allowed_pages) if allowed_pages else list(t_pages)
    constraints = {
        "preserve_outline": bool(preserve_outline),
        "inherit_template": bool(has_template or task_type == "template"),
        "allow_restructure": not bool(no_restructure or preserve_outline),
        "allow_delete": (False if a_pages else True) if allow_delete is None else bool(allow_delete),
        "resume_workspace": task_type == "resume",
        "target_pages": t_pages,
        "allowed_pages": a_pages,
        "allowed_slide_ids": [],
    }
    return profile, constraints
