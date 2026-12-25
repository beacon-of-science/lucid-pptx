#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
render_qa.py — 会话安全真机渲染校验与 Contact Sheet 总览生成器（纯标准库核心 + 可选 Pillow 拼图）。

返回状态严格区分：
  - RENDER_OK             渲染成功
  - RENDER_FAILED         检测到渲染器但导出失败
  - SKIPPED_NO_RENDERER   本机无可用 PowerPoint COM / LibreOffice 或指定 --renderer none
  - ERROR_FILE_NOT_FOUND  输入 .pptx 不存在

单页渲染（--page K --out-file <dst>）强制先写入独立临时目录，再原子替换目标文件，
绝不覆盖 renders/slide_01.png 等已有预览！
"""

from __future__ import annotations

import argparse
import json
import os
import pathlib
import shutil
import subprocess
import tempfile
from typing import Any


def _has_powerpoint_com() -> bool:
    if os.name != "nt":
        return False
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, "PowerPoint.Application"):
            return True
    except OSError:
        return False


def _find_libreoffice() -> str | None:
    cands = [
        shutil.which("soffice"),
        shutil.which("soffice.exe"),
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        "/usr/bin/soffice",
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
    ]
    for c in cands:
        if c and pathlib.Path(c).is_file():
            return str(pathlib.Path(c).resolve())
    return None


def _export_via_powerpoint_com(
    pptx_path: pathlib.Path, out_dir: pathlib.Path, width: int, height: int, page: int | None = None
) -> list[str]:
    out_dir.mkdir(parents=True, exist_ok=True)
    if page is None:
        for old in out_dir.glob("slide_*.png"):
            old.unlink()

    p_esc = str(pptx_path.resolve()).replace("'", "''")
    d_esc = str(out_dir.resolve()).replace("'", "''")

    if page is not None:
        export_block = f"""
    if ({page} -lt 1 -or {page} -gt $count) {{ throw "Page {page} out of range (1..$count)" }}
    $outPng = Join-Path '{d_esc}' ('slide_{{0:D2}}.png' -f {page})
    $pres.Slides.Item({page}).Export($outPng, 'PNG', {width}, {height})
    Write-Output "EXPORTED_COUNT=1"
"""
    else:
        export_block = f"""
    for ($i = 1; $i -le $count; $i++) {{
        $outPng = Join-Path '{d_esc}' ('slide_{{0:D2}}.png' -f $i)
        $pres.Slides.Item($i).Export($outPng, 'PNG', {width}, {height})
    }}
    Write-Output "EXPORTED_COUNT=$count"
"""

    ps_script = f"""
$ErrorActionPreference = 'Stop'
$hadRunning = @(Get-Process -Name POWERPNT -ErrorAction SilentlyContinue).Count -gt 0
$app = $null
$pres = $null
try {{
    $app = New-Object -ComObject PowerPoint.Application
    $pres = $app.Presentations.Open('{p_esc}', -1, 0, 0)
    $count = $pres.Slides.Count
{export_block}
}} finally {{
    if ($null -ne $pres) {{
        try {{ $pres.Close() }} catch {{}}
    }}
    if (($null -ne $app) -and (-not $hadRunning)) {{
        try {{
            if ($app.Presentations.Count -eq 0) {{ $app.Quit() }}
        }} catch {{}}
    }}
    if ($null -ne $pres) {{ [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($pres) }}
    if ($null -ne $app) {{ [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($app) }}
}}
"""
    proc = subprocess.run(
        ["powershell", "-NoProfile", "-NonInteractive", "-Command", ps_script],
        capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=120,
    )
    if proc.returncode != 0:
        raise RuntimeError(f"PowerPoint COM failed (rc={proc.returncode}): {proc.stderr.strip() or proc.stdout.strip()}")
    if page is not None:
        target = out_dir / f"slide_{page:02d}.png"
        return [str(target.resolve())] if target.is_file() else []
    return sorted(str(p.resolve()) for p in out_dir.glob("slide_*.png"))


def _export_via_libreoffice(pptx_path: pathlib.Path, out_dir: pathlib.Path, soffice_bin: str, page: int | None = None) -> list[str]:
    out_dir.mkdir(parents=True, exist_ok=True)
    pdftoppm = shutil.which("pdftoppm")
    with tempfile.TemporaryDirectory(prefix="lucid_lo_") as tmp:
        tmp_path = pathlib.Path(tmp)
        prof_uri = (tmp_path / "profile").resolve().as_uri()
        pdf_dir = tmp_path / "pdf"
        pdf_dir.mkdir(parents=True, exist_ok=True)
        cmd = [
            soffice_bin,
            f"-env:UserInstallation={prof_uri}",
            "--headless",
            "--convert-to",
            "pdf",
            "--outdir",
            str(pdf_dir),
            str(pptx_path.resolve()),
        ]
        proc = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=120)
        if proc.returncode != 0:
            raise RuntimeError(f"LibreOffice PDF conversion failed (rc={proc.returncode}): {proc.stderr.strip()}")
        pdfs = list(pdf_dir.glob("*.pdf"))
        if not pdfs:
            raise RuntimeError("LibreOffice produced no PDF file.")
        out_pdf = out_dir / (pptx_path.stem + ".pdf")
        shutil.copy2(pdfs[0], out_pdf)
        if not pdftoppm:
            return [str(out_pdf.resolve())]
        for old in out_dir.glob("slide_*.png"):
            old.unlink()
        prefix = out_dir / "slide"
        ppm_cmd = [pdftoppm, "-png", "-r", "150"]
        if page is not None:
            ppm_cmd.extend(["-f", str(page), "-l", str(page)])
        ppm_cmd.extend([str(out_pdf), str(prefix)])
        subprocess.run(ppm_cmd, check=True, capture_output=True, timeout=120)
        exported: list[str] = []
        raw_pngs = sorted(out_dir.glob("slide-*.png"))
        for idx, p in enumerate(raw_pngs, start=(page if page is not None else 1)):
            dst = out_dir / f"slide_{idx:02d}.png"
            p.rename(dst)
            exported.append(str(dst.resolve()))
        return exported


def build_contact_sheet(
    image_paths: list[pathlib.Path],
    out_path: pathlib.Path,
    *,
    labels: list[str] | None = None,
    cols: int = 3,
    thumb_w: int = 560,
    thumb_h: int = 315,
    title: str = "LUCID PPTX — CONTACT SHEET OVERVIEW",
) -> str | None:
    """将整册渲染 PNG 拼成高可读缩略图总览，快速发现连续同构图、密度失衡与视觉突变。"""
    valid = [pathlib.Path(p) for p in image_paths if pathlib.Path(p).is_file() and pathlib.Path(p).suffix.lower() in (".png", ".jpg", ".jpeg")]
    if not valid:
        return None
    try:
        from PIL import Image, ImageDraw, ImageFont, ImageOps
    except ImportError:
        return None

    cols = max(1, min(cols, len(valid)))
    rows = (len(valid) + cols - 1) // cols
    pad = 26
    hdr_h = 56
    cap_h = 28
    canvas_w = pad + cols * (thumb_w + pad)
    canvas_h = hdr_h + pad + rows * (thumb_h + cap_h + pad)

    sheet = Image.new("RGB", (canvas_w, canvas_h), (244, 245, 247))
    draw = ImageDraw.Draw(sheet)

    font_path_cands = [
        r"C:\Windows\Fonts\msyhbd.ttc",
        r"C:\Windows\Fonts\msyh.ttc",
        r"C:\Windows\Fonts\segoeui.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
    ]
    font_hdr = font_cap = None
    for fp in font_path_cands:
        if pathlib.Path(fp).is_file():
            try:
                font_hdr = ImageFont.truetype(fp, 20)
                font_cap = ImageFont.truetype(fp, 14)
                break
            except OSError:
                continue
    if font_hdr is None:
        font_hdr = ImageFont.load_default()
        font_cap = ImageFont.load_default()

    draw.rectangle([0, 0, canvas_w, hdr_h], fill=(24, 27, 34))
    draw.text((pad, 17), f"{title}   ({len(valid)} slides)", fill=(241, 245, 249), font=font_hdr)

    for idx, img_p in enumerate(valid):
        r, c = divmod(idx, cols)
        x = pad + c * (thumb_w + pad)
        y = hdr_h + pad + r * (thumb_h + cap_h + pad)
        lbl = labels[idx] if (labels and idx < len(labels)) else f"#{idx + 1:02d}  {img_p.stem}"

        draw.text((x + 2, y + 4), lbl, fill=(39, 44, 54), font=font_cap)
        ty = y + cap_h
        img = Image.open(img_p).convert("RGB")
        thumb = ImageOps.contain(img, (thumb_w, thumb_h), method=Image.Resampling.LANCZOS)
        # 居中贴入纯白底框并加细边框
        draw.rectangle([x - 1, ty - 1, x + thumb_w + 1, ty + thumb_h + 1], fill=(255, 255, 255), outline=(180, 186, 196), width=2)
        ox = x + (thumb_w - thumb.width) // 2
        oy = ty + (thumb_h - thumb.height) // 2
        sheet.paste(thumb, (ox, oy))

    out_path.parent.mkdir(parents=True, exist_ok=True)
    sheet.save(out_path, format="PNG", optimize=True)
    return str(out_path.resolve())


def render_qa(
    pptx_path: pathlib.Path,
    out_dir: pathlib.Path,
    renderer: str = "auto",
    width: int = 1920,
    height: int = 1080,
    page: int | None = None,
    out_file: pathlib.Path | None = None,
    contact_sheet_path: pathlib.Path | None = None,
    labels: list[str] | None = None,
    contact_cols: int = 3,
    contact_title: str = "LUCID PPTX — CONTACT SHEET OVERVIEW",
) -> dict[str, Any]:
    if not pptx_path.is_file():
        return {"status": "ERROR_FILE_NOT_FOUND", "file": str(pptx_path), "slides_exported": 0, "files": [], "contact_sheet": None}

    if renderer == "none":
        return {"status": "SKIPPED_NO_RENDERER", "renderer_used": "none", "slides_exported": 0, "files": [], "contact_sheet": None}

    def _finalize_single(tmp_files: list[str]) -> list[str]:
        if not out_file or not tmp_files:
            return tmp_files
        src = pathlib.Path(tmp_files[0])
        out_file.parent.mkdir(parents=True, exist_ok=True)
        shutil.move(str(src), str(out_file))
        return [str(out_file.resolve())]

    use_isolated_tmp = (page is not None and out_file is not None)
    attempted_renderers: list[str] = []
    errors: list[str] = []

    if renderer in ("auto", "com"):
        if _has_powerpoint_com():
            attempted_renderers.append("powerpoint_com")
            try:
                if use_isolated_tmp:
                    with tempfile.TemporaryDirectory(prefix="lucid_com_") as tmp:
                        raw_files = _export_via_powerpoint_com(pptx_path, pathlib.Path(tmp), width, height, page=page)
                        files = _finalize_single(raw_files)
                else:
                    files = _export_via_powerpoint_com(pptx_path, out_dir, width, height, page=page)
                if not files:
                    raise RuntimeError("PowerPoint COM produced 0 output files.")
                cs = None
                if contact_sheet_path and files:
                    cs = build_contact_sheet([pathlib.Path(f) for f in files], contact_sheet_path, labels=labels, cols=contact_cols, title=contact_title)
                return {
                    "status": "RENDER_OK",
                    "renderer_used": "powerpoint_com",
                    "attempted_renderers": attempted_renderers,
                    "slides_exported": len(files),
                    "files": files,
                    "contact_sheet": cs,
                }
            except Exception as exc:
                errors.append(f"COM: {exc}")
                if renderer == "com":
                    return {"status": "RENDER_FAILED", "renderer_used": "powerpoint_com", "attempted_renderers": attempted_renderers, "errors": errors, "slides_exported": 0, "files": [], "contact_sheet": None}
        elif renderer == "com":
            return {"status": "SKIPPED_NO_RENDERER", "renderer_used": "none", "attempted_renderers": [], "reason": "PowerPoint COM not registered", "slides_exported": 0, "files": [], "contact_sheet": None}

    if renderer in ("auto", "libreoffice"):
        lo_bin = _find_libreoffice()
        if lo_bin:
            attempted_renderers.append("libreoffice")
            try:
                if use_isolated_tmp:
                    with tempfile.TemporaryDirectory(prefix="lucid_lo_out_") as tmp:
                        raw_files = _export_via_libreoffice(pptx_path, pathlib.Path(tmp), lo_bin, page=page)
                        files = _finalize_single(raw_files)
                else:
                    files = _export_via_libreoffice(pptx_path, out_dir, lo_bin, page=page)
                if not files:
                    raise RuntimeError("LibreOffice produced 0 output files.")
                cs = None
                if contact_sheet_path and files:
                    cs = build_contact_sheet([pathlib.Path(f) for f in files], contact_sheet_path, labels=labels, cols=contact_cols, title=contact_title)
                return {
                    "status": "RENDER_OK",
                    "renderer_used": "libreoffice",
                    "attempted_renderers": attempted_renderers,
                    "slides_exported": len(files),
                    "files": files,
                    "contact_sheet": cs,
                    "fallback_errors": errors,
                }
            except Exception as exc:
                errors.append(f"LibreOffice: {exc}")
                if renderer == "libreoffice":
                    return {"status": "RENDER_FAILED", "renderer_used": "libreoffice", "attempted_renderers": attempted_renderers, "errors": errors, "slides_exported": 0, "files": [], "contact_sheet": None}
        elif renderer == "libreoffice":
            return {"status": "SKIPPED_NO_RENDERER", "renderer_used": "none", "attempted_renderers": [], "reason": "LibreOffice not found", "slides_exported": 0, "files": [], "contact_sheet": None}

    # 若至少尝试过一个已安装渲染器且全部失败，严禁伪装成 SKIPPED_NO_RENDERER！
    if errors:
        return {
            "status": "RENDER_FAILED",
            "renderer_used": attempted_renderers[-1] if attempted_renderers else "unknown",
            "attempted_renderers": attempted_renderers,
            "slides_exported": 0,
            "files": [],
            "contact_sheet": None,
            "errors": errors,
        }

    return {
        "status": "SKIPPED_NO_RENDERER",
        "renderer_used": "none",
        "attempted_renderers": [],
        "slides_exported": 0,
        "files": [],
        "contact_sheet": None,
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Optional session-safe PowerPoint COM / LibreOffice renderer + Contact Sheet builder.")
    parser.add_argument("pptx_path", help="Input .pptx file (or image directory when --images-only is set)")
    parser.add_argument("--out-dir", required=True, help="Output directory for slide PNGs")
    parser.add_argument("--out-file", default="", help="Exact destination PNG path for single-page isolated export")
    parser.add_argument("--renderer", default="auto", choices=("auto", "com", "libreoffice", "none"))
    parser.add_argument("--width", type=int, default=1920)
    parser.add_argument("--height", type=int, default=1080)
    parser.add_argument("--page", type=int, default=None, help="Optional 1-indexed single page export")
    parser.add_argument("--contact-sheet", default="", help="Optional path to generate contact_sheet.png")
    parser.add_argument("--contact-cols", type=int, default=3)
    parser.add_argument("--labels-json", default="", help="Optional JSON array of thumbnail labels")
    args = parser.parse_args(argv)

    labels = json.loads(args.labels_json) if args.labels_json else None
    res = render_qa(
        pathlib.Path(args.pptx_path),
        pathlib.Path(args.out_dir),
        args.renderer,
        args.width,
        args.height,
        page=args.page,
        out_file=pathlib.Path(args.out_file) if args.out_file else None,
        contact_sheet_path=pathlib.Path(args.contact_sheet) if args.contact_sheet else None,
        labels=labels,
        contact_cols=args.contact_cols,
    )
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0 if res["status"] in ("RENDER_OK", "SKIPPED_NO_RENDERER") else 1


if __name__ == "__main__":
    raise SystemExit(main())
