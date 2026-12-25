#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
test_review_v37_12cases.py — 独立复现并验收 Lucid PPTX v3.7 评审报告中的全部 12 项测试。

完全在临时目录执行，不依赖 PowerPoint COM，不修改 Skill 任何文件。
"""

from __future__ import annotations

import json
import os
import pathlib
import shutil
import subprocess
import sys
import tempfile

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Inches, Pt

ROOT = pathlib.Path(__file__).resolve().parents[1]
CLI = ROOT / "skills" / "lucid-pptx" / "scripts" / "deck_cli.py"


def _find_uv() -> str | None:
    which_uv = shutil.which("uv")
    if which_uv:
        return which_uv
    cand = pathlib.Path.home() / ".local" / "bin" / ("uv.exe" if os.name == "nt" else "uv")
    return str(cand) if cand.is_file() else None


def _cli(args: list[str]) -> tuple[int, dict]:
    env = dict(os.environ)
    env["PYTHONUTF8"] = "1"
    env["PATH"] = str(pathlib.Path.home() / ".local" / "bin") + os.pathsep + env.get("PATH", "")
    uv_cmd = _find_uv()
    cmd = [uv_cmd, "run", str(CLI), *args] if uv_cmd else [sys.executable, "-B", "-X", "utf8", str(CLI), *args]
    proc = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace", env=env)
    try:
        data = json.loads(proc.stdout)
    except json.JSONDecodeError:
        data = {"raw_stdout": proc.stdout, "raw_stderr": proc.stderr}
    return proc.returncode, data


def _make_2p_pptx(path: pathlib.Path) -> None:
    prs = Presentation()
    prs.slide_width = Pt(960)
    prs.slide_height = Pt(540)
    for idx, (nm, txt) in enumerate([("slide_title", "原始第1页标题"), ("slide_title", "原始第2页标题")], start=1):
        sl = prs.slides.add_slide(prs.slide_layouts[6])
        tb = sl.shapes.add_textbox(Pt(60), Pt(120), Pt(700), Pt(60))
        tb.name = nm
        r = tb.text_frame.paragraphs[0].add_run()
        r.text = txt
        r.font.size = Pt(24)
        r.font.bold = True
        r.font.color.rgb = RGBColor(0x11, 0x22, 0x33)
        bd = sl.shapes.add_textbox(Pt(60), Pt(220), Pt(700), Pt(60))
        bd.name = "body_txt"
        bd.text_frame.text = f"P{idx}-BODY"
    prs.save(str(path))


def _check(cond: bool, msg: str) -> None:
    if not cond:
        raise AssertionError(msg)


def main() -> int:
    results: list[dict] = []
    with tempfile.TemporaryDirectory(prefix="lucid_rev12_") as td:
        tmp = pathlib.Path(td)
        orig2 = tmp / "orig_2p.pptx"
        _make_2p_pptx(orig2)

        # 1) 锁定页面组装保护
        ws1 = tmp / "c01_lock_asm"
        _cli(["init", "--workspace", str(ws1), "--title", "C1", "--style", "consulting", "--primary", "#1D4E5F", "--execution-mode", "autonomous"])
        _cli(["plan", "--workspace", str(ws1), "--spec", json.dumps([
            {"page": 1, "slide_id": "s01", "slide_type": "cover", "script": "slides/slide_01.py"},
            {"page": 2, "slide_id": "s02", "slide_type": "content", "script": "slides/slide_02.py"},
        ]), "--confirm"])
        (ws1 / "slides" / "slide_01.py").write_text('from lucid_kit import SlideCanvas\nSLIDE_TYPE="cover"\ndef build(s): s.add_text(s.grid(12,8).box(1,2,10,2), "C1", name="t"); s.set_notes("n")\n', encoding="utf-8")
        (ws1 / "slides" / "slide_02.py").write_text('from lucid_kit import SlideCanvas\nSLIDE_TYPE="content"\ndef build(s): s.set_header(title="原锁定第2页"); s.set_notes("n")\n', encoding="utf-8")
        _cli(["build-page", "--workspace", str(ws1), "--page", "1"])
        _cli(["build-page", "--workspace", str(ws1), "--page", "2"])
        _cli(["decision", "--workspace", str(ws1), "--action", "add", "--scope", "slide_02", "--kind", "hard_lock", "--rule", "lock_s02"])
        (ws1 / "slides" / "slide_02.py").write_text('from lucid_kit import SlideCanvas\nSLIDE_TYPE="content"\ndef build(s): s.set_header(title="篡改第2页"); s.set_notes("n")\n', encoding="utf-8")
        rc1, d1 = _cli(["assemble", "--workspace", str(ws1), "--out", str(ws1 / "bad.pptx")])
        _check(rc1 == 1 and d1.get("error_code") == "LOCKED_SLIDE_CHANGED", f"c01 fail: {d1}")
        results.append({"case": "01_locked_slide_assemble_guard", "status": "PASS"})

        # 2) 页面重排后锁定保持
        ws2 = tmp / "c02_lock_move"
        _cli(["init", "--workspace", str(ws2), "--task-type", "revise", "--source-pptx", str(orig2), "--primary", "#1D4E5F"])
        _cli(["decision", "--workspace", str(ws2), "--action", "add", "--scope", "slide_02", "--kind", "hard_lock", "--rule", "lock_p2"])
        rc2m, d2m = _cli(["revise-page", "--workspace", str(ws2), "--revise-mode", "restructure", "--patch-spec", json.dumps({"keep_order": [2, 1]}), "--out", str(ws2 / "moved.pptx")])
        _check(rc2m == 0, f"c02 move fail: {d2m}")
        rc2b, d2b = _cli(["revise-page", "--workspace", str(ws2), "--page", "1", "--revise-mode", "patch_text", "--patch-spec", json.dumps({"edits": [{"target_shape": "slide_title", "new_text": "hack"}]}), "--out", str(ws2 / "hack.pptx")])
        _check(rc2b == 1 and d2b.get("error_code") == "DECISION_LOCKED_SLIDE", f"c02 lock lost: {d2b}")
        results.append({"case": "02_lock_follows_slide_after_reorder", "status": "PASS"})

        # 3) 限定页修改保护
        ws3 = tmp / "c03_scope"
        _cli(["init", "--workspace", str(ws3), "--task-type", "revise", "--source-pptx", str(orig2), "--allowed-pages", "1", "--primary", "#1D4E5F"])
        rc3, d3 = _cli(["revise-page", "--workspace", str(ws3), "--page", "2", "--revise-mode", "patch_text", "--patch-spec", json.dumps({"edits": [{"target_shape": "slide_title", "new_text": "oos"}]}), "--out", str(ws3 / "oos.pptx")])
        _check(rc3 == 1 and d3.get("error_code") == "CONSTRAINT_OUT_OF_SCOPE", f"c03 fail: {d3}")
        results.append({"case": "03_allowed_pages_edit_guard", "status": "PASS"})

        # 4) 禁止重排
        ws4 = tmp / "c04_norestruct"
        _cli(["init", "--workspace", str(ws4), "--task-type", "revise", "--source-pptx", str(orig2), "--no-restructure", "--primary", "#1D4E5F"])
        rc4, d4 = _cli(["revise-page", "--workspace", str(ws4), "--revise-mode", "restructure", "--patch-spec", json.dumps({"keep_order": [2, 1]}), "--out", str(ws4 / "nr.pptx")])
        _check(rc4 == 1 and d4.get("error_code") == "CONSTRAINT_RESTRUCTURE_FORBIDDEN", f"c04 fail: {d4}")
        results.append({"case": "04_no_restructure_enforced", "status": "PASS"})

        # 5) 无脚本修订恢复
        ws5 = tmp / "c05_scriptless"
        _cli(["init", "--workspace", str(ws5), "--task-type", "revise", "--source-pptx", str(orig2), "--primary", "#1D4E5F"])
        rc5, _ = _cli(["revise-page", "--workspace", str(ws5), "--page", "2", "--revise-mode", "patch_text", "--patch-spec", json.dumps({"edits": [{"target_shape": "slide_title", "new_text": "改后2"}]}), "--out", str(ws5 / "r1.pptx")])
        _, s5 = _cli(["status", "--workspace", str(ws5)])
        _check(rc5 == 0 and s5["completed_pages"] == [2] and s5["artifact_status"] == "completed", f"c05 fail: {s5}")
        results.append({"case": "05_scriptless_revision_recovery", "status": "PASS"})

        # 6) PLAN 使用已有 PPT
        ws6 = tmp / "c06_plan_src"
        rc6, d6 = _cli(["init", "--workspace", str(ws6), "--task-type", "plan", "--source-pptx", str(orig2)])
        _check(rc6 == 0 and d6["task_profile"]["operation"] == "plan" and d6["task_profile"]["content_source"] == "existing_deck", f"c06 fail: {d6}")
        results.append({"case": "06_plan_with_source_pptx", "status": "PASS"})

        # 7) 自动继承最新修订（省略 --source-pptx -> 两页改动均保留！）
        ws7 = tmp / "c07_auto_chain"
        _cli(["init", "--workspace", str(ws7), "--task-type", "revise", "--source-pptx", str(orig2), "--primary", "#1D4E5F"])
        _check(_cli(["revise-page", "--workspace", str(ws7), "--page", "1", "--revise-mode", "patch_text", "--patch-spec", json.dumps({"edits": [{"target_shape": "slide_title", "new_text": "新版第1页"}]}), "--out", str(ws7 / "first.pptx")])[0] == 0, "c07 r1 fail")
        rc7b, d7b = _cli(["revise-page", "--workspace", str(ws7), "--page", "2", "--revise-mode", "patch_text", "--patch-spec", json.dumps({"edits": [{"target_shape": "slide_title", "new_text": "新版第2页"}]}), "--out", str(ws7 / "second.pptx")])
        _check(rc7b == 0 and d7b["parent_revision_id"] == "R001", f"c07 r2 fail: {d7b}")
        pr7 = Presentation(str(ws7 / "second.pptx"))
        t7_1 = " ".join(sh.text_frame.text for sh in pr7.slides[0].shapes if sh.has_text_frame)
        t7_2 = " ".join(sh.text_frame.text for sh in pr7.slides[1].shapes if sh.has_text_frame)
        _, s7 = _cli(["status", "--workspace", str(ws7)])
        _check("新版第1页" in t7_1 and "新版第2页" in t7_2 and s7["completed_pages"] == [1, 2], f"c07 lineage broken: {t7_1} | {t7_2} | {s7}")
        results.append({"case": "07_auto_chain_latest_revision", "status": "PASS"})

        # 8) 显式旧版本修订继承拦截 & --allow-branch-from-old 淘汰旧分支
        ws8 = tmp / "c08_explicit_old"
        _cli(["init", "--workspace", str(ws8), "--task-type", "revise", "--source-pptx", str(orig2), "--primary", "#1D4E5F"])
        _cli(["revise-page", "--workspace", str(ws8), "--page", "1", "--revise-mode", "patch_text", "--patch-spec", json.dumps({"edits": [{"target_shape": "slide_title", "new_text": "分支A第1页"}]}), "--out", str(ws8 / "first.pptx")])
        rc8_blk, d8_blk = _cli(["revise-page", "--workspace", str(ws8), "--source-pptx", str(orig2), "--page", "2", "--revise-mode", "patch_text", "--patch-spec", json.dumps({"edits": [{"target_shape": "slide_title", "new_text": "分支B第2页"}]}), "--out", str(ws8 / "second.pptx")])
        _check(rc8_blk == 1 and d8_blk.get("error_code") == "SOURCE_VERSION_CONFLICT" and d8_blk.get("recoverable") is True, f"c08 must block stale source: {d8_blk}")
        # 显式开分支：R001 必须标为 superseded，completed_pages 只能是 [2]！
        rc8_br, _ = _cli(["revise-page", "--workspace", str(ws8), "--source-pptx", str(orig2), "--allow-branch-from-old", "--page", "2", "--revise-mode", "patch_text", "--patch-spec", json.dumps({"edits": [{"target_shape": "slide_title", "new_text": "分支B第2页"}]}), "--out", str(ws8 / "branch_b.pptx")])
        _, s8 = _cli(["status", "--workspace", str(ws8)])
        _check(rc8_br == 0 and s8["completed_pages"] == [2] and s8["superseded_revision_count"] == 1, f"c08 branch status wrong: {s8}")
        results.append({"case": "08_explicit_old_source_conflict_and_branch", "status": "PASS"})

        # 9) P0-1：禁止通过 restructure 越界删除未授权页面
        ws9 = tmp / "c09_no_oos_delete"
        _cli(["init", "--workspace", str(ws9), "--task-type", "revise", "--source-pptx", str(orig2), "--allowed-pages", "1", "--primary", "#1D4E5F"])
        rc9, d9 = _cli(["revise-page", "--workspace", str(ws9), "--revise-mode", "restructure", "--patch-spec", json.dumps({"keep_order": [1]}), "--out", str(ws9 / "del.pptx")])
        _check(rc9 == 1 and d9.get("error_code") == "CONSTRAINT_OUT_OF_SCOPE" and 2 in d9.get("deleted_pages", []) and not (ws9 / "del.pptx").exists(), f"c09 delete leaked: {d9}")
        results.append({"case": "09_forbid_out_of_scope_page_deletion", "status": "PASS"})

        # 10) P1-1：修订产物丢失 & 外部修改检测
        ws10 = tmp / "c10_missing_and_ext"
        _cli(["init", "--workspace", str(ws10), "--task-type", "revise", "--source-pptx", str(orig2), "--primary", "#1D4E5F"])
        out10 = ws10 / "r1.pptx"
        _cli(["revise-page", "--workspace", str(ws10), "--page", "2", "--revise-mode", "patch_text", "--patch-spec", json.dumps({"edits": [{"target_shape": "slide_title", "new_text": "已修订2"}]}), "--out", str(out10)])
        moved10 = tmp / "moved_r1.pptx"
        shutil.move(str(out10), str(moved10))
        _, s10m = _cli(["status", "--workspace", str(ws10)])
        _check(s10m["artifact_status"] == "missing" and s10m["completed_pages"] == [] and s10m["blocking_reason"] == "OUTPUT_ARTIFACT_MISSING" and s10m["next_action"] != "deliver_or_revise_more", f"c10 missing check fail: {s10m}")
        # 恢复后再模拟用户在 PowerPoint 手改
        shutil.move(str(moved10), str(out10))
        pr10 = Presentation(str(out10))
        pr10.slides[0].shapes[0].left += Inches(1.0)
        pr10.save(str(out10))
        _, s10e = _cli(["status", "--workspace", str(ws10)])
        _check(s10e["artifact_status"] == "externally_modified" and s10e["blocking_reason"] == "OUTPUT_EXTERNALLY_MODIFIED", f"c10 ext modify fail: {s10e}")
        results.append({"case": "10_missing_and_externally_modified_artifact", "status": "PASS"})

        # 11) P1-2：文本框水平移动 1 英寸必须被 diff 检出
        moved_tb = tmp / "moved_tb.pptx"
        pr11 = Presentation(str(orig2))
        for sh in pr11.slides[1].shapes:
            if sh.name == "slide_title":
                sh.left += Inches(1.0)
        pr11.save(str(moved_tb))
        rc11, d11 = _cli(["diff", "--before", str(orig2), "--after", str(moved_tb)])
        _check(rc11 == 0 and d11["unchanged_pages"] == [1] and d11["modified_pages"] == [2], f"c11 diff missed move: {d11}")
        p2d = d11["per_page"]["2"]
        _check(p2d["layout_modified"] is True and p2d["content_modified"] is False and "slide_title" in p2d["geometry_updated"], f"c11 per_page wrong: {p2d}")
        results.append({"case": "11_diff_detects_textbox_geometry_shift", "status": "PASS"})

        # 12) P1-3：非法重复重排 [2, 1, 2] 返回结构化 DUPLICATE_SLIDE_INDEX（零未捕获异常）
        ws12 = tmp / "c12_dup_reord"
        _cli(["init", "--workspace", str(ws12), "--task-type", "revise", "--source-pptx", str(orig2), "--primary", "#1D4E5F"])
        rc12, d12 = _cli(["revise-page", "--workspace", str(ws12), "--revise-mode", "restructure", "--patch-spec", json.dumps({"keep_order": [2, 1, 2]}), "--out", str(ws12 / "dup.pptx")])
        _check(rc12 == 1 and d12.get("error_code") == "DUPLICATE_SLIDE_INDEX" and d12.get("duplicate_pages") == [2] and d12.get("recoverable") is True and "Traceback" not in json.dumps(d12), f"c12 fail: {d12}")
        results.append({"case": "12_duplicate_keep_order_structured_error", "status": "PASS"})

    print(json.dumps({"overall": "ALL_PASS", "passed": len(results), "total": 12, "results": results}, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
