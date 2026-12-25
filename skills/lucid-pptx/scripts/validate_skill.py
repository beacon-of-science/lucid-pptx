#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
validate_skill.py — 零 PyYAML 依赖的 lucid-pptx v3.6 Skill 契约、必填参数与反膨胀自检器。

检查项：
  1. SKILL.md YAML Frontmatter 合法性、name 格式与 description 长度上限。
  2. 渐进式披露约束：SKILL.md 行数 <= 105，不含绑定特定宿主的硬工具名，不含领域噪音词。
  3. 反膨胀护栏：scripts/*.py 数量 == 9，references/*.md 数量 <= 9。
  4. SKILL.md 与 references/*.md 中的所有相对链接均可解析到真实文件。
  5. Doc-to-CLI 契约核验：
     - 行内引用：子命令与 --flag 必须真实存在于 deck_cli.py。
     - 代码块命令：自动合并 `\\` 与 PowerShell 反引号续行，除验证 flag 合法外，强制校验 required=True 必填参数齐全！
  6. scripts/*.py 全部通过 ast.parse 语法校验，且不含静默默认色 `#1E3A8A`。
"""

from __future__ import annotations

import ast
import json
import pathlib
import re
import sys
from typing import Any

MD_LINK_RE = re.compile(r"\[[^\]]+\]\((\./[^)#]+|references/[^)#]+|scripts/[^)#]+)\)")
PLATFORM_LOCK_TOKENS = ("ask_question", "read_file")
DOMAIN_NOISE_TOKENS = ("EEG", "topomap", "ERSP", "Wilcoxon", "CT_TableCellProperties")
CLI_EXAMPLE_RE = re.compile(r"deck_cli\.py\"?\s+([a-z][a-z\-]*)([^\n`]*)")
FENCED_BLOCK_RE = re.compile(r"```[a-zA-Z0-9_-]*\r?\n(.*?)```", re.DOTALL)
FLAG_RE = re.compile(r"--[a-z][a-z0-9\-]*")


def _parse_frontmatter(text: str) -> tuple[dict[str, str], str]:
    lines = text.splitlines()
    if not lines or lines[0].strip() != "---":
        raise ValueError("Missing opening YAML frontmatter delimiter '---'.")
    end_idx = None
    for i in range(1, len(lines)):
        if lines[i].strip() == "---":
            end_idx = i
            break
    if end_idx is None:
        raise ValueError("Missing closing YAML frontmatter delimiter '---'.")

    fm: dict[str, str] = {}
    i = 1
    while i < end_idx:
        raw = lines[i]
        if not raw.strip() or raw.lstrip().startswith("#"):
            i += 1
            continue
        if ":" not in raw:
            raise ValueError(f"Invalid frontmatter line {i + 1}: {raw}")
        key, val = raw.split(":", 1)
        key = key.strip()
        val = val.strip()
        if val in (">-", ">", "|-", "|"):
            buf: list[str] = []
            i += 1
            while i < end_idx and (lines[i].startswith("  ") or not lines[i].strip()):
                buf.append(lines[i].strip())
                i += 1
            fm[key] = " ".join(x for x in buf if x) if val.startswith(">") else "\n".join(buf).strip()
        else:
            fm[key] = val.strip().strip('"').strip("'")
            i += 1
    body = "\n".join(lines[end_idx + 1:])
    return fm, body


def _extract_cli_contract(deck_cli_py: pathlib.Path) -> dict[str, dict[str, set[str]]]:
    """通过 AST 从 deck_cli.py 提取每个子命令的 all_flags 与 required_flags。"""
    tree = ast.parse(deck_cli_py.read_text(encoding="utf-8"))
    var_to_cmd: dict[str, str] = {}
    cmds: dict[str, dict[str, set[str]]] = {}
    for node in ast.walk(tree):
        if isinstance(node, ast.Assign) and len(node.targets) == 1 and isinstance(node.targets[0], ast.Name):
            val = node.value
            if isinstance(val, ast.Call) and isinstance(val.func, ast.Attribute) and val.func.attr == "add_parser":
                if val.args and isinstance(val.args[0], ast.Constant) and isinstance(val.args[0].value, str):
                    cmd_name = val.args[0].value
                    var_to_cmd[node.targets[0].id] = cmd_name
                    cmds.setdefault(cmd_name, {"all_flags": set(), "required_flags": set()})
    for node in ast.walk(tree):
        if isinstance(node, ast.Call) and isinstance(node.func, ast.Attribute) and node.func.attr == "add_argument":
            if isinstance(node.func.value, ast.Name) and node.func.value.id in var_to_cmd:
                cmd_name = var_to_cmd[node.func.value.id]
                is_req = any(
                    kw.arg == "required" and isinstance(kw.value, ast.Constant) and kw.value.value is True
                    for kw in node.keywords
                )
                for a in node.args:
                    if isinstance(a, ast.Constant) and isinstance(a.value, str) and a.value.startswith("--"):
                        cmds[cmd_name]["all_flags"].add(a.value)
                        if is_req:
                            cmds[cmd_name]["required_flags"].add(a.value)
    return cmds


def _normalize_fenced_commands(block: str) -> list[str]:
    """将代码块内的反斜杠/PowerShell 反引号续行折叠为完整单行命令。"""
    out: list[str] = []
    cur = ""
    for raw in block.splitlines():
        line = raw.strip()
        if not line or line.startswith("#"):
            if cur:
                out.append(cur.strip())
                cur = ""
            continue
        if line.endswith("\\") or line.endswith("`"):
            cur += " " + line[:-1].rstrip()
        else:
            cur += " " + line
            out.append(cur.strip())
            cur = ""
    if cur:
        out.append(cur.strip())
    return out


def validate_skill(skill_root: pathlib.Path) -> dict[str, Any]:
    errors: list[str] = []
    warnings: list[str] = []
    skill_md = skill_root / "SKILL.md"
    if not skill_md.is_file():
        return {"status": "FAIL", "errors": [f"Missing {skill_md}"], "warnings": []}

    text = skill_md.read_text(encoding="utf-8")
    lines = text.splitlines()
    try:
        fm, _body = _parse_frontmatter(text)
    except Exception as exc:
        return {"status": "FAIL", "errors": [f"Frontmatter parse error: {exc}"], "warnings": []}

    name = fm.get("name", "")
    desc = fm.get("description", "")
    if not re.match(r"^[a-z0-9][a-z0-9-]{1,62}[a-z0-9]$", name):
        errors.append(f"Invalid skill name '{name}': expected kebab-case.")
    if not desc:
        errors.append("Missing description in SKILL.md frontmatter.")
    elif len(desc) > 1024:
        errors.append(f"Description length {len(desc)} exceeds 1024 chars.")

    # 渐进式披露与跨环境解耦检查
    if len(lines) > 105:
        errors.append(f"SKILL.md has {len(lines)} lines (> 105 progressive-disclosure budget).")
    for tok in PLATFORM_LOCK_TOKENS:
        if re.search(rf"\b{re.escape(tok)}\b", text):
            errors.append(f"Platform-specific tool name '{tok}' found in SKILL.md; describe capability instead.")
    for tok in DOMAIN_NOISE_TOKENS:
        if tok in text:
            errors.append(f"Low-level/domain clutter '{tok}' found in SKILL.md; move it to references/.")
    if "lieflat-charts" in text:
        errors.append("Hard coupling to 'lieflat-charts' found in SKILL.md; keep description portable.")

    # 反膨胀与可维护性护栏
    py_files = sorted((skill_root / "scripts").glob("*.py"))
    core_py_files = sorted((skill_root / "scripts" / "_core").glob("*.py"))
    ref_files = sorted((skill_root / "references").glob("*.md"))
    if len(py_files) != 9:
        errors.append(f"Expected exactly 9 top-level scripts under scripts/, found {len(py_files)}.")
    if len(ref_files) > 9:
        errors.append(f"Expected <= 9 reference manuals under references/, found {len(ref_files)}.")
    deck_cli_lines = len((skill_root / "scripts" / "deck_cli.py").read_text(encoding="utf-8").splitlines())
    if deck_cli_lines > 950:
        errors.append(f"deck_cli.py has {deck_cli_lines} lines (> 950 maintainability budget); extract logic into scripts/_core/.")

    # Doc-to-CLI 契约与代码块必填参数核验
    cli_contract = _extract_cli_contract(skill_root / "scripts" / "deck_cli.py")
    md_files = [skill_md] + ref_files
    fenced_cmds_checked = 0
    for mf in md_files:
        mf_txt = mf.read_text(encoding="utf-8")
        for m in MD_LINK_RE.finditer(mf_txt):
            rel = m.group(1)
            target = (mf.parent / rel).resolve()
            if not target.exists():
                errors.append(f"Broken relative link in {mf.name}: '{rel}'")

        # 1) 代码块：严格校验合法 flag + required=True 必填参数齐全
        for fm_blk in FENCED_BLOCK_RE.finditer(mf_txt):
            for cmd_line in _normalize_fenced_commands(fm_blk.group(1)):
                cm = re.search(r"deck_cli\.py\"?\s+([a-z][a-z\-]*)(.*)$", cmd_line)
                if not cm:
                    continue
                subcmd, rest = cm.group(1), cm.group(2)
                fenced_cmds_checked += 1
                if subcmd not in cli_contract:
                    errors.append(f"Unknown deck_cli.py subcommand '{subcmd}' in fenced block of {mf.name}.")
                    continue
                used_flags = set(FLAG_RE.findall(rest))
                for fl in used_flags:
                    if fl not in cli_contract[subcmd]["all_flags"]:
                        errors.append(f"Unknown flag '{fl}' for 'deck_cli.py {subcmd}' in fenced block of {mf.name}.")
                missing_req = sorted(cli_contract[subcmd]["required_flags"] - used_flags)
                if missing_req:
                    errors.append(f"Missing required flag(s) {missing_req} for 'deck_cli.py {subcmd}' in fenced block of {mf.name}: {cmd_line}")

        # 2) 行内散文引用：仅校验子命令与显式写出的 flag 合法（不强制散文短引带全参数）
        no_fences = FENCED_BLOCK_RE.sub("", mf_txt)
        for cm in CLI_EXAMPLE_RE.finditer(no_fences):
            subcmd, rest = cm.group(1), cm.group(2)
            if subcmd not in cli_contract:
                errors.append(f"Unknown deck_cli.py subcommand '{subcmd}' referenced in {mf.name}.")
                continue
            for fl in FLAG_RE.findall(rest):
                if fl not in cli_contract[subcmd]["all_flags"]:
                    errors.append(f"Unknown flag '{fl}' for 'deck_cli.py {subcmd}' referenced in {mf.name}.")

    # 脚本与内部 _core 模块语法及禁用默认蓝色残留
    for pf in py_files + core_py_files:
        src = pf.read_text(encoding="utf-8")
        try:
            ast.parse(src, filename=str(pf))
        except SyntaxError as exc:
            errors.append(f"SyntaxError in {pf.name}:{exc.lineno}: {exc.msg}")
        if "#1E3A8A" in src and pf.name != "validate_skill.py":
            errors.append(f"Forbidden hardcoded default blue '#1E3A8A' found in {pf.name}.")

    return {
        "status": "PASS" if not errors else "FAIL",
        "skill_root": str(skill_root.resolve()),
        "name": name,
        "skill_md_lines": len(lines),
        "deck_cli_lines": deck_cli_lines,
        "description_len": len(desc),
        "cli_subcommands_verified": sorted(cli_contract.keys()),
        "fenced_commands_verified": fenced_cmds_checked,
        "scripts_checked": len(py_files),
        "core_modules_checked": len(core_py_files),
        "references_checked": len(ref_files),
        "error_count": len(errors),
        "warning_count": len(warnings),
        "errors": errors,
        "warnings": warnings,
    }


def main() -> int:
    root = pathlib.Path(sys.argv[1]).resolve() if len(sys.argv) > 1 else pathlib.Path(__file__).resolve().parent.parent
    res = validate_skill(root)
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0 if res["status"] == "PASS" else 1


if __name__ == "__main__":
    raise SystemExit(main())
