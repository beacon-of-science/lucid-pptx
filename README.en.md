# Lucid PPTX

[![CI](https://github.com/beacon-of-science/lucid-pptx/actions/workflows/ci.yml/badge.svg)](https://github.com/beacon-of-science/lucid-pptx/actions/workflows/ci.yml)
![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)
![Python 3.10+](https://img.shields.io/badge/Python-3.10%2B-3776AB.svg)
![Platform](https://img.shields.io/badge/Platform-Windows%20%7C%20macOS%20%7C%20Linux-lightgrey.svg)

[简体中文](./README.md) | English

An open-source Agent Skill and Python SDK for planning, building, auditing, and surgically revising **native editable PowerPoint (`.pptx`)** presentations.

The repository uses the standard `skills/lucid-pptx/` layout alongside a root `plugin.json`, making it compatible with Antigravity Plugins, `skills.sh` (`npx skills add`), Claude Code, Codex, and other hosts following the Agent Skills directory convention.

## Key Capabilities

- **65-line progressive-disclosure entry + 9 on-demand references**: `SKILL.md` holds task routing, constraint boundaries, and a reference loading index. Business decks skip academic statistics guides, and single-line text edits skip visual layout catalogs. Supports composable routing (`create` / `transform` / `template` / `revise` / `resume` / `plan` × `guided` / `fast` / `autonomous`).
- **No hardcoded default blue & component-level WCAG checks**: Every palette explicitly records its source (user-specified, image-extracted, `.potx` template-inherited, or authorized auto-derived). Semantic tokens cover `light`, `paper`, and `dark` modes, checking actual contrast on dark diagram nodes, headers, legends, and data labels.
- **Four distinct visual grammars + `custom` style overrides**: Under the exact same primary hex, `editorial`, `academic`, `consulting`, and `keynote` apply distinct grid skeletons and composition strategies, with `custom` overrides available for bespoke brand or thematic systems.
- **Six surgical revision modes & revision lineage DAG**: Separates `patch_text`, `replace_asset`, `update_chart`, `restyle`, `rebuild_page`, and `restructure`. The decision ledger binds to stable `lucid:id` slide identities across five decision kinds (`preference`, `project_constraint`, `local_approval`, `hard_lock`, `temporary_trial`). Chained revisions track `parent_revision_id` and SHA-256 fingerprints to block stale-source overwrites, and `--dry-run` previews impact with zero side effects.
- **External edit protection & four-dimension `diff`**: Artifact status tracks six explicit states (`completed`, `missing`, `externally_modified`, `superseded`, `failed`, `pending`). Manual PowerPoint edits trigger `OUTPUT_EXTERNALLY_MODIFIED` until inspected with the multi-dimensional (`content`, `layout`, `style`, `overall`) `diff` command and explicitly accepted with `--accept-external-edits`.
- **Single-source academic evidence engine**: `evidence_engine.py` derives chart values, paired statistics, effect sizes, confusion-matrix trial totals, and evidence bars from the same structured dataset, catching cross-slide sample-size conflicts and overclaimed prose.
- **Optional session-safe visual QA**: Auto-detects Microsoft PowerPoint COM or LibreOffice + `pdftoppm`, exports per-slide PNGs inside isolated temp directories (never clobbering existing previews or killing open PowerPoint sessions), and stitches Contact Sheets. Reports `SKIPPED_NO_RENDERER` honestly when unavailable and `RENDER_FAILED` with a non-zero exit code when a detected renderer fails.

## Showcase

### Four Visual Grammars with an Identical Primary Color (`#1D4E5F`)

![Style Grammar Comparison](./demos/style_grammar_comparison/style_comparison_sheet.png)

### Single-Source Academic Reporting (7-Slide Simulated EEG/BCI Contact Sheet)

Source deck: [`demos/academic_bci_showcase/academic_bci_showcase.pptx`](./demos/academic_bci_showcase/academic_bci_showcase.pptx). All headline statistics, effect sizes, and trial counts are derived from [`demos/academic_bci_showcase/facts.json`](./demos/academic_bci_showcase/facts.json) and explicitly labeled as simulated data.

![Academic BCI Contact Sheet](./demos/academic_bci_showcase/renders_final/contact_sheet.png)

## Installation

### Option 1: Install via `skills.sh`

```bash
npx skills add beacon-of-science/lucid-pptx
```

### Option 2: Install as an Antigravity Plugin

```bash
git clone https://github.com/beacon-of-science/lucid-pptx.git ~/.gemini/config/plugins/lucid-pptx
```

Windows PowerShell:

```powershell
git clone https://github.com/beacon-of-science/lucid-pptx.git "$env:USERPROFILE\.gemini\config\plugins\lucid-pptx"
```

### Option 3: Offline Install from GitHub Releases

Download from [Releases](https://github.com/beacon-of-science/lucid-pptx/releases) and verify against `SHA256SUMS.txt`:

- `lucid-pptx-skill-v3.8.0.zip`: unpack `lucid-pptx/` into `.agents/skills/`, `~/.claude/skills/`, `~/.codex/skills/`, or `~/.gemini/config/skills/`.
- `lucid-pptx-plugin-v3.8.0.zip`: full Antigravity plugin archive for `~/.gemini/config/plugins/lucid-pptx/`.

## Requirements & Local Verification

- **Python 3.10+**
- Recommended: [`uv`](https://docs.astral.sh/uv/) (PEP 723 metadata in scripts automatically installs `python-pptx>=1.0.2`, `lxml>=5.0.0`, `Pillow>=10.0.0`, `matplotlib>=3.9.0`, `numpy>=1.26.0`), or install those packages directly with `pip`.
- Optional rendering: Microsoft PowerPoint (Windows COM) or LibreOffice + `pdftoppm`.

```bash
python -B skills/lucid-pptx/scripts/validate_skill.py
python -B demos/test_review_v37_12cases.py
python -B demos/test_v3_audit_regressions.py
```

## v3.8.0 Verification Summary

- `validate_skill.py`: `PASS` (`SKILL.md` 65 lines, `deck_cli.py` 891 lines, 9 top-level scripts, 10 `_core/` modules, 9 reference manuals, 22 documented CLI commands verified, 0 errors, 0 warnings).
- `demos/test_review_v37_12cases.py`: `12/12 ALL_PASS`.
- `demos/test_v3_audit_regressions.py`: `36/36 ALL_PASS`.
- Behavioral evaluation suite (`demos/skill_behavior_eval/`): `24/24 PASS` locally (`S21–S24` executed by a fresh blind subagent with zero internal CLI flag hints).

## License

Released under the [MIT License](./LICENSE).
