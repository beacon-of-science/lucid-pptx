# Lucid PPTX

[![CI](https://github.com/beacon-of-science/lucid-pptx/actions/workflows/ci.yml/badge.svg)](https://github.com/beacon-of-science/lucid-pptx/actions/workflows/ci.yml)
![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)
![Python 3.10+](https://img.shields.io/badge/Python-3.10%2B-3776AB.svg)
![Platform](https://img.shields.io/badge/Platform-Windows%20%7C%20macOS%20%7C%20Linux-lightgrey.svg)

[简体中文](./README.md) | English

A PowerPoint skill for AI assistants (Antigravity, Claude Code, Codex, and compatible hosts). Every slide it builds is a **native, editable `.pptx`**—text boxes, charts, tables, and diagrams can all be clicked and edited directly in PowerPoint, not flattened images or web-only slides.

Use it to plan a deck from scratch, turn a paper or notes into slides, fill a school or company `.potx` template, or tweak a single title on an existing deck without breaking anything else.

## Why Not Just Ask AI to Script a PPTX?

Anyone who has tried prompting a model to generate slides quickly hits three frustrations:

1. **Every deck looks like the same AI template**: Identical card grids, walls of text, and dark-mode slides where the text is barely readable on a projector.
2. **One tiny edit breaks the whole slide**: Ask to reword a headline on slide 3 and the whole slide gets redrawn—wiping out the positioning tweaks and speaker notes you just made in PowerPoint.
3. **Research numbers drift out of sync**: The slide title claims a 12.4% gain, the chart plots a different set of numbers, and sample sizes contradict each other across pages.

Lucid PPTX solves these by following the way people actually make good decks: **plan first, change only what you ask to change, and compute numbers from one source of truth.**

## How It Works

```mermaid
flowchart LR
    A["1. Clarify goal, style & color"] --> B["2. Outline & storyboard"]
    B --> C["3. Build native slides one by one"]
    C --> D["4. Automated checks & optional render"]
```

- **No hardcoded default colors, four distinct layouts**: Pick your own accent color, extract one from a reference image, or inherit your template's theme. Under the exact same color, choose from four distinct layout grammars—Editorial, Academic, Consulting, and Keynote—or define a custom style. Font sizes and text contrast are checked automatically.
- **Follows your pace**: For important presentations, it drafts the outline and slide plan before building; in a hurry, tell it to finish end-to-end; if you only ask for an outline, it won't prematurely generate a `.pptx`.
- **Single-source numbers for research talks**: Chart data, paired statistics, effect sizes, confusion-matrix trial counts, and slide titles are derived from the same dataset, with simulated data clearly labeled.
- **True surgical edits that respect manual tweaks**: Editing a headline touches only that text box. Locked slides stay protected even when you reorder pages. If you manually adjust a layout or note in PowerPoint, it checks the diff and alerts you instead of silently overwriting your work.

## What It Produces

### Four Distinct Layouts Using the Same Primary Color (`#1D4E5F`)

![Style Grammar Comparison](./demos/style_grammar_comparison/style_comparison_sheet.png)

### 7-Slide Simulated EEG / BCI Group Meeting Deck

Source deck: [`demos/academic_bci_showcase/academic_bci_showcase.pptx`](./demos/academic_bci_showcase/academic_bci_showcase.pptx). Every reported metric, effect size, and trial total comes from [`demos/academic_bci_showcase/facts.json`](./demos/academic_bci_showcase/facts.json) and is clearly marked as simulated data.

![Academic BCI Contact Sheet](./demos/academic_bci_showcase/renders_final/contact_sheet.png)

## Installation & Quick Start

### Requirements

- **Python 3.10+**
- Recommended: [`uv`](https://docs.astral.sh/uv/), which automatically installs `python-pptx`, `lxml`, `Pillow`, `matplotlib`, and `numpy` on demand.
- **Optional rendering**: Microsoft PowerPoint (Windows) or LibreOffice lets it export slide PNGs and a Contact Sheet for visual review. Without either installed, `.pptx` generation and structural checks still run normally.

### Install

Via `skills.sh`:

```bash
npx skills add beacon-of-science/lucid-pptx
```

Or clone directly as an Antigravity plugin:

```bash
# macOS / Linux
git clone https://github.com/beacon-of-science/lucid-pptx.git ~/.gemini/config/plugins/lucid-pptx

# Windows PowerShell
git clone https://github.com/beacon-of-science/lucid-pptx.git "$env:USERPROFILE\.gemini\config\plugins\lucid-pptx"
```

<details>
<summary>Other install options (standalone Skill / offline ZIP)</summary>

Download from [Releases](https://github.com/beacon-of-science/lucid-pptx/releases):

- `lucid-pptx-skill-v3.8.0.zip`: extract `lucid-pptx/` into `.agents/skills/`, `~/.claude/skills/`, `~/.codex/skills/`, or `~/.gemini/config/skills/`.
- `lucid-pptx-plugin-v3.8.0.zip`: full Antigravity plugin bundle for `~/.gemini/config/plugins/lucid-pptx/`.
- Verify downloads with `SHA256SUMS.txt`.

</details>

### Just Talk to Your Assistant

No CLI commands to memorize. Try asking:

- `Draft an 8-slide outline for a tech talk on hot-key caching before building the PPT.`
- `Turn this paper into a 10-minute thesis defense deck using school_template.potx.`
- `Change only the title on slide 3 of report_v1.pptx to "Core Results" and leave every chart and other slide untouched.`
- `I manually nudged slide 2 of rev_01.pptx in PowerPoint—check what I changed, keep it, and update the subtitle to "Final".`

## Project Layout

```text
lucid-pptx/
├── plugin.json                        # Plugin manifest
├── skills/lucid-pptx/
│   ├── SKILL.md                       # Skill entry point
│   ├── references/                    # 9 on-demand design & workflow guides
│   └── scripts/                       # Deck builder, palette, checks, diff & rendering
└── demos/
    ├── academic_bci_showcase/         # 7-slide academic talk example
    ├── staged_workflow_demo/          # 3-slide staged workflow example
    ├── style_grammar_comparison/      # 4-style comparison under identical color
    ├── skill_behavior_eval/           # 24-scenario behavioral evaluation suite
    ├── test_review_v37_12cases.py     # 12 lifecycle & edit-protection regressions
    └── test_v3_audit_regressions.py   # 36 adversarial regression tests
```

<details>
<summary>Running Checks Locally</summary>

With `python-pptx`, `lxml`, `Pillow`, `matplotlib`, and `numpy` installed:

```bash
python -B skills/lucid-pptx/scripts/validate_skill.py
python -B demos/test_review_v37_12cases.py
python -B demos/test_v3_audit_regressions.py
```

If using `uv`, replace `python -B` with `uv run` (plus matching `--with` packages for the test scripts).

</details>

## License

[MIT License](./LICENSE) — Copyright (c) 2026 科学の灯塔
