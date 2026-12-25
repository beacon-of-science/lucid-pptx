# Lucid PPTX

[![CI](https://github.com/beacon-of-science/lucid-pptx/actions/workflows/ci.yml/badge.svg)](https://github.com/beacon-of-science/lucid-pptx/actions/workflows/ci.yml)
![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)
![Python 3.10+](https://img.shields.io/badge/Python-3.10%2B-3776AB.svg)
![Platform](https://img.shields.io/badge/Platform-Windows%20%7C%20macOS%20%7C%20Linux-lightgrey.svg)

简体中文 | [English](./README.en.md)

面向 AI 编程与研究助手的开源 Skill 与 Python SDK，用于策划、生成、检查和按需局部修订**原生可编辑 PowerPoint（`.pptx`）**演示文稿。

仓库采用标准 `skills/lucid-pptx/` 布局，根目录提供 `plugin.json`，可直接用于 Antigravity 插件、`skills.sh`（`npx skills add`）以及 Claude Code、Codex 等支持 Agent Skill 目录规范的宿主。

## 解决什么问题

常规 AI 生成 PPT 常见四类毛病：所有页面套同一套模板导致视觉疲劳、提示词过长挤占模型注意力、修改一页顺带冲掉别的页面或用户手调结果，以及学术汇报中图表数据与标题结论对不上号。

Lucid PPTX 用一套精简的入口文档配合可校验的 Python 执行层把这些问题拆开处理：

- **65 行渐进式入口 + 9 份按需参考手册**：`SKILL.md` 只保留任务路由、约束边界与参考手册加载索引。商业路演不会误读科研统计规范，局部改字不必通读整套视觉映射表。支持组合式路由（`create` / `transform` / `template` / `revise` / `resume` / `plan` × `guided` / `fast` / `autonomous`）。
- **零固定默认色与组件级 WCAG 对比度检查**：禁用固定蓝色回退；颜色来源限定为用户显式指定、参考图提取、`.potx` 母版无损继承或经授权自动派生。内置 `light` / `paper` / `dark` 三套语义配色变量，将对比度校验覆盖到深色节点、表头、图例与数据标签等实际组件。
- **四种独立构图语言与自定义风格入口**：在完全相同的主色下，`editorial`、`academic`、`consulting`、`keynote` 各自拥有不同的网格骨架与视觉语法，并支持通过 `custom` 风格覆写扩展。
- **六种手术式局部修订与版本继承链**：区分 `patch_text`、`replace_asset`、`update_chart`、`restyle`、`rebuild_page` 与 `restructure`。决定账本绑定稳定 `lucid:id`，区分 `preference`、`project_constraint`、`local_approval`、`hard_lock` 与 `temporary_trial` 五种性质；连续修订通过 `parent_revision_id` 与 SHA-256 形成有向继承链，防止旧稿覆盖新改动；支持 `--dry-run` 零副作用影响预演。
- **外部手调检测与四维 `diff`**：工作区状态区分 `completed`、`missing`、`externally_modified`、`superseded`、`failed` 与 `pending` 六种产物状态。用户在 PowerPoint 中手动移动元素或修改备注后，工具默认拦截覆盖（`OUTPUT_EXTERNALLY_MODIFIED`），须经四维（内容、几何布局、样式、全局）`diff` 核对并显式传入 `--accept-external-edits` 后方可接续。
- **学术汇报单源证据引擎**：`evidence_engine.py` 从同一份实验数据自动派生图表数值、配对统计检验、效应量、混淆矩阵试次口径与证据条，拦截跨页样本量冲突、模拟数据误称临床实测及无检验支撑的夸大表述。
- **可选会话安全真机渲染校验**：自动探测本机 PowerPoint COM 或 LibreOffice + `pdftoppm`，在独立临时目录逐页导出预览并拼接 Contact Sheet，不关闭用户已打开的 PowerPoint 窗口；无渲染器环境诚实返回 `SKIPPED_NO_RENDERER`，存在渲染器但导出失败时返回 `RENDER_FAILED` 与非零退出码。

## 效果示例

### 同一主色（`#1D4E5F`）下的四种构图语言

![四种风格相同主色构图对比](./demos/style_grammar_comparison/style_comparison_sheet.png)

### 学术汇报单源证据演示（7 页 EEG/BCI 模拟案例 Contact Sheet）

完整演示文件位于 [`demos/academic_bci_showcase/academic_bci_showcase.pptx`](./demos/academic_bci_showcase/academic_bci_showcase.pptx)，所有统计指标、效应量与试次口径均由 [`demos/academic_bci_showcase/facts.json`](./demos/academic_bci_showcase/facts.json) 统一派生并注明模拟数据性质。

![学术汇报 Contact Sheet](./demos/academic_bci_showcase/renders_final/contact_sheet.png)

## 目录结构

```text
lucid-pptx/
├── plugin.json                        # Antigravity 插件清单
├── .github/workflows/ci.yml           # Ubuntu + Windows 双平台 CI
├── skills/lucid-pptx/
│   ├── SKILL.md                       # 65 行渐进式入口
│   ├── references/                    # 9 份按需加载参考手册
│   └── scripts/
│       ├── deck_cli.py                # 11 个子命令薄入口 CLI（891 行）
│       ├── _core/                     # 10 个内部模块（错误协议/守卫/版本链/状态机/依赖图）
│       ├── inspect_template.py        # 母版嗅探与四维几何/样式 diff
│       ├── lucid_kit.py               # 原生可编辑 PPTX 组件与手术式修订函数
│       ├── palette_engine.py          # 动态配色派生与 WCAG 对比度审计
│       ├── layout_gate.py             # 布局、对比度、视觉节奏与证据门禁
│       ├── evidence_engine.py         # 学术统计派生与口径核对
│       ├── visual_engines.py          # 科研图表与原生矢量图形渲染
│       ├── render_qa.py               # 会话安全真机渲染与 Contact Sheet 生成
│       └── validate_skill.py          # 零第三方依赖静态结构校验器
└── demos/
    ├── test_review_v37_12cases.py     # 12 项独立压力回归用例
    ├── test_v3_audit_regressions.py   # 36 项全量对抗回归测试
    ├── skill_behavior_eval/           # 24 场景跨宿主行为评测框架
    ├── academic_bci_showcase/         # 7 页学术汇报案例
    └── staged_workflow_demo/          # 3 页分阶段工作流案例
```

## 安装方式

### 方式 1：通过 `skills.sh` CLI 安装

```bash
npx skills add beacon-of-science/lucid-pptx
```

### 方式 2：作为 Antigravity 插件安装

```bash
git clone https://github.com/beacon-of-science/lucid-pptx.git ~/.gemini/config/plugins/lucid-pptx
```

Windows PowerShell：

```powershell
git clone https://github.com/beacon-of-science/lucid-pptx.git "$env:USERPROFILE\.gemini\config\plugins\lucid-pptx"
```

### 方式 3：从 GitHub Releases 离线安装

前往 [Releases 页面](https://github.com/beacon-of-science/lucid-pptx/releases) 下载对应版本的发行包并校验 `SHA256SUMS.txt`：

- `lucid-pptx-skill-v3.8.0.zip`：解压出 `lucid-pptx/` 目录，放入 `.agents/skills/`、`~/.claude/skills/`、`~/.codex/skills/` 或 `~/.gemini/config/skills/`。
- `lucid-pptx-plugin-v3.8.0.zip`：完整插件包，解压到 `~/.gemini/config/plugins/lucid-pptx/`。

## 环境要求

- **Python 3.10+**
- 推荐安装 [`uv`](https://docs.astral.sh/uv/)，脚本顶部已声明 PEP 723 依赖（`python-pptx>=1.0.2`、`lxml>=5.0.0`、`Pillow>=10.0.0`、`matplotlib>=3.9.0`、`numpy>=1.26.0`），可零配置自动运行；也可手动 `pip install` 上述依赖直接以 `python` 调用。
- 可选渲染依赖：Windows 上安装 Microsoft PowerPoint（COM 导出），或跨平台安装 LibreOffice + `pdftoppm`。

## 本地验证

```bash
# 1. 零第三方依赖静态自检
python -B skills/lucid-pptx/scripts/validate_skill.py

# 2. 12 项边界与生命周期压力回归
python -B demos/test_review_v37_12cases.py

# 3. 36 项全量对抗回归（含单页/全册门禁一致、深色对比度、证据核验、版本继承与依赖失效）
python -B demos/test_v3_audit_regressions.py
```

使用 `uv` 运行时，直接将上述命令中的 `python -B` 替换为 `uv run`（或为测试脚本附带对应 `--with` 依赖）。

## v3.8.0 验证摘要

- `validate_skill.py`：`PASS`（`SKILL.md` 65 行、`deck_cli.py` 891 行、9 个顶层脚本、10 个 `_core/` 模块、9 份参考手册、22 条文档命令校验通过，0 错误 0 警告）。
- `demos/test_review_v37_12cases.py`：`12/12 ALL_PASS`。
- `demos/test_v3_audit_regressions.py`：`36/36 ALL_PASS`。
- 行为评测框架（`demos/skill_behavior_eval/`）：24 个场景（`S01..S24`）本地实跑 `24/24 PASS`（其中 `S21–S24` 由独立新会话在零内部参数提示下完成）。

## 许可协议

本项目采用 [MIT License](./LICENSE) 开源。
