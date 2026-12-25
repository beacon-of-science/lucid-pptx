# Lucid PPTX

[![CI](https://github.com/beacon-of-science/lucid-pptx/actions/workflows/ci.yml/badge.svg)](https://github.com/beacon-of-science/lucid-pptx/actions/workflows/ci.yml)
![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)
![Python 3.10+](https://img.shields.io/badge/Python-3.10%2B-3776AB.svg)
![Platform](https://img.shields.io/badge/Platform-Windows%20%7C%20macOS%20%7C%20Linux-lightgrey.svg)

简体中文 | [English](./README.en.md)

一套给 AI 助手（Antigravity、Claude Code、Codex 等）用的 PPT 制作技能。它生成的每一页都是**原生可编辑的 PowerPoint（`.pptx`）**——文本框、原生图表、表格和流程图在 PowerPoint 里都能直接点开改，不是死图片，也不是只能看不能改的网页。

从零策划一整套汇报、把论文或笔记转成 PPT、套用学校或公司的 `.potx` 母版，或者对着现成的 PPT 只改某一页、某一行字，都可以直接交给它。

## 为什么不直接让 AI 写脚本做 PPT

直接喊模型生成 PPT，用两次就会撞上三个窝火问题：

1. **满眼“AI 味”模板套娃**：不管讲什么选题，做出来都是差不多的蓝紫或青绿卡片墙，字塞得满满当当，有时深色背景上还蹦出看不清的浅色字。
2. **改一句话毁掉一整页**：你只想改第 3 页的标题，它却把整页推倒重画；你在 PowerPoint 里刚手动挪好的框、补上的备注，下一轮修改全给冲掉了。
3. **科研汇报数字对不上号**：标题写“提升 12.4%”，图表画的是另一组数，前后页的样本量、试次总数自己打架。

Lucid PPTX 就是按正常人做 PPT 的规矩把这三件事兜住：**先想清楚再画，改哪动哪，数据算准再往页面上填。**

## 它是怎么做 PPT 的

```mermaid
flowchart LR
    A["1. 搞清用途，选风格和主色"] --> B["2. 拆大纲与每页分镜"]
    B --> C["3. 逐页生成原生图表与版面"]
    C --> D["4. 自动查错与（可选）导图复核"]
```

- **不写死默认配色，同一种颜色也能排出不同气质**：不靠固定模板硬套。你可以自己选颜色、给一张参考图让它取色，或者直接继承母版里的主题色；同一主色下，内置杂志风、学术汇报、咨询拆解、发布会大字四种不同的版面骨架，也能按你的要求定制风格。字体大小和对比度会自动把关，避开投影看不清的暗字和蚂蚁字。
- **按正常节奏推进，不瞎猜也不瞎问**：做正式汇报时，先定大纲和每页放什么，你点头了再逐页生成；赶时间可以直接让它一次做完；如果只想要一份提纲，它绝不会自作主张去生成 PPT 文件。
- **科研图表和结论同源**：做组会或答辩汇报时，图表数值、配对统计、效应量、混淆矩阵试次总数和标题里的数字从同一份数据算出来，还会提醒你别把模拟数据写成真实实验发现。
- **真能“只改这一下”，还护着你的手动微调**：改标题就只动标题框，改一张图不会碰旁边的表格；你锁住满意的页面后，就算调换了页码顺序也不会被误改。如果你自己在 PowerPoint 里手动挪过元素或加过备注，它会先对比差异提醒你，不会闷头覆盖。

## 做出来长什么样

### 同一种主色（`#1D4E5F`），四种不同的版面骨架

下面四页用了完全一样的主色，分别是杂志风（Editorial，适合故事与案例拆解）、学术风（Academic，适合论文与实验汇报）、咨询风（Consulting，适合方案与数据对比）和发布会风（Keynote，适合大字观点展示）。

![四种风格相同主色构图对比](./demos/style_grammar_comparison/style_comparison_sheet.png)

### 7 页脑电 / 脑机接口组会汇报实测

一套完整跑通的模拟学术汇报，原稿在 [`demos/academic_bci_showcase/academic_bci_showcase.pptx`](./demos/academic_bci_showcase/academic_bci_showcase.pptx)，所有统计指标、效应量与试次口径都由 [`demos/academic_bci_showcase/facts.json`](./demos/academic_bci_showcase/facts.json) 统一算出，页面上也标明了模拟数据性质。

![学术汇报 Contact Sheet](./demos/academic_bci_showcase/renders_final/contact_sheet.png)

## 安装与上手

### 准备环境

- **Python 3.10 或更高版本**
- 推荐装上 [`uv`](https://docs.astral.sh/uv/)，脚本会自动拉取 `python-pptx`、`matplotlib` 等依赖，不用自己折腾虚拟环境。
- **可选渲染复核**：本机如果装了 PowerPoint（Windows）或 LibreOffice，它会自动导出预览图和整册缩略图帮你检查排版；没装也能正常生成和检查 `.pptx`，不会报错卡住。

### 安装

一行命令安装（适用于支持 `skills.sh` 的宿主）：

```bash
npx skills add beacon-of-science/lucid-pptx
```

或者作为 Antigravity 插件直接克隆：

```bash
# macOS / Linux
git clone https://github.com/beacon-of-science/lucid-pptx.git ~/.gemini/config/plugins/lucid-pptx

# Windows PowerShell
git clone https://github.com/beacon-of-science/lucid-pptx.git "$env:USERPROFILE\.gemini\config\plugins\lucid-pptx"
```

<details>
<summary>其他安装方式（独立 Skill / 离线 ZIP 下载）</summary>

前往 [Releases 页面](https://github.com/beacon-of-science/lucid-pptx/releases) 下载对应发行包：

- `lucid-pptx-skill-v3.8.0.zip`：解压出 `lucid-pptx/` 文件夹，放到 `.agents/skills/`、`~/.claude/skills/`、`~/.codex/skills/` 或 `~/.gemini/config/skills/`。
- `lucid-pptx-plugin-v3.8.0.zip`：完整插件包，解压到 `~/.gemini/config/plugins/lucid-pptx/`。
- 同页提供 `SHA256SUMS.txt` 方便校验文件完整性。

</details>

### 装好以后怎么跟 AI 说

不用背任何命令，在新对话里直接提需求就行：

- `帮我做一份 8 页的组会汇报 PPT，讲分布式缓存热点治理，先列大纲给我看。`
- `根据这篇论文，套用桌面的 school_template.potx 做一份 10 分钟硕士答辩 PPT。`
- `把 report_v1.pptx 第 3 页的标题改成“核心实验结果”，这一页的图表和其他页都别动。`
- `我刚在 PowerPoint 里手动调过 rev_01.pptx 第 2 页的位置，你先看我改了哪，保留我的手调，再把副标题换成“终审版”。`

## 目录结构

```text
lucid-pptx/
├── plugin.json                        # 插件清单
├── skills/lucid-pptx/
│   ├── SKILL.md                       # 技能总入口
│   ├── references/                    # 9 份按需查阅的设计与操作手册
│   └── scripts/                       # PPT 生成、配色、检查、对比与渲染脚本
└── demos/
    ├── academic_bci_showcase/         # 7 页学术汇报案例
    ├── staged_workflow_demo/          # 3 页分阶段流程案例
    ├── style_grammar_comparison/      # 四种风格同色对比图
    ├── skill_behavior_eval/           # 24 场景行为评测框架
    ├── test_review_v37_12cases.py     # 12 项边界与修订保护回归
    └── test_v3_audit_regressions.py   # 36 项综合回归测试
```

<details>
<summary>开发者本地自检与回归测试</summary>

如果手动用 `pip` 安装了 `python-pptx`、`lxml`、`Pillow`、`matplotlib`、`numpy`，可以直接跑：

```bash
python -B skills/lucid-pptx/scripts/validate_skill.py
python -B demos/test_review_v37_12cases.py
python -B demos/test_v3_audit_regressions.py
```

使用 `uv` 时把 `python -B` 换成 `uv run`（或为测试脚本加上对应 `--with` 依赖）即可。

</details>

## License

[MIT License](./LICENSE) — Copyright (c) 2026 科学の灯塔
