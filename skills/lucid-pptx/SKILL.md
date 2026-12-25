---
name: lucid-pptx
description: >-
  Create, redesign, or edit native editable PowerPoint presentations (.pptx).
  Use for presentation outlines, slide storyboards, speaker notes,
  document-to-slide conversion, corporate or academic template filling,
  targeted slide revisions, and resuming existing presentation projects.
  Also use for PPT 制作、答辩汇报、组会演示、PPT 美化、母版套用和逐页修改.
  Exclude requests for HTML-only web slide decks.
---

# Lucid PPTX (`lucid-pptx`) — 决策、编排与原生 PPTX 执行技能

让 AI 像**策划人、编辑、设计师、工程师与项目负责人**一样做 PPT：先识正交意图与强制约束，按有限自由裁量决策，依托稳定 `slide_id` 与集中守卫执行，并以客观差异核验交付。

## 一、正交任务路由（Step 0）

6 个名称仅是快捷入口，内部统一正交组合为 `operation`（`create|revise|plan`）+ `content_source`（`scratch|document|existing_deck`）+ `design_source`（`preset|custom|template|existing_deck`）+ `deliverables` + **工具强制执行**的 `constraints`（`--allowed-pages`、`--target-pages`、`--no-restructure`、`--preserve-outline`）。

| 快捷入口 | 典型请求 | 关键规则 |
| :--- | :--- | :--- |
| **`CREATE`** | “做一份 AI 发展史 PPT” | 简报 → 风格与色 → 大纲 → 分镜 → 逐页生成 → 组装 |
| **`TRANSFORM`** | “把论文 / 纪要做成汇报” | 提炼主张与证据链；带固定大纲时加 `--preserve-outline` |
| **`TEMPLATE`** | “用 `.potx` / `.pptx` 母版” | 先嗅探并继承母版主题色；缺失指定母版时停止并索要 |
| **`REVISE`** | “只改第 2 页标题/图/图表” | 默认最小模式并自动继承最新 `head_pptx`；大改前可 `--dry-run`，防冲掉手改 |
| **`RESUME`** | “继续昨天没做完的工作区” | 先跑 `deck_cli.py status`，按稳定 `slide_id`、SHA-256 脏页与冲突阻断续做 |
| **`PLAN`** | “先列大纲” / “基于旧 PPT 写重构大纲” | **即便同时传入 `--source-pptx`，`operation` 仍为 `plan`**，免选色且禁止编译 `.pptx` |

## 二、执行模式与有限自由裁量

- **`guided`（默认）**：关键节点简短确认；**`fast`**：复用已知信息合并确认缺失项；**`autonomous`**：用户要求直接生成时少问快跑并披露关键选择。
- **有限自由裁量原则**：可安全推断 → 直接推断；有合理默认值 → 自主决定并披露；非关键缺口 → 先做可独立完成部分；**缺失决定任务能否成立的硬输入（如未提供的指定模板）或锁定决策冲突 → 必须停下说明并等待输入**，禁止靠脑补硬造。

> 跨平台说明：确认选项优先用宿主结构化提问能力，纯 CLI 输出编号选项；复核渲染图优先用宿主看图能力。

## 三、稳定身份、三层约束与强制守卫

1. **硬性约束（由 `validate_operation` 在 CLI 统一拦截）**：`PLAN` 禁编 `.pptx`；`--allowed-pages` / `--target-pages` 越界拦截；`--no-restructure` / `--preserve-outline` 禁重排；`deck_cli.py decision` 锁定的 **`slide_id` 跟随实际页面而非固定页码**，在 `build-page` / `revise-page` / `restructure` / `assemble` 全部生效。
2. **默认策略（可按需偏离）**：五阶段、`12×8` 网格、四预设风格（遇蓝图/复古/展览等风格用 `--style custom`）。
3. **创作建议（看语境判断）**：留白、句式、单页密度与视觉节奏。

## 四、按需读取手册与章节索引（可只读对应章节）

| 何时读取（及推荐章节） | 手册 | 跳过条件 |
| :--- | :--- | :--- |
| 简报与自由裁量（`§1`）、正交约束（`§2`）、决策账本（`§3`） | [task_routing_and_brief.md](./references/task_routing_and_brief.md) | 纯单页代码微调 |
| 首次调用 CLI/SDK、不熟必填参数或连续报错 | [minimal_example.md](./references/minimal_example.md) | 已熟悉 CLI/SDK 或仅做 `PLAN` |
| 大纲、分镜与“视觉翻译”判断 | [visual_decisions.md](./references/visual_decisions.md) | 纯修复脚本报错 |
| 预设风格、`custom` 风格或定色系 | [style_and_color_guide.md](./references/style_and_color_guide.md) | 仅列文字大纲（`PLAN`） |
| 配图策略、焦点裁切与版权署名 | [image_direction.md](./references/image_direction.md) | 纯数据表格页 |
| 推进 `01_outline.md`、`02_storyboard.md` 与 `manifest.json` | [workflow_and_storyboard.md](./references/workflow_and_storyboard.md) | 仅改存量单页文字 |
| 写 `slides/slide_*.py`、查 SDK 签名或 CLI 命令 | [lucid_kit_api.md](./references/lucid_kit_api.md) | `PLAN` 未开始编码 |
| 状态与冲突（`§1`）、6 修订模式（`§2`）、`diff` 核验（`§3`）、故障处理（`§4`） | [revision_and_recovery.md](./references/revision_and_recovery.md) | 全新 `CREATE` 且未出错 |
| 学术答辩、科研组会、实证基准汇报 | [academic_reporting.md](./references/academic_reporting.md) | 非科研/商业/创意汇报可跳过 |

## 五、各路由完成条件（DoD）与质量门禁

- **`PLAN`**：要求的大纲/提案已交付，且无额外编译出的 `.pptx`。
- **`CREATE`**：`assemble` 门禁通过（无缺页/重复脚本/越界/低对比度），按渲染器状态如实交付或披露 `SKIPPED_NO_RENDERER` / `RENDER_FAILED`。
- **`TRANSFORM`**：原材核心事实、数字与局限得到覆盖，无凭空捏造。
- **`TEMPLATE`**：指定母版被无损继承，未篡改原母版样式。
- **`REVISE`**：以 `deck_cli.py diff` 核验目标修改已完成且未授权页面/元素无变化，已记录修订账本。
- **`RESUME`**：先经 `status` 识别脏页/素材变更/大纲漂移/锁定冲突，补齐剩余工作并保留既有有效决定。

快速自检：`python scripts/validate_skill.py`
