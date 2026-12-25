# 选题拆解、大纲、视觉节奏与三层验收规范

## 1. 阶段 3：`01_outline.md`（逻辑骨架）

先锁定**给谁看、散会后要记住哪一句话、用哪 3–5 幕论证**，再规划整册页数与信息形状：

```markdown
# <演讲标题> — 逻辑大纲

- **目标受众**：<例如：课题组导师 / 产品评审委员会>
- **核心结论（One-Liner）**：<唯一需要记住的判断>
- **执行模式**：<guided | fast | autonomous>
- **风格与色彩来源**：<style> / <mode> / <primary_hex> (<color_source>)

| 幕次 | 页码 | `slide_type` | `rhythm_role` | 结论句标题 | 计划视觉载体 |
| :--- | :--- | :--- | :--- | :--- | :--- |
| 开场 | 01 | `cover` | `cover_full_bleed` | <主标题> | 半出血摄影 / 极简封面 |
| 机理 | 02 | `content` | `mechanism_diagram` | <结论句> | 原生双轨拓扑图 |
| 证据 | 03 | `evidence` | `evidence_multipanel` | <结论句> | 300 DPI 多面板科研图组 |
| ... | ... | ... | ... | ... | ... |
```

## 2. 阶段 4：`02_storyboard.md` 与 `manifest.json`

### 整册视觉节奏规划

在分镜开头显式写出整册节奏序列，避免连续多页同构图或全册密度扁平：

```yaml
visual_rhythm:
  - cover_full_bleed
  - question_minimal
  - mechanism_diagram
  - evidence_chart
  - evidence_comparison
  - section_break
  - evidence_table
  - conclusion_statement
```

### 单页三栏文字稿（严禁制作痕迹混入投屏面）

```markdown
## Slide 02 [content / mechanism_diagram]：<完整结论句标题>

- **【投屏短语】（严控 <= 45 等效词，禁止“XXXX：长句”冒号排比）**
  - <短语锚点 1>
  - <短语锚点 2>
- **【视觉与配图方向】**
  - 载体：`<12×8 网格分配方案>`
  - 唯一焦点：`<哪个对象使用 accent，其余压灰>`
  - 图片/数据来源：`<real/simulated/schematic，注明版权或文献出处>`
- **【台下演讲词】（写入演讲者备注栏）**
  <完整的口语化讲稿与实验条件、局限说明。>
```

> **禁止制作痕迹上墙**：类似“（原生可编辑柱图）”“右键图表可点击编辑数据”“点击任意单元格修改”属于交付说明，不得出现在幻灯片标题或图注中。图注只用于交代实验条件、统计口径、误差带含义与结果限制。

### 确认后生成 `manifest.json` 与可选 `facts.json`

将审定后的页面清单写入 `<ws>/manifest.json`（可通过 `deck_cli.py plan --workspace <ws> --spec <json> --confirm` 生成），字段含 `page`、`slide_id`、`slide_type`（`cover|section|content|evidence|closing`）、`rhythm_role`、`script`、`allow_reuse`（默认 `false`）与 `confirmed`。`plan` 与 `assemble` 均会**立即**拦截非连续缺页（`MANIFEST_INVALID_SEQUENCE`）、重复 ID、重复引用同一脚本（`MANIFEST_DUPLICATE_SCRIPT`）；`assemble` 还会进一步拦截磁盘缺失脚本、未确认页与未登记脚本。

定量与学术汇报建议同步生成 `<ws>/facts.json`（`lucid-pptx.facts.v3.4`），锁定 `sample_size`、`class_count`、`trials_per_class`、`total_trials`、`data_nature` 与 `locked_metrics`，供 `layout_gate.py --facts` 在全册组装时自动复核跨页数值一致性。

## 3. L1 / L2 / L3 三层验收闭环

| 层级 | 核查内容 | 工具/手段 |
| :--- | :--- | :--- |
| **L1 结构层** | 缺页/重复 ID/重复脚本、显式页面类型、越界、碰撞、字号底线、空占位符、图片 DPI、渲染失败退出码 | `deck_cli.py assemble` + `layout_gate.py` |
| **L2 视觉层** | 组件级实际对比度（`LOW_TEXT_CONTRAST`）、投影最小字号（≥ `9.5pt`）、多面板拥挤度、文字截断、Contact Sheet 总览 | `layout_gate.py` + `render_qa.py` 生成的 `contact_sheet.png` 及单页 PNG 复核 |
| **L3 叙事与证据层** | 统计重算核验（$d_z$、中位差、Macro-F1、试次总数）、跨页事实一致性、数据性质红线、越界表述、视觉节奏与语言统一 | `evidence_engine.py` + `layout_gate.py --facts --academic-check` |
