# `lucid_kit.py` 逐页创作 SDK 参考手册

每个单页脚本 `<ws>/slides/slide_0K.py` 推荐显式声明页面类型与节奏角色，并实现 `build`：

```python
from lucid_kit import SlideCanvas

SLIDE_TYPE = "evidence"          # cover | section | content | evidence | closing
RHYTHM_ROLE = "evidence_chart"

def build(s: SlideCanvas) -> None:
    ...
```

## 1. 页面框架与 `12×8 SwissGrid`

- `s.set_header(kicker="...", title="结论句标题", tag="RQ1", subtitle="...")` → 自动按 `editorial` / `academic` / `consulting` / `keynote` 或 `custom`（`custom_frame` / `custom_block` / `minimal_none`）构图文法排版，返回 `body_top`。
- `s.set_footer(source="数据口径与来源：...")` → 自动填入逻辑页码 `K / N`。
- `s.set_notes("台下完整演讲稿...")` → 写入 PPT 演讲者备注。
- `s.set_bg(hex_color)` → 单页切换深底/纸底打造节奏换气。
- `g = s.grid(cols=12, rows=8, col_gap=18, row_gap=14)`
  - `g.box(col, row, col_span=1, row_span=1, pad=0.0)`（1-indexed）
  - `g.vsplit_x(left_end_col)` / `g.hsplit_y(top_end_row)`
  - 画细线请用 `s.add_hrule(x, y, w)` / `s.add_vrule(x, y, h)`（无 `s.add_line` 方法）

## 2. 四风格专属构图与通用原语

- `s.add_text(box, text, ...)` / `s.add_phrases(box, ["短语 1", "短语 2"])`
- `s.add_hero_metric(box, value="-74%", label="...", sub="...", value_pt=56)`（不再触发整页字数豁免！）
- `s.add_editorial_caption(box, text, lead="...")` — `editorial` 杂志式斜体侧栏图注
- `s.add_card(box, title="...", body="...", badge="...", role="alt"|"inverse"|"accent_soft")` — `consulting` 语义底块卡片
- `s.add_takeaway_bar(text, label="DECISION")` — `consulting` 底部结论锚定条
- `s.add_citation_strip(text)` — `academic` 证据口径与 DOI 标注栏
- `s.add_panel_label(box, "(a)")` — `academic` 多面板图组角标
- `s.add_statement(box, text, sub="...", size_pt=34)` — `keynote` 单句破题块
- `s.add_bleed_image(box, "assets/cover.jpg", focus=(0.5, 0.3), scrim="left", credit="...")` — 焦点无变形裁切 + 文字安全区渐层遮罩 + 来源留底

## 3. 语义色彩自由图解原语

- `n1 = s.add_node(box, title="...", sub="...", badge="01", role="muted"|"normal"|"focal"|"soft"|"dark"|"inverse"|"accent")`
  - `dark` / `inverse` 自动读取 `surface_inverse` + `on_surface_inverse`，在深色模式下自动翻转成浅底深字，绝不出现白底白字。
- `s.connect(n1, n2, direction="right"|"down", broken=False, focal=True)`
- `s.add_diagram(box, {"diagram_type": "pipeline_contrast"|"quadrant_2x2"|"process_flow"|"layered_stack", ...})`

## 4. 双栈数据可视化组件

- **原生表格**：`s.add_native_table(box, spec, title="...", caption="...")`（`academic_three_line` / `swiss_clean` / `modern_zebra`）
- **原生图表**：`s.add_native_chart(box, spec, title="...", caption="...")`（`column_clustered` / `column_stacked` / `bar_clustered` / `line_markers` / `doughnut` / `xy_scatter`）
- **300 DPI Matplotlib 科研图**：`s.add_matplotlib_figure(box, spec, title="...", caption="...")`
  - 通用图：`boxplot_jitter` / `line_ci_band` / `heatmap_matrix` / `waterfall` / `dumbbell`
  - 学术/EEG 专用图（详见 [academic_reporting.md](./academic_reporting.md)）：`erp_waveform` / `eeg_topomap` / `time_frequency` / `confusion_matrix` / `paired_scatter` / `ablation_comparison` / `multipanel_grid`

- **`.potx` / `.pptx` 母版占位符模式**（会清空原稿幻灯片用于重新填充）：
  - `s.use_template_layout(layout_index=1)`
  - `s.fill_placeholder_text(idx, text, ...)` / `fill_placeholder_table` / `fill_placeholder_chart` / `fill_placeholder_figure`
- **状态、审批、决策账本、6 模式修订（含版本继承/`--dry-run`）与多维 `diff` 命令**：
  - `uv run scripts/deck_cli.py status --workspace "<ws>"`（输出 6 态 `artifact_status`、`head_revision_id`、`dependency_graph` 与阻塞原因）
  - `uv run scripts/deck_cli.py approve --workspace "<ws>" --target storyboard`（显式确认 `outline` / `storyboard` / `all`）
  - `uv run scripts/deck_cli.py decision --workspace "<ws>" --action add --scope slide_01 --slide-id cover --kind hard_lock --rule "preserve_approved_cover"`（支持 5 种 `--kind`：`preference | project_constraint | local_approval | hard_lock | temporary_trial`）
  - `uv run scripts/deck_cli.py mark-revision --workspace "<ws>" --pages "2,5" --reason "..."`
  - `uv run scripts/deck_cli.py revise-page --workspace "<ws>" --page 2 --revise-mode patch_text --patch-spec '{"edits":[{"target_shape":"slide_title","new_text":"新标题"}]}' --out "<ws>/revised.pptx"`（连续修订省略 `--source-pptx` 自动接续最新 `head_pptx`；可加 `--dry-run` 预演、`--allow-branch-from-old` 分支、`--accept-external-edits` 接纳手改）
  - `uv run scripts/deck_cli.py diff --before "<orig.pptx>" --after "<revised.pptx>" --out "<ws>/build/diff.json"`（正交核验 `content_modified` / `layout_modified` / `style_modified` 与 `geometry_updated`）
