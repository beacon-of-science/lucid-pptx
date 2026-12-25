# 中断恢复、版本继承修订、`diff` 核验与故障处理手册

> **章节索引**：`§1` 状态与 6 态产物生命周期 · `§2` 六模式修订与版本继承链 · `§3` 多维 `diff` 核验 · `§4` 统一错误协议与故障处理

## §1 可信状态与产物生命周期（`RESUME`）

接手工作区、换模型或上下文压缩后，先运行：

```powershell
uv run scripts/deck_cli.py status --workspace "<ws>"
```

系统基于稳定 `slide_id`、源码与本地引用素材 SHA-256 指纹、大纲审批哈希、`revisions` **生效分支继承链**以及 `dependency_graph` 返回真实状态：

| 产物/状态字段 | 含义与正确动作 |
| :--- | :--- |
| `artifact_status == "completed"` | 产物存在且哈希与账本一致，可安全继续或交付 |
| `artifact_status == "missing"` / `OUTPUT_ARTIFACT_MISSING` | 历史修订产物已丢失或被移走；`completed_pages` 清空，绝不误报可交付，需恢复文件或显式分支重做 |
| `artifact_status == "externally_modified"` / `OUTPUT_EXTERNALLY_MODIFIED` | 交付 `.pptx` 被用户在 PowerPoint 等外部程序手改；**先跑 `diff` 看清用户改动**，获确认后才可传 `--accept-external-edits` 基于手改版继续 |
| `blocking_reason == "LOCKED_SLIDE_CHANGED"` | 已锁定 `slide_id` 的源码或素材发生变化；回退或请用户确认 `supersede`，禁止强跑 `assemble` |
| `blocking_reason == "OUTLINE_MODIFIED_AWAITING_REAPPROVAL"` | `01_outline.md` 在审批后被改动；重新确认并跑 `approve --target outline` |
| `superseded_revision_count` | 被分支操作淘汰的历史修订数（不计入当前 `completed_pages`） |

`status` 同时输出 `dependency_graph`（`nodes`、`invalidated_targets`、`preserved_approvals`），便于定位哪些下游产物受上游变更影响。

## §2 六模式修订与版本继承链（`REVISE`）

**关键原则：连续修订时，首次 `init` 传入 `--source-pptx`，后续 `revise-page` 默认省略 `--source-pptx`！** 系统会自动从 `head_pptx`（`head_revision_id`）接续，确保前一页修改不丢失。若显式传入了旧版本文件，CLI 会返回 `SOURCE_VERSION_CONFLICT` 拦截；只有用户确实想开新分支时才加 `--allow-branch-from-old`。

| `--revise-mode` | 适用请求 | 保护边界 |
| :--- | :--- | :--- |
| **`patch_text`** | 改标题或指定文本 | 原位克隆 `<a:rPr>` 替换文字，不动同页图表/图片/他框与其余页 |
| **`replace_asset`** | 换某页配图 | 原位置与 XML Z-order 换图并按焦点裁切 |
| **`update_chart`** | 改原生图表数据 | 原位 `chart.replace_data()` 保留配色与样式 |
| **`restyle`** | 刷新单页语义配色 | 保留正文、坐标、图表和图片 |
| **`rebuild_page`** | 整页重画 | 仅清空并按脚本重绘目标页，他页不动 |
| **`restructure`** | 重排或删除页面 | 拒绝重复索引（`DUPLICATE_SLIDE_INDEX`）；受 `--no-restructure`、`--allowed-pages`（禁越界删除/移动）与 `locked` 保护 |

**影响范围预演（`--dry-run`）**：大范围删除或重排前可先加 `--dry-run`，零副作用返回 `deleted_pages`、`moved_pages`、`affected_decisions`、`locked_conflicts` 与 `requires_rebuild`。

```powershell
# 1) 初始化（保留原稿用 --source-pptx；可用 --allowed-pages 与 --no-restructure 锁死边界）
uv run scripts/deck_cli.py init --workspace "<ws>" --task-type revise --source-pptx "<existing.pptx>" --primary "#1D4E5F"

# 2) 第 1 次修订（自动从初始 source_pptx 开始，生成 R001）
uv run scripts/deck_cli.py revise-page --workspace "<ws>" --page 1 --revise-mode patch_text --patch-spec '{"edits":[{"target_shape":"cover_subtitle","new_text":"终审版"}]}' --out "<ws>/rev_01.pptx"

# 3) 第 2 次连续修订（省略 --source-pptx，自动继承 R001 -> rev_01.pptx 生成 R002，不会覆盖第 1 页改动！）
uv run scripts/deck_cli.py revise-page --workspace "<ws>" --page 2 --revise-mode patch_text --patch-spec '{"edits":[{"target_shape":"slide_title","new_text":"新标题"}]}' --out "<ws>/rev_02.pptx"

# 4) 大范围结构调整前先跑 --dry-run 预演影响范围
uv run scripts/deck_cli.py revise-page --workspace "<ws>" --revise-mode restructure --patch-spec '{"keep_order":[1,3,2]}' --out "<ws>/reordered.pptx" --dry-run

# 5) 确实想基于旧版另起分支时显式加 --allow-branch-from-old（旧分支记录自动标为 superseded）
uv run scripts/deck_cli.py revise-page --workspace "<ws>" --source-pptx "<existing.pptx>" --allow-branch-from-old --page 2 --revise-mode patch_text --patch-spec '{"edits":[{"target_shape":"slide_title","new_text":"分支标题"}]}' --out "<ws>/branch_01.pptx"
```

## §3 多维差异核验（`diff`）

凡局部修订、外部手调接手或接力组装完成后，均以真实对比验证交付承诺：

```powershell
uv run scripts/deck_cli.py diff --before "<orig.pptx>" --after "<revised.pptx>" --out "<ws>/build/final_diff.json"
```

`diff` 分别计算并输出三个正交维度：`content_modified`（文字/超链接/图片内容/图表/表格/备注）、`layout_modified`（坐标/宽高/旋转/Z-order/群组，如水平移动 1 英寸会被检出 `geometry_updated`）、`style_modified`（背景/版式/填充/边框/裁切/run 字体字号加粗颜色），同时显式声明 `unchecked_attributes`（动画、切换、3D 场景、媒体播放属性）。

## §4 统一错误协议与故障处理表

CLI 失败时统一返回 `recoverable`、`requires_user_input`、`affected_slides`、`next_action` 四个机器可读字段：

| 错误类型 | `recoverable` / `requires_user_input` | 优先动作 |
| :--- | :---: | :--- |
| `DUPLICATE_SLIDE_INDEX` / `INVALID_SLIDE_INDEX` / `PATCH_TARGET_NOT_FOUND` | `true` / `false` | 按 `next_action` 修正输入索引或检查形状名后重试 |
| `SOURCE_VERSION_CONFLICT` | `true` / `false` | 省略 `--source-pptx` 自动接续最新 `head_pptx`，或确认开分支后再加 `--allow-branch-from-old` |
| `OUTPUT_EXTERNALLY_MODIFIED` / `OUTPUT_ARTIFACT_MISSING` | `false` / `true` | 先跑 `diff` 核对用户手改或确认缺失文件，禁静默覆盖 |
| `CONSTRAINT_OUT_OF_SCOPE` / `CONSTRAINT_RESTRUCTURE_FORBIDDEN` / `DECISION_LOCKED_SLIDE` / `LOCKED_SLIDE_CHANGED` | `false` / `true` | 跑 `status` 与 `decision --action list`，回退越界请求或请用户授权 `supersede` |
| 渲染器不可用 / 门禁失败 | 视错误而定 | 无渲染器传 `--renderer none` 并如实标注；门禁失败仅修报错页，禁滥用 `--relaxed` |
| 同一错误连续出现 ≥ 2 次 | — | 停下定位根因并如实汇报，禁原地无限重试或重建工作区 |
