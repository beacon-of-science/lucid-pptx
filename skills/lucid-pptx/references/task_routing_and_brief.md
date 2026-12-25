# 任务路由、正交约束、有限自由裁量与决策账本

> **章节索引**：`§1` 需求简报与有限自由裁量 · `§2` 正交任务画像与强制约束 · `§3` 稳定 `slide_id` 与多轮决策账本

## §1 需求简报（Creative Brief）与有限自由裁量

```yaml
brief:
  audience: 面向谁（导师评委 / 高管决策层 / 客户 / 公众）
  objective: 希望听众理解或记住什么
  occasion: 使用场合（组会 / 答辩 / 路演 / 内部复盘 / 课堂）
  duration: 演讲时长（通常 1–1.5 分钟/页）
  materials: 已有材料（论文、纪要、旧 PPT、表格、图片、模板）
  constraints: 强制约束（固定大纲、限定修改页、禁重排、锁定页等）
  expected_action: 散会后希望听众采取什么行动
```

**统一裁量规则（平衡自主性与用户控制）：**

| 信息性质 | 模型行为 |
| :--- | :--- |
| 可以安全推断（如答辩场合推断受众为评委） | 直接推断填入简报，不重复追问 |
| 可采用合理默认值（如未指定字号/网格密度） | 自主决定并在交付时披露选择 |
| 缺失但不影响其他步骤（如缺个别参考图） | 先完成可独立推进部分，标注待补项 |
| **缺失且直接决定任务能否成立**（如点名套用学校模板却未给文件） | **立即停下并集中提问，严禁凭空伪造模板** |
| 用户明确禁止改变或已锁定（`locked`） | 原样保留，遇冲突等待有效授权 |

## §2 正交任务画像与强制约束

真实请求往往正交叠加多个维度（例如“阅读已有 PPT 仅列重构大纲”或“用论文 + 学校模板 + 保留我的 5 页大纲直接生成”）。`deck_cli.py init` 将其拆分为彼此独立的字段：

```yaml
task_profile:
  operation: create | revise | plan        # 用户要做什么动作
  content_source: scratch | document | existing_deck
  design_source: preset | custom | template | existing_deck
  execution_mode: guided | fast | autonomous
  scope: full_deck | selected_slides | outline_only
  deliverables: [outline] | [revised_pptx, diff_report] | [outline, storyboard, pptx]
```

**核心优先级裁决：**
1. 用户提供 `--source-pptx` 作为参考材料**不等于**修改该文件：`--task-type plan --source-pptx old.pptx` 始终保留 `operation: plan`、`content_source: existing_deck`，禁止执行 `build-page` / `revise-page` / `assemble`。
2. **`--template` 与 `--source-pptx` 语义分离**：`--template` 清空母版示例页并继承样式；`--source-pptx` 用于阅读诊断或原位修订并保留原稿。

### 描述性信息 vs 工具强制约束

| 类别 | 字段 / 参数 | 生效机制 |
| :--- | :--- | :--- |
| 描述性信息 | `audience` / `content_source` / `design_source` | 指导模型创作与判断 |
| **强制性约束** | `--allowed-pages` / `--target-pages` | 写入 `allowed_pages` 与 `allowed_slide_ids`；越界改页返回 `CONSTRAINT_OUT_OF_SCOPE` |
| **强制性约束** | `--no-restructure` / `--preserve-outline` | 置 `allow_restructure: false`；`restructure` 或改动 `plan` 页数/顺序均返回 `CONSTRAINT_RESTRUCTURE_FORBIDDEN` |
| **强制性约束** | `operation: plan` | 任何编译/改写 `.pptx` 操作均返回 `PLAN_OPERATION_FORBIDDEN` |
| **强制性约束** | `locked` 决策（绑定 `slide_id`） | 在 `build-page` / `revise-page` / `restructure` / `assemble` 全部拦截 |

常用复合初始化命令：

```powershell
# 例 1：阅读现有 PPT 仅策划重构大纲（不改原稿、免选色）
uv run scripts/deck_cli.py init --workspace "<ws>" --task-type plan --source-pptx "<legacy.pptx>"

# 例 2：只允许修改第 1 页且禁止重排
uv run scripts/deck_cli.py init --workspace "<ws>" --task-type revise --source-pptx "<existing.pptx>" --allowed-pages "1" --no-restructure --primary "#1D4E5F"

# 例 3：基于论文 + 模板 + 固定大纲自主直出
uv run scripts/deck_cli.py init --workspace "<ws>" --task-type transform --template "<school.pptx>" --preserve-outline --execution-mode autonomous
```

## §3 稳定 `slide_id` 与多轮决策账本

所有锁定、修订历史与构建指纹均优先绑定**稳定 `slide_id`**（并在保存后的 `.pptx` `<p:cSld name="lucid:id=...">` 中烙印持久化），不依赖会随重排漂移的页码。同时用 `--kind` 区分 5 种决定性质，避免把“局部认可”误当“硬锁定”：

| `--kind` | 典型用户表达 | 默认 `status` | 是否阻塞后续修改 |
| :--- | :--- | :---: | :---: |
| `preference` | “我喜欢简洁一些” | `active` | 否（作为审美偏好保留） |
| `project_constraint` | “整个项目别用渐变” | `active` | 指导全局约束 |
| `local_approval` | “第 3 页这样就很好” | `active` | 否（记录基线哈希，允许后续获准微调） |
| `hard_lock` | “第 3 页以后绝对不准动” | `locked` | **是**（全路径拦截） |
| `temporary_trial` | “这次先用深色试试” | `active` | 否（标记临时尝试） |

```powershell
# 硬锁定（绑定稳定 slide_id）
uv run scripts/deck_cli.py decision --workspace "<ws>" --action add --scope slide_02 --slide-id core_findings --kind hard_lock --rule "preserve_core_findings" --source user_explicit

# 局部认可（不升级为硬锁，方便后续获准微调）
uv run scripts/deck_cli.py decision --workspace "<ws>" --action add --scope slide_03 --slide-id evidence_p3 --kind local_approval --rule "layout_approved_for_now" --source user_approved

# 查看当前全部决策与 slide_registry
uv run scripts/deck_cli.py decision --workspace "<ws>" --action list

# 用户明确推翻旧决定时，用 supersede 解除旧锁并登记新规则
uv run scripts/deck_cli.py decision --workspace "<ws>" --action supersede --decision-id D01 --slide-id core_findings --rule "allow_refresh" --decision-status active
```
