# 最小可运行示例（两页完整工作区 + 单句微创修订）

> 仅在**首次调用 `lucid-pptx` CLI/SDK**、不确定必填参数，或连续发生参数/调用报错时读取。所有代码块均包含完整必填参数，可直接按顺序复制执行（Windows PowerShell 5.1 环境请将 `<skill>` 替换为技能目录，将 `uv` 换成 `uv run` 或绝对路径）。

## 1. 初始化两页工作区（`autonomous` 示例）

```powershell
uv run "<skill>/scripts/deck_cli.py" init `
  --workspace "<ws>" `
  --title "两页示例演示" `
  --task-type create `
  --style consulting `
  --mode light `
  --primary "#1D4E5F" `
  --execution-mode autonomous
```

## 2. 写入 `manifest_spec.json` 并锁定清单（含必填 `--workspace` 与 `--spec`）

将以下 JSON 保存到 `<ws>/manifest_spec.json`：

```json
[
  {"page": 1, "slide_id": "s01", "title": "示例封面", "slide_type": "cover", "rhythm_role": "cover_full_bleed", "script": "slides/slide_01.py"},
  {"page": 2, "slide_id": "s02", "title": "核心结论对比", "slide_type": "content", "rhythm_role": "evidence_comparison", "script": "slides/slide_02.py"}
]
```

运行 `plan --confirm`：

```powershell
uv run "<skill>/scripts/deck_cli.py" plan `
  --workspace "<ws>" `
  --spec "<ws>/manifest_spec.json" `
  --confirm
```

## 3. 编写两页最小脚本

`<ws>/slides/slide_01.py`：

```python
from lucid_kit import SlideCanvas

SLIDE_TYPE = "cover"
RHYTHM_ROLE = "cover_full_bleed"

def build(s: SlideCanvas) -> None:
    s.set_bg(s.sem["surface_inverse"])
    g = s.grid(12, 8)
    s.add_text(g.box(1, 2, 10, 2), "缓存架构改造将峰值延迟降低 74%", name="cover_title", size_pt=38, bold=True, color=s.sem["on_surface_inverse"])
    s.add_text(g.box(1, 4, 8, 1), "两页最小可运行示例 · 内部技术评审", name="cover_sub", size_pt=14, color=s.sem["on_surface_inverse_muted"])
    s.set_notes("开场说明本次评审只聚焦核心延迟下降与资源成本。")
```

`<ws>/slides/slide_02.py`：

```python
from lucid_kit import SlideCanvas

SLIDE_TYPE = "content"
RHYTHM_ROLE = "evidence_comparison"

def build(s: SlideCanvas) -> None:
    s.set_header(kicker="架构对比", title="两级缓存显著缩短 4 万 QPS 下的 P99 延迟", tag="KEY FINDING")
    g = s.grid(12, 8)
    s.add_node(g.box(1, 2, 5, 3), badge="改造前", title="单层 Redis", sub="高峰期 P99 达到 186 ms", role="muted")
    s.add_node(g.box(7, 2, 5, 3), badge="改造后", title="本地 + Redis", sub="高峰期 P99 降至 48 ms", role="inverse")
    s.set_footer(source="内部压测基准（示例数据）")
    s.set_notes("说明改造前后压测负载与命中率口径一致。")
```

## 4. 逐页构建、核对状态并组装

```powershell
uv run "<skill>/scripts/deck_cli.py" build-page --workspace "<ws>" --page 1
uv run "<skill>/scripts/deck_cli.py" build-page --workspace "<ws>" --page 2
uv run "<skill>/scripts/deck_cli.py" status --workspace "<ws>"
uv run "<skill>/scripts/deck_cli.py" assemble --workspace "<ws>" --out "<ws>/demo.pptx" --render-all
```

> 若目标环境无办公渲染器，给 `build-page` / `assemble` 传 `--renderer none`，并在交付说明中如实注明未执行视觉渲染复核。

## 5. 最小范围原位改字与 `diff` 验证示例

```powershell
uv run "<skill>/scripts/deck_cli.py" revise-page `
  --workspace "<ws>" `
  --source-pptx "<ws>/demo.pptx" `
  --page 2 `
  --revise-mode patch_text `
  --patch-spec '{"edits":[{"target_shape":"slide_title","new_text":"两级缓存将高峰期 P99 稳定在 48 ms"}]}' `
  --out "<ws>/demo_patched.pptx"

uv run "<skill>/scripts/deck_cli.py" diff `
  --before "<ws>/demo.pptx" `
  --after "<ws>/demo_patched.pptx"
```
