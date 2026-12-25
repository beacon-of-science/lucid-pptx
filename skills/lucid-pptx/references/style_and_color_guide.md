# 风格构图文法与动态语义色彩规则

## 1. 四种风格的构图文法差异（同色系下仍一眼可辨）

风格与主题色彻底解耦。即使使用完全相同的 `--primary` 主色，四种风格也会呈现不同的页面骨架、标题语法与辅助组件：

| 风格 (`--style`) | 页头语法 (`header_grammar`) | 典型构图与视觉语言 | 默认表格 | 专属辅助 API |
| :--- | :--- | :--- | :--- | :--- |
| `editorial` | 左上短强调横杠 + 杂志角标 + 跨栏大标题（25pt） | 非对称 4:8 构图、大幅摄影、斜体杂志图注、克制发丝线 | `swiss_clean` | `s.add_editorial_caption()` |
| `academic` | 软底章节标签 `[RQ1]` + 结构化节号 + 全宽实线（1.15pt） | 问题-方法-证据链条、多面板科研图组、底部文献口径条 | `academic_three_line` | `s.add_citation_strip()`, `s.add_panel_label()` |
| `consulting` | 左侧 4pt 竖向结论锚柱 + 右上反色状态徽章（无顶横线） | 结论先行、微底块卡片矩阵、决策权衡对比、底部结论条 | `modern_zebra` | `s.add_card()`, `s.add_takeaway_bar()` |
| `keynote` | 无分割线、宽边距（58pt）、极端字号落差（30pt+） | 全屏图片/深暗底、单句叙事揭示、高密度视觉停顿 | `swiss_clean` | `s.add_statement()` |
| `custom` | 由 `--style-overrides` 自由指定（`custom_frame` / `custom_block` / `minimal_none`） | 复古报刊、工业蓝图、包豪斯几何、博物馆展览或企业品牌规范 | 可覆写 | 按需组合自由原语 |

### 四个常用 `custom` 风格配方示例

通过 `init --style custom --style-overrides '<json>'`（或写入 `<ws>/custom_style.json`）自由扩展：

| 风格灵感 | 推荐 `mode` / `primary` | `header_grammar` | 核心覆写与视觉抓手 |
| :--- | :--- | :--- | :--- |
| **工业蓝图风** | `dark` / `#38BDF8` | `custom_frame` | 双细线框式页头 + 等宽技术角标（`mono=True`）+ `card_border_pt: 0.9` |
| **复古报刊风** | `paper` / `#7C2D12` | `custom_frame` | 双横线刊头 + 窄边距分栏 + `table_style: "swiss_clean"` |
| **包豪斯几何风** | `light` / `#B91C1C` | `custom_block` | 粗几何色块页头 + 强网格对齐 + 高对比纯色块 |
| **博物馆展览风** | `dark` / `#D6B98C` | `minimal_none` | 零框线大留白（`margin_x_pt: 64`）+ 作品居中 + 克制斜体展签 |

## 2. 语义色彩 Token 与组件级 WCAG 校准

`palette_engine.py` 在 `light`、`paper`、`dark` 三种模式下不再硬编码任何 `#FFFFFF` 或 `#D4D4D8` 文字色，全部通过成对语义 Token 保证对比度达标：

- `surface` / `on_surface`（≥ `7.0:1`）
- `surface_alt` / `on_surface_alt`（≥ `7.0:1`）与 `on_surface_muted`（≥ `4.6:1`）
- `surface_inverse` / `on_surface_inverse`（≥ `7.2:1`）：在 `light`/`paper` 模式下为深炭底配浅字；在 **`dark` 模式下自动翻转为浅色反色实体配深字**，彻底消灭暗底白底白字故障
- `on_surface_inverse_muted`（≥ `4.8:1`）与 `on_surface_inverse_accent`（≥ `4.7:1`）
- `accent`（对 `bg` ≥ `4.6:1`）
- `accent_fill` / `on_accent`（≥ `4.5:1`，自动在 `#FFFFFF` 与 `#0F1115` 间择优并微调填充明度）
- `accent_soft` / `on_accent_soft`（≥ `4.8:1`）

`layout_gate.py` 会直接解析 `.pptx` 中每个文本框、表格单元格和图表的实际填充与前景文字色，发现常规字 `< 4.5:1` 或大字 `< 3.0:1` 时立即报 `LOW_TEXT_CONTRAST` 硬错误。

## 3. 零固定主题色与来源追溯 (`color_source`)

引擎已彻底删除所有 `#1E3A8A` 等固定默认回退色，仅接受四种显式来源：

1. `user_specified` — 用户直接给出 `--primary <#HEX>`
2. `image_extracted` — 从 `--from-image <path>` 参考图提取到有效高饱和色相
3. `template_inherited` — 从 `--template <.potx/.pptx>` 的 `theme1.xml` 无损继承
4. `authorized_auto` — 用户显式传入 `--allow-auto-color` 授权按选题动态派生

若上述四者均未满足，CLI 返回 `PENDING_COLOR_SELECTION`（退出码 `2`）及 4 个异色相候选方向，绝不擅自写死默认蓝色。
