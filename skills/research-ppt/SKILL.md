---
name: research-ppt
description: >-
  制作标准化科研与项目汇报 PPTX。动态发现当前已安装模版，引导用户选定模版后按结构化 JSON 规格确定性编译并完成视觉质检。
  触发场景：用户要求制作科研汇报 PPT、论文精读 PPT、阶段进展汇报、开题/答辩汇报或项目汇报 PPT。
---

# 科研与项目汇报 PPT 制作流程

> 本插件采用**模版热插拔**与**三层约束**设计：具体模版样式与槽位上限从 `themes/<id>/theme.yaml` 动态读取，格式硬底线由代码自动校验，本指南只保留长期不变的工作流与汇报原则。

## 第 0 步：动态列出并确认模版（必做）

1. 先获取当前可用模版清单（优先调用 MCP 工具 `list_templates`；若未挂载 MCP，在插件根目录运行 `python3 engine/cli.py list-themes`）。
2. 若用户未明确指定模版且可用模版 ≥ 2 套，**必须先用 `ask_question` 或简明列表让用户选择模版**；若仅剩 1 套则直接使用并告知用户。
3. 选定后，调用 `get_template_spec(theme_id)`（或 `python3 engine/cli.py theme-spec <id>`）按需读取该模版的参数、`guide.md` 与 `example.json`。

## 六条长期汇报原则（L2）

1. **先讲任务，再谈方法**：最迟第 1 页正文必须讲清“输入（形态与约束）→ 核心处理 → 目标输出”及适用范围，没读过原文也能看懂。
2. **忠于原文事实**：定义、公式、指标与失败样例严格依据原资料，不臆造数字、不强造脱离原意的比喻。
3. **方法与改进可见**：每页技术/实验页讲清机制，并用直观对比（如改进前 → 改进后、定量指标）证明收益。
4. **一页一主线，多原型混排**：1 个专题/模块占 1 页，交替搭配该模版提供的多种版式原型，避免连续多页机械重复。
5. **1:1 物理尺寸绘图，图文职责分离**：自绘图表/流程图必须先调用 `compute_slot_size`（或 CLI `slot-size`）拿到精确英寸槽位 `(w_in, h_in)`，以 `figsize=(w_in, h_in)`、`300 DPI` 1:1 绘制（禁止缩小导致蚂蚁字）；图内只放短标，完整解释交给原生 `≥ 16 pt` 文本。
6. **编译并逐页视觉验收**：每次产出都必须经过校验与逐页看图，清零错误、重叠、截断与可读性问题后再交付。

## 标准 4 步执行流

1. **内容拆解与版式规划**：结合所选模版 `guide.md` 规划逐页结构；仅在用户明确要求封面时，通过顶层 `"cover": {...}` 或 `"layout": "cover"` 添加封面页（默认无致谢尾页、无演讲者备注）。
2. **准备与精算配图资产**：审查原图清晰度与裁切；需自绘图表或非标准拓扑流程图时，按所选模版色板与 `compute_slot_size` 算出的 1:1 物理尺寸绘制高清图。
3. **编写 DeckSpec JSON 并一键编译校验**：
   - 优先调用 MCP `build_and_verify(spec_path, output_path, preview_dir)`；
   - 或运行 `python3 engine/cli.py build <spec.json> <output.pptx> --verify-dir <png_dir>`。
   - 根据引擎返回的 L1/L3 预检与 OOXML/字号/缩放审计结果修复全部报错与合理警告。
4. **逐页视觉与语义审稿**：用 `read_file` 逐页检查 `slide_N.png`；多页复杂汇报建议额外调用 `ppt-reviewer` 子代理对照 `guardrails/active.yaml` 独立挑刺，修完再复验交付。

## 共享块原语速查（所有模版通用）

所有文本槽均支持行内 `**加粗**` 与 `==主题色高亮==`；内容块放在卡片 `blocks[]` 中，图片块按 `weight` 分配弹性高度，文本块自动估算固有高度：

| `type` | 用途 | 关键字段 |
| :--- | :--- | :--- |
| `figure` | 单张居中大图 | `image` / `placeholder`, `title`, `caption`, `border`, `crop`, `scale_bar`, `highlight_note`, `labels` |
| `figure_row` | 横向多图对比行 | `items[]`（含 `image`/`subtitle`/`overlay_label`/`caption`）, `separator` (`plus`/`arrow`/`double_arrow`), `bottom_caption` |
| `figure_mosaic` | 1 主图 + 网格小图 | `main_image`, `rows`, `cols`, `grid_images[]`, `title_position` |
| `bullets` | 结构化要点列表 | `items[]`（字符串或 `{lead, text}`）, `bullet_style` (`none`/`arrow`/`dot`/`check`/`numbered`), `panel_bg`, `side_tag`, `font_size_pt` (`≥16`) |
| `flow_callout` | 问题 → 箭头 → 方案框 | `top_text`, `bottom_text`, `arrow_color` |
| `text_banner` | 居中短结论条 | `text`, `bullet`, `bold`, `align`, `bg` |
