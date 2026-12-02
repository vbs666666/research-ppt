---
name: ppt-theme-manage
description: >-
  管理 research-ppt 插件的汇报模版与可演进规则：新建模版、为已有模版补充布局原型、升级视觉参数、热插拔删减模版并去敏打包分享，以及维护或退场 L3 模型纠偏规则。
  触发场景：用户要求新建/仿制 PPT 模版、修改或升级某个模版、删除模版后分享给他人，或整理/精简 PPT 约束规则。
---

# PPT 模版管理与规则演进指南

> 本技能专用于维护插件本身（日常做 PPT 请走 `research-ppt`）。所有模版均位于插件 `themes/<theme_id>/` 下，**100% 物理自包含，严禁在核心引擎或主 `SKILL.md` 中硬编码任何模版名**。

## 一、新建一套模版

当用户提供参考 PPTX、截图或风格描述要求新增模版时，按以下 5 步执行：

1. **复制脚手架**：将 `themes/_skeleton/` 复制为 `themes/<new_id>/`（小写英文/下划线，如 `conference`、`corporate`）。
2. **编写唯一真相源 `theme.yaml`**：填写 `id`、`name`、`aliases`、`description`、`recommended_for`、色板 `palette`、`master_colors`、`cover_palette`、字号阶梯 `typography`（严格满足 `min_global_pt >= 14`、`min_body_pt >= 16`）、槽位上限 `limits` 与 `layouts`。
3. **实现独立渲染器 `renderer.py`**：继承 `engine.core.base_theme.BaseThemeRenderer`，实现：
   - `build_slide(...)`：绘制该模版专属页眉、页脚与布局骨架，卡片内部直接复用 `engine.core.blocks.layout_and_render_blocks`；
   - `compute_slot_sizes(...)`：返回每张图插槽的真实 `(w_cm, h_cm, w_in, h_in)`；
   - （可选）`customize_layout_xml(...)`：若母版需要固定装饰条或标题占位符则重写，否则继承默认纯净空白母版；
   - （可选）`validate_slide(...)`：补充该模版特有的静态预检。
4. **补齐文档与样例**：撰写精简的 `guide.md`（≤ 1 屏纯中文）与通过全部预检的 `example.json`。
5. **生成母版并端到端自检**：
   ```bash
   python3 engine/cli.py make-template --theme <new_id>
   python3 engine/cli.py build themes/<new_id>/example.json /tmp/test_<new_id>.pptx --strict --verify-dir /tmp/test_<new_id>_png
   ```
   用 `read_file` 检查生成的每张 PNG，确认视觉与参考稿一致且 0 报错。

## 二、补充与升级已有模版

- **调配色 / 字号 / 槽位字数上限**：只改 `themes/<id>/theme.yaml` → 执行 `make-template --theme <id>`（更新母版）→ 跑 `example.json` 回归验证。
- **新增一种版式原型（如双栏对比、时间轴、架构页）**：在 `themes/<id>/renderer.py` 中增加布局分发分支，同步在 `theme.yaml` 的 `layouts` 与 `guide.md` 记录用法，并向 `example.json` 加一页样例回归测试。
- **公共块能力增强**（如所有模版都需要的表格块、双轴图注）：才修改 `engine/core/blocks.py`，保持所有模版共享受益。

## 三、删减模版与去敏打包分享

- **直接手动删除**：直接删除 `themes/<不需要的模版>/` 整个文件夹即可，插件动态扫描机制保证零残留、零报错。
- **一键打包分享（推荐）**：调用 MCP `manage_theme(action="export_plugin", out_dir=..., exclude_themes=[...])` 或运行：
  ```bash
  python3 engine/cli.py export <目标目录> --exclude <私密模版id>
  ```
  命令会自动排除指定模版与缓存文件，并对导出目录自动执行加载与自检，确保对方拿到即用。

## 四、改进分流与规则防膨胀（必守纪律）

以后每次使用中发现新问题，**严禁直接往主 `SKILL.md` 末尾堆规则**，按以下 4 路分流：

| 问题性质 | 归属位置 | 做法 |
| :--- | :--- | :--- |
| 单模版独有的视觉或版式问题 | `themes/<id>/` | 改该模版的 `theme.yaml` / `renderer.py` / `guide.md` |
| 客观可量化的硬格式/几何底线 | **L1 代码层** `engine/core/validator.py` 或 `verifier.py` | 写进程序校验直接报错，不占文档字数 |
| 当前代模型偷懒/爱犯的通病 | **L3 纠偏层** `guardrails/active.yaml` | 新增一条结构化记录（写明 `check_mode` 与 `retire_criteria` 退场条件） |
| 极少数跨代普适的汇报方法论 | **L2 主原则** `skills/research-ppt/SKILL.md` | 在现有 6 条内**改写精炼**，锁死主文档总行数不涨 |

### L3 规则定期“瘦身退场”

当切换到更强的新基座模型后：
1. 在 `guardrails/active.yaml` 中把怀疑已多余的条目改为 `enabled: false`；
2. 跑 2–3 次真实汇报任务（或由 `ppt-reviewer` 审稿抽检）；
3. 若问题不再复现，将该条目移至 `guardrails/archived.yaml` 留档并从 `active.yaml` 删除。
