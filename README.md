# `research-ppt` — Modular Research & Project Presentation PPT Plugin

一个面向科研汇报、论文精读、开题答辩与工程项目汇报的**模块化 Antigravity 插件与确定性 PPTX 编译引擎**。

核心设计围绕三个工程原则：
1. **模版 100% 热插拔解耦**：每个模版独占 `themes/<id>/` 一个文件夹（含 `theme.yaml`、`renderer.py`、`base.pptx`、`guide.md`、`example.json`），核心引擎与主 `SKILL.md` 零硬编码；**新增模版 = 复制脚手架，删除模版 = 直接删文件夹**。
2. **三层可演进约束体系**：把“永久不变的格式契约（L1 代码强校验）”、“长期普适的汇报原则（L2 极简主文档）”与“针对当前代基座模型的防呆补丁（L3 `guardrails/active.yaml` 可开关/可退场）”彻底隔离，杜绝文档越改越膨胀。
3. **编译 + 质检 + 独立审稿闭环**：内置零外部依赖 Stdio MCP Server、1:1 物理槽位尺寸计算器（彻底消灭图表缩小蚂蚁字）、OOXML/字号/缩放审计与独立只读审稿子代理 `ppt-reviewer`。

---

## 目录结构

```text
research-ppt/
├── plugin.json                     # Antigravity 插件清单
├── mcp_config.json                 # 本地零依赖 Stdio MCP Server 配置
├── skills/
│   ├── research-ppt/SKILL.md       # 制作与编译主入口（极简纯中文，零模版硬编码）
│   └── ppt-theme-manage/SKILL.md   # 独立模版管理（新建、升级、去敏导出、L3 规则退场）
├── agents/
│   └── ppt-reviewer.md             # 独立视觉与内容审稿 Subagent
├── guardrails/
│   ├── active.yaml                 # L3 当前生效的模型纠偏清单（可开关、可退场）
│   └── archived.yaml               # 已随基座升级淘汰的规则归档
├── engine/
│   ├── core/                       # 无状态 OOXML 原语 / 共享块 / 封面 / 校验器 / 质检器
│   ├── registry.py                 # 动态模版发现与加载器
│   ├── builder.py                  # Deck 编译、1:1 槽位计算、去敏打包导出
│   ├── cli.py                      # 统一命令行入口
│   └── mcp_server.py               # 纯 Python 标准库 JSON-RPC 2.0 Stdio MCP Server
└── themes/
    ├── _skeleton/                  # 新建模版脚手架
    └── general/                    # 内置通用学术汇报模版（学术蓝 #01498B，无 logo）
```

---

## 快速安装

### 1. 安装 Python 依赖

```bash
pip install -r requirements.txt
```

> 如需自动 OOXML 校验与逐页高清 PNG 截图渲染，建议同时安装 `officecli`。

### 2. 作为 Antigravity 插件使用

- **项目级安装**：克隆到 `<你的项目>/.agents/plugins/research-ppt`
- **全局安装**：克隆到 `~/.gemini/config/plugins/research-ppt`

安装后 Antigravity 会自动发现 `research-ppt`、`ppt-theme-manage`、`ppt-reviewer` 与本地 MCP 工具（`list_templates`、`get_template_spec`、`compute_slot_size`、`validate_spec`、`build_and_verify`、`manage_theme`）。

---

## 常用 CLI 命令

```bash
# 查看当前已安装模版
python3 engine/cli.py list-themes

# 生成/刷新全部模版母版 base.pptx
python3 engine/cli.py make-template --theme all

# 计算单页配图 1:1 物理尺寸（供 matplotlib/Pillow 直接设 figsize）
python3 engine/cli.py slot-size general themes/general/example.json --slide-index 3

# 预检 + 编译 + OOXML/字号/缩放校验 + 导出逐页预览 PNG
python3 engine/cli.py build themes/general/example.json /tmp/out.pptx --verify-dir /tmp/out_png

# 剔除私有模版并打包分享给他人（也可直接手动删掉 themes/<id>/）
python3 engine/cli.py export /tmp/share-research-ppt --exclude <私有模版id>
```

---

## 扩展自定义模版

1. 复制 `themes/_skeleton/` 为 `themes/<new_id>/`（如私有模版不想提交到 Git，可命名为 `themes/private_<name>/`，已被 `.gitignore` 自动忽略）。
2. 编辑 `theme.yaml`（色板、字号阶梯、槽位上限）、`renderer.py`（继承 `BaseThemeRenderer`）、`guide.md` 与 `example.json`。
3. 运行 `python3 engine/cli.py make-template --theme <new_id>` 并用 `build --strict --verify-dir` 验证即可。

---

## License

[MIT](./LICENSE)
