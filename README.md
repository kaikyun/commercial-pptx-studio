# commercial-pptx-studio

面向商用虚拟商品交付的 **16:9 原生可编辑中文 PowerPoint（`.pptx`）模板端到端生产 Skill**，支持按「`[岗位/场景]` × `[视觉风格]`」参数化执行，兼容 Antigravity、Codex、Claude Code、DeepSeek Harness 等遵循开放 Agent Skills（`SKILL.md`）规范的本地 AI 工具。

## 核心特性

- **参数化通用流水线**：输入如「`输出一个【产品经理季度复盘】的模板，采用【S05 Apple Keynote Bento 风】`」，自动解析岗位、风格、页数、多皮肤与免责标注开关（默认关闭）。
- **细粒度 7 道人工确认门禁**：角色卡 → 模块清单 → 全虚构闭环验算数据底稿 → 风格与环境参数 → 逐页大纲 → 4 页样张定调 → 真机验收放行。
- **买家真可编辑工程标准**：12 栏瑞士网格 + `L01`–`L12` 命名中文母版版式 + 语义 `PH_*` 占位符 + 100% `schemeClr` 主题色槽 + 原生内嵌 `.xlsx` 图表与三线表 + 思源宋体/黑体 CN（SIL OFL 1.1）`Hans`/`Hant` 绑定。
- **开箱即用质量验收引擎**：内置 Apache-2.0 OOXML 主题引擎与 39 项 XSD Schema 校验器，配套 `env_check.py`、`polish_ooxml.py`、`verify_deck.py`（V01–V25）、`test_theme_swap.py`（V23/V24 一键换肤换字）与 `generate_theme_skins.py`。

## 目录结构

```text
commercial-pptx-studio/
├── SKILL.md                      # 技能主入口（触发定义、参数解析、7 道门禁标准流程）
├── THIRD_PARTY_NOTICES.md        # 第三方开源协议归属声明
├── references/
│   ├── workflow-and-gates.md     # 门禁审核清单、数据闭环验算与版本红线
│   ├── style-catalog.md          # S01–S14 风格路由表与 12 槽位主题色 JSON
│   ├── anti-ai-aesthetics.md     # 去 AI 味美学规范与 10 项渲染目检清单
│   ├── grid-and-chart-spec.md    # 12 栏网格、L01–L12 母版与 V01–V25 标准
│   └── ooxml-pitfalls.md         # OOXML 中文绑定、PptxGenJS 与 macOS 渲染避坑
└── scripts/
    ├── env_check.py              # 阶段 A0 环境与字体快检
    ├── master_grid_lib.js        # 参数化 12 栏网格与 12 套命名母版库
    ├── polish_ooxml.py           # 通用 OOXML 一步精修
    ├── verify_deck.py            # V01–V25 结构与 1920×1080 像素验收
    ├── test_theme_swap.py        # V23/V24 一键换色/换字差异实测
    ├── generate_theme_skins.py   # 多皮肤批量衍生脚本
    └── ooxml_engine/             # 内嵌 Apache-2.0 主题写入与 39 项 XSD 校验引擎
```

## 本机环境前提（macOS / Linux）

- **Node.js**（已安装 `pptxgenjs`，跨目录调用时可设置 `NODE_PATH=<workspace>/node_modules`）
- **Python 3**（`lxml`、`Pillow`、`python-pptx`）
- **LibreOffice**（`soffice`）与 **Poppler**（`pdftoppm`、`pdffonts`）
- **开源中文字体**：Adobe 静态版 `Source Han Sans CN` 与 `Source Han Serif CN`（SIL OFL 1.1）

运行环境检查：

```bash
python scripts/env_check.py
```

## 跨工具安装与共享

将本仓库克隆到任意技能目录（或通过软链接共享同一份副本）：

```bash
# Antigravity 全局技能目录
git clone https://github.com/kaikyun/commercial-pptx-studio.git ~/.gemini/config/skills/commercial-pptx-studio

# 可选：软链接共享给 Codex / Claude Code / DeepSeek Harness
ln -s ~/.gemini/config/skills/commercial-pptx-studio ~/.agents/skills/commercial-pptx-studio
```

## 开源归属声明

详见 [THIRD_PARTY_NOTICES.md](./THIRD_PARTY_NOTICES.md)。
