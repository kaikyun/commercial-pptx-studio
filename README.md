# commercial-pptx-studio

面向商用虚拟商品交付的 **16:9 原生可编辑中文 PowerPoint（`.pptx`）模板端到端生产 Skill**，支持按「`[岗位/场景]` × `[视觉风格]`」参数化执行，兼容 Antigravity、Codex、Claude Code、DeepSeek Harness 等遵循开放 Agent Skills（`SKILL.md`）规范的本地 AI 工具。

## 核心特性

- **双轨 × 双引擎参数化流水线**：
  - **商业数据轨道（`data_report`）**：12 栏瑞士网格 `L01`–`L12` + 全虚构闭环算术底稿 + 原生内嵌 `.xlsx` 图表与三线表；
  - **艺术视觉轨道（`visual_art` / `hybrid`）**：**引擎 A（纯原生矢量艺术母版：包豪斯/新粗野/孟菲斯）** + **引擎 B（无文字 AI 美术底图/摄影层 + 上层 100% 原生可编辑文字与可替换图框：宋代水墨/禅意画廊/印象派油画/复古胶片）**。
- **先选风格 → 单页样版先行 → 双模式门禁**：环境快检 → 展示全量 23 款风格菜单选定风格 → **1 页代表性样版先行确认（强制卡点）** → **手动确认门禁 / AI 自动确认门禁二选一**（自动模式内置 2 次修复失败硬暂停、隐私与凭据零接触红线及临时中间产物自主清理清单） → 全篇自动验收与交付。
- **买家真可编辑工程标准**：命名中文母版 + 语义 `PH_*` 占位符 + 100% `schemeClr` 主题色槽 + 思源宋体/黑体 CN（SIL OFL 1.1）`Hans`/`Hant` 绑定 + 字号红线 `≥ 12pt`，绝不压平文字。
- **开箱即用质量验收引擎**：内置 Apache-2.0 OOXML 主题引擎与 39 项 XSD Schema 校验器，配套 `env_check.py`、`master_grid_lib.js`、`art_master_lib.js`、`polish_ooxml.py`、`verify_deck.py`（支持 `--deck-mode data_report|visual_art|hybrid`）、`test_theme_swap.py` 与 `generate_theme_skins.py`。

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
