# commercial-pptx-studio

面向商用虚拟商品交付的 **16:9 原生可编辑中文 PowerPoint（`.pptx`）模板端到端生产 Skill**，支持按「`[岗位/场景]` × `[视觉风格]`」参数化执行，兼容 Antigravity、Codex、Claude Code、DeepSeek Harness 等遵循开放 Agent Skills（`SKILL.md`）规范的本地 AI 工具。

## 核心特性

- **双轨 × 双引擎参数化流水线**：
  - **商业数据轨道（`data_report`）**：12 栏瑞士网格 `L01`–`L13`（含 `L13_逻辑图解`）+ 全虚构闭环算术底稿 + 原生内嵌 `.xlsx` 图表与三线表；
  - **艺术视觉轨道（`visual_art` / `hybrid`）**：**引擎 A（纯原生矢量艺术母版：包豪斯/新粗野/孟菲斯）** + **引擎 B（无文字 AI 美术底图/摄影层 + 上层 100% 原生可编辑文字与可替换图框：宋代水墨/禅意画廊/印象派油画/复古胶片）**。
- **先选风格 → 单页样版先行 → 双模式门禁**：环境快检 → 展示全量 23 款风格菜单选定风格 → **1 页代表性样版先行确认（强制卡点）** → **手动确认门禁 / AI 自动确认门禁二选一**（自动模式内置 2 次修复失败硬暂停、隐私与凭据零接触红线及临时中间产物自主清理清单） → 全篇自动验收与交付。
- **买家真可编辑工程标准**：命名中文母版 + 语义 `PH_*` 占位符 + 100% `schemeClr` 主题色槽 + 思源宋体/黑体 CN（SIL OFL 1.1）`Hans`/`Hant` 绑定 + 字号红线 `≥ 12pt`，绝不压平文字。
- **开箱即用质量验收引擎**：内置 Apache-2.0 PPTX OOXML 校验器（`validate.py` + 15 个 PPTX 可达 XSD Schema），配套 `env_check.py`、`master_grid_lib.js`、`art_master_lib.js`、`polish_ooxml.py`（单遍 `--theme` 主题注入 + OOXML 精修）、`layout_preflight.py`（~15ms 孤字/表格折行预警）、`verify_deck.py`（960×540 `getcolors()` 0 误差加速 + `--grammar` / `--deck-mode` 正交校验）、`test_theme_swap.py` 与 `generate_theme_skins.py`。

## 目录结构

```text
commercial-pptx-studio/
├── SKILL.md                      # 技能主入口（触发定义、参数解析、7 道门禁标准流程）
├── THIRD_PARTY_NOTICES.md        # 第三方开源协议归属声明
├── references/
│   ├── workflow-and-gates.md     # 门禁审核清单、数据闭环验算与版本红线
│   ├── style-catalog.md          # 23 款风格索引（单源指向 registry/styles.json）
│   ├── anti-ai-aesthetics.md     # 去 AI 味美学规范与 10 项渲染目检清单
│   ├── grid-and-chart-spec.md    # 12 栏网格、L01–L13 母版、高阶图表、72 矢量图标与 V01–V26 标准
│   └── ooxml-pitfalls.md         # OOXML 中文绑定、PptxGenJS 与 macOS 渲染避坑
├── registry/
│   ├── styles.json               # 23 套极性无关风格 × 5 造型语法 × L01-L13/AL01-AL08 单一真相源
│   ├── font_metrics.json         # 思源黑/宋拉丁/数字/标点实测字宽表（汉字按 1em）
│   └── icons_custgeom.json       # 72 个 Tabler Icons (v3.56.0, MIT) 离线布尔并集 <a:custGeom> 纯填充图标表
└── scripts/
    ├── compile_deck.js           # 声明式 deck_spec.json 编译器（跨 5 语法一键切换、combo/stacked_100、baselineKpi）
    ├── surface_primitives.js     # 商业/艺术双轨共用造型原语 + formatBaselineNumber 同基线大数锁排
    ├── grammar_masters.js        # keynote_bento / brutalist_poster / tech_hud 商业母版引擎
    ├── master_grid_lib.js        # 12 栏瑞士网格与商业母版路由入口
    ├── art_master_lib.js         # 艺术双引擎 AL01–AL08 母版库
    ├── icon_registry.js          # 72 个 <a:custGeom> 纯填充单形状矢量图标渲染器
    ├── build_icon_registry.py    # Tabler Icons 离线 Stroke-to-Outline + 2D 布尔并集编译器（构建期工具）
    ├── polish_ooxml.py           # 单遍 --theme 主题注入 + OOXML 精修 + --bento-effects 柔和微光影
    ├── layout_preflight.py       # 轻量字宽预演（5–8% 余量孤字/表格折行预警）
    ├── verify_deck.py            # V01–V26 结构与 960×540 getcolors() 零误差像素验收
    ├── test_theme_swap.py        # V23/V24 一键换色/换字差异实测
    ├── generate_theme_skins.py   # 多皮肤批量衍生脚本
    ├── env_check.py              # 阶段 S0 环境与字体快检
    ├── user_state.py             # 首次初始化持久化、版权声明与第三方 MIT 许可声明自动生成
    └── ooxml_engine/             # 内嵌 Apache-2.0 PPTX OOXML XSD 校验引擎（15 个 PPTX 可达 Schema）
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
