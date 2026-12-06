---
name: commercial-pptx-studio
description: >-
  End-to-end production workflow for creating commercially sellable, 100% native
  editable 16:9 Chinese PowerPoint (.pptx) templates parameterized by job role/scenario,
  content mode (data_report / visual_art / hybrid), and dual visual engines (Engine A:
  pure native vector grid/art masters; Engine B: textless AI fine-art visual layers +
  native editable typography & replaceable image frames). Activate when the user asks to
  "输出一个【XXX岗位】的模板，采用【XXX风格】", "做一套可商用可编辑PPT模板",
  "按指定岗位和风格生成PPTX模板", or requests either a commercial data-report deck
  or an artistic/editorial/gallery slide template (e.g. Song ink wash, Bauhaus,
  Neo-Brutalist, Zen gallery, Impressionist, Retro film) with named masters,
  placeholders, OOXML XSD validation, and 1920x1080 rendered visual QA.
---

# Commercial PPTX Studio（商用可编辑 PPT 模板双轨双引擎生产流水线）

将任意「`[岗位/场景]` × `[内容轨道]` × `[视觉风格/双引擎]`」需求，按可商用、真可编辑、去 AI 味的工程标准，端到端产出 16:9 原生 `.pptx` 模板、多主题皮肤、PDF 预览与 `1920×1080` 逐页验收图。

---

## 0. 全局铁律（不可违背）

1. **两条商业底线**：
   - **商用合规**：仅用开源可商用字体（思源宋体 CN / 思源黑体 CN，SIL OFL 1.1）；**所有数据、案例与品牌名 100% 虚构**，严禁真实公司名、商标、Logo、受版权保护 IP 或真实业绩。使用引擎 B 的无文字 AI 艺术图层时，须在交付说明中透明标注底图来源且支持买家一键替换。
   - **买家真可编辑**：全篇基于**命名中文母版版式 + 语义 `PH_*` 占位符 + 100% `schemeClr` 主题色槽 + 原生可编辑文字/图表/表格/独立可替换图片层**，绝不把整页压成单张图片。
2. **禁止编造与越权**：不编造算术、出处或未执行的检查；**真实 PowerPoint / WPS 打开与缺字回退测试须由用户完成，AI 严禁宣称已代测**。
3. **字号与版本红线**：全篇任何文字（含页码、图表轴/标签、表头、图注）**不得小于 `12pt`**（溢文只能精简文案）；每次修改必须按递增版本号（`v1` → `v2` → `v3`…）另存，**永不覆盖旧版**。
4. **细粒度人工确认门禁硬暂停协议（最高优先级）**：
   - 到达任意 `【人工确认门禁】` 时，先展示审核清单，再单独一行输出：  
     `【已暂停：等待用户确认。在收到明确放行回复前，不执行后续任何步骤。】`  
     随后立即结束本轮回复，禁止附带下一步产物。
   - 仅收到「确认放行」或等价明确表述才可放行；含糊回复须追问「是否确认放行？」。
   - 每轮回复开头固定三行（`【当前步骤】` / `【执行类型】` / `【状态】`），结尾固定一行（`【下一步】`）。

---

## 1. 输入参数解析规则（双轨 × 双引擎）

收到类似“输出一个【XXX 岗位/主题】的模板，采用【XXX 风格】”的指令时，先提取并显式复述以下参数（缺失项用默认值并在门禁确认）：

| 参数 | 说明 | 默认值 / 路由规则 |
| --- | --- | --- |
| `role_scenario` | 目标岗位、所属行业与汇报/展示场景（必填） | 若仅给岗位未给场景，默认「向管理层做年度/季度总结汇报」 |
| `deck_mode` | 内容轨道：`data_report`（商业数据汇报）/ `visual_art`（艺术画册·品牌提案·策展·作品集）/ `hybrid`（视觉叙事+少量核心数据） | 按岗位与风格自动路由：经营/销售/财务复盘 → `data_report`；品牌/策展/作品集/艺术风 → `visual_art`；发布会/融资路演 → `hybrid` |
| `render_engine` | 视觉渲染引擎：`vector_grid`（12 栏商业网格 `master_grid_lib.js`）/ `vector_art`（**引擎 A** 纯矢量艺术母版 `art_master_lib.js`）/ `art_layer_hybrid`（**引擎 B** 无文字艺术图层 + 原生可编辑文字层 `art_master_lib.js`） | 按风格自动匹配：商业报告 → `vector_grid`；包豪斯/新粗野/孟菲斯 → `vector_art`；宋代水墨/禅意画廊/印象派油画/胶片画册 → `art_layer_hybrid` |
| `style_id` | 商业风格 `S01`–`S14` 或艺术风格 `A01`–`A06`（详见 [style-catalog.md](./references/style-catalog.md)） | 商业默认 `S02-A`（画廊冷灰钴蓝）；艺术默认 `A01`（新中式宋代水墨） |
| `slide_count` | 模板总页数 | 商业默认 `16` 页；艺术画册/作品集默认 `10–14` 页（样张阶段 `4` 页） |
| `skin_variants` | 是否基于同一 `schemeClr` 骨架衍生多套主题皮肤 | 默认 `1` 套主皮肤；可按指令追加 2–3 套 |
| `show_disclaimer` | 是否每页右下角显示「示例数据/内容，请替换」 | **`false`（默认关闭）**；用户明确要求时开启 |
| `output_dir` | 输出目录与命名 | `<workspace>/outputs/<角色简称>_<风格简称>_v1.pptx` |

---

## 2. 端到端标准流程（先选风格定地基，再填内容零返工 · 6 道人工确认门禁）

详细检查清单与提示词模板见 [workflow-and-gates.md](./references/workflow-and-gates.md)；艺术双引擎详见 [art-engine-spec.md](./references/art-engine-spec.md)。

### 阶段 0：环境快检（先确认本机可稳跑的引擎）

1. **S0 环境与参数只读快检**（AI 自动执行）：
   - 运行 [env_check.py](./scripts/env_check.py) 检查 `node` + `pptxgenjs`、`python` + `lxml`/`Pillow`/`python-pptx`/`defusedxml`、`soffice`、`pdftoppm`/`pdffonts` 及思源宋体/思源黑体静态版；若能力受限则立即报告并暂停。
   - **共享运行环境优先规则**：若本 Skill 目录存在共享虚拟环境 `<skill>/.venv/bin/python`，后续所有 Python 脚本（`polish_ooxml.py`、`validate.py`、`verify_deck.py`、`test_theme_swap.py`、`generate_theme_skins.py`）一律直接调用 `<skill>/.venv/bin/python`；`master_grid_lib.js`、`art_master_lib.js` 与 `apply_theme.js` 会自动解析本 Skill 目录的 `<skill>/node_modules`（含 `pptxgenjs`），无需在目标工作区重复安装依赖。

### 阶段 1：先选风格、渲染引擎与版面参数（主动列出全量可选风格菜单，杜绝后期推倒重来）

2. **S1 主动展示全量风格与皮肤菜单 → `【门禁 1：确认风格、引擎与版面参数】`**：
   - 查阅 [style-catalog.md](./references/style-catalog.md)、[anti-ai-aesthetics.md](./references/anti-ai-aesthetics.md) 与 [art-engine-spec.md](./references/art-engine-spec.md)；
   - **主动呈现完整可选菜单（严禁只丢 2–3 个简单商务皮肤）**：无论用户是否已初步提到风格，均须在门禁 1 中按 **4 大派系**清晰列出全部可落地风格与皮肤供点选（用户已指定风格时，标出对应推荐项并同时提供同赛道备选皮肤）：
     1. **商业极简 / 杂志与咨询系**：`S01` 瑞士克莱因蓝、`S02-A` 画廊冷灰钴蓝、`S02-B` 投行深翠暖铜、`S02-C` 暖纸朱砂杂志、`S03` 东方留白、`S04` 麦肯锡咨询极简；
     2. **苹果设计风 / 科技旗舰系**：`S05` 暗调 Apple Keynote Bento、`S05-L` 亮调苹果极简产品发布 Bento（100% 商用合规思源黑体，无侵权专有字体/图标）、`S06` 深翠流金路演、`S07` 工业钴蓝 HUD、`S08` 黑金静奢峰会；
     3. **先锋几何 / 行业清爽系**：`S09` 新粗野先锋海报、`S10` 暗盒孟菲斯波普、`S11` 包豪斯原色构成、`S12` 冰川澄蓝医疗教育、`S13` 宋锦宣纸国风、`S14` 北欧森系 ESG；
     4. **艺术画册双引擎系（零表格画廊风）**：`A01` 新中式宋代水墨（引擎 B）、`A02` 包豪斯构成主义画册（引擎 A）、`A03` 新粗野拼贴 Zine（引擎 A）、`A04` 原研哉禅意光影画廊（引擎 B）、`A05` 莫奈印象派油画肌理（引擎 B）、`A06` 暗房复古胶片摄影（引擎 B）。
   - 用户选定后，一次性确认并锁死：`deck_mode`（`data_report` / `visual_art` / `hybrid`）、`render_engine`（`vector_grid` / 引擎 A `vector_art` / 引擎 B `art_layer_hybrid`）、16:9 画布与 12 槽位主题色（WCAG AA ≥ 4.5:1）、双字体方案、字号阶梯（≥12pt）、可用母版版式清单（`L01`–`L12` 或 `A01`–`A08`）、单页字数/信息密度上限、`show_disclaimer`（默认 `false`）及递增命名规则，**暂停等待放行**。

### 阶段 2：按已锁定风格匹配角色卡与带版式映射的大纲

3. **S2.1 匹配角色/项目卡 → `【门禁 2：确认角色/项目卡】`**：
   - 在已锁定风格调性与内容轨道的前提下，生成虚构角色/项目卡（`data_report` 含岗位、行业、体量、团队、汇报对象、核心 3 指标；`visual_art` / `hybrid` 含品牌/策展/作品集定位、受众、美学意象与叙事主线）+ 一句话复述，暂停等待放行。
4. **S2.2 生成带版式映射的模块清单与逐页大纲 → `【门禁 3：确认模块清单与逐页大纲】`**：
   - 直接基于阶段 1 已锁定的可用母版版式与单页容量规划全篇模块结构与逐页版式映射（商业轨道必含「问题与短板」页，相邻数据页主动错开构图、并行条目不用 `01/02` 假序号；艺术轨道规划视觉叙事节拍表，不强塞表格/KPI），并选定 **4 页样张页码**（商业选封面+KPI+图表+表格；艺术选封面+序目/宣言+画廊大图等），暂停等待放行。

### 阶段 3：按已锁定大纲精准生成底稿与逐页文案（生成即适配）

5. **S3 按大纲与版面容量生成底稿与逐页内容 → `【门禁 4：确认底稿与逐页内容】`**：
   - 严格按门禁 3 锁定的版式与字数上限产出内容，避免冗余或溢文：
     - `data_report`：仅针对大纲用得到的指标/图表生成 100% 虚构数据底稿 + **闭环算术验算表** + 逐页草稿（结论式标题 ≤18 字、正文 ≤5 条且每条 ≤25 字、涨跌必带 `▲/▼` 与 `+/−`）。
     - `visual_art`：产出**视觉意象分镜稿 + 克制画廊文案**（每页极简金句/短段落 + 材质/作品图注 + 引擎 B 逐页无文字艺术层画面脚本与负空间安全区定义）。
     - `hybrid`：视觉页走分镜稿，仅对穿插的数据页做算术闭环验算。
   - 展示审核清单并暂停等待放行。

### 阶段 4：4 页样张定调与全篇生产、校验、目检

6. **S4.1 生成 4 页样张并渲染目检 → `【门禁 5：确认 4 页样张定调（最关键关卡）】`**：
   - **商业数据轨道（`vector_grid`）**：复用 [master_grid_lib.js](./scripts/master_grid_lib.js)（12 栏瑞士网格 `L01`–`L12`）。
   - **艺术视觉轨道（引擎 A `vector_art` / 引擎 B `art_layer_hybrid`）**：复用 [art_master_lib.js](./scripts/art_master_lib.js)（8 套艺术母版 `A01`–`A08`）：
     - 若启用**引擎 B**：按 [art-engine-spec.md](./references/art-engine-spec.md) 铁律**先顺序逐张生成 100% 无文字艺术底图/作品图**，**先看图确认 0 伪字/0 杂边**后再通过 `addArtBackground()` / `addArtImage()` 分层嵌入；所有标题、正文、图注与页码严格留在上层原生可编辑占位符中。
     - 若启用**引擎 A**：使用 `vectorDecor: true` 及 `A07_色块拼贴作品展` 等纯原生矢量几何母版 + 可点击替换的图片占位符。
   - 执行「应用主题 → OOXML 精修 → XSD 校验 → PDF/PNG 渲染 → AI 逐页看图自检」完整闭环后展示样张渲染图，暂停等待放行。
7. **S4.2 全篇生成、OOXML 精修与自动/视觉全检**（AI 自动执行）：
   - 严格沿用已定调母版与引擎生成全篇 `v1.pptx`。
   - 依次调用内嵌引擎与精修/校验脚本：
     1. 写入主题：[scripts/ooxml_engine/apply_theme.js](./scripts/ooxml_engine/apply_theme.js)
     2. 精修 OOXML：[scripts/polish_ooxml.py](./scripts/polish_ooxml.py)（同步写 `theme1.xml` 的 `latin`/`ea`/`Hans`/`Hant`、清空 `pitchFamily`/`charset`、全量 `srgbClr→schemeClr`、`≥12pt` 兜底、传播 `PH_*` 占位符名、图表去噪与 XSD 严序、剥离 ZIP 空目录；详见 [ooxml-pitfalls.md](./references/ooxml-pitfalls.md)）
     3. **39 项 OOXML XSD 校验**：`<skill>/.venv/bin/python <skill>/scripts/ooxml_engine/office/validate.py <out.pptx>`
     4. **PDF 转换（macOS Apple Silicon 必带 `FONTCONFIG_FILE`；若运行环境启用了命令沙箱，仅对本条命令解除沙箱隔离）**：
        ```bash
        FONTCONFIG_FILE=/opt/homebrew/etc/fonts/fonts.conf /opt/homebrew/bin/soffice \
          -env:UserInstallation=file:///tmp/lo_studio_run --headless --norestore --nofirststartwizard \
          --convert-to pdf --outdir <preview_dir> <out.pptx>
        ```
     5. **字体核验与精确 1920×1080 转图**：
        ```bash
        /opt/homebrew/bin/pdffonts <preview_dir>/<name>.pdf
        /opt/homebrew/bin/pdftoppm -png -scale-to-x 1920 -scale-to-y 1080 <preview_dir>/<name>.pdf <preview_dir>/slide
        ```
     6. **自动结构 + 像素全检**：运行 [scripts/verify_deck.py](./scripts/verify_deck.py)（艺术轨道加 `--deck-mode visual_art`，混合加 `--deck-mode hybrid`；默认不要求右下角免责标注，开启时传 `--require-disclaimer`）与 [scripts/test_theme_swap.py](./scripts/test_theme_swap.py)（纯矢量模式验证 V23/V24 一键换色换字）。
     7. **AI 逐页目检**：调用当前工具的图片查看/多模态读取能力逐张审阅全部 1920×1080 PNG，对照 [anti-ai-aesthetics.md](./references/anti-ai-aesthetics.md) 10 项清单与「工作室级审稿自检三问」；若有任何瑕疵，全篇问题改母版、单页问题改单页，递增保存为 `v2/v3…` 重验直至全通过。

### 阶段 5：多皮肤衍生、真机验收与终稿归档

8. **S5 多皮肤衍生（按需）与交付归档 → `【门禁 6：真机验收与终稿放行】`**：
   - 若需多皮肤，运行 [scripts/generate_theme_skins.py](./scripts/generate_theme_skins.py) 仅替换 `theme1.xml` 衍生皮肤并复检。
   - 交付 PPTX、PDF、1920×1080 PNG、版本记录、自检报告、底图来源说明（引擎 B 时）与开源字体官方下载链接，明确提醒用户在真实 PowerPoint / WPS 与无思源字体环境实测，硬暂停等待终稿放行。

---

## 3. 按需加载的参考文档与工具脚本

- **流程与门禁细则**：[references/workflow-and-gates.md](./references/workflow-and-gates.md)
- **20 种商业与艺术风格目录（S01–S14 + A01–A06）**：[references/style-catalog.md](./references/style-catalog.md)
- **艺术双引擎与 A01–A08 母版规范**：[references/art-engine-spec.md](./references/art-engine-spec.md)
- **视觉美学与「去 AI 味」设计参考**：[references/anti-ai-aesthetics.md](./references/anti-ai-aesthetics.md)
- **12 栏商业网格、原生图表/三线表与 V01–V25 验收标准**：[references/grid-and-chart-spec.md](./references/grid-and-chart-spec.md)
- **OOXML 中文与 macOS 渲染避坑手册**：[references/ooxml-pitfalls.md](./references/ooxml-pitfalls.md)
- **第三方开源协议声明**：[THIRD_PARTY_NOTICES.md](./THIRD_PARTY_NOTICES.md)
