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
   - **商用合规**：仅用开源可商用字体（必选：思源宋体 CN / 思源黑体 CN〔SIL OFL 1.1〕；可选扩展：`Maple Mono CN` / `Mona Sans`〔OFL 1.1〕、`Departure Mono`〔MIT〕）；**所有数据、案例与品牌名 100% 虚构**，严禁真实公司名、商标、Logo、受版权保护 IP 或真实业绩。使用引擎 B 的无文字 AI 艺术图层时，须在交付说明中透明标注底图来源且支持买家一键替换；使用内置 Fluent Emoji 3D 贴纸（MIT）或 Tabler 矢量图标（MIT）时，交付包必须附带对应 MIT 声明。
   - **买家真可编辑**：全篇基于**命名中文母版版式 + 语义 `PH_*` 占位符 + 100% `schemeClr` 主题色槽 + 原生可编辑文字/图表/表格/独立可替换图片层**，绝不把整页压成单张图片。
2. **禁止编造与越权**：不编造算术、出处或未执行的检查；**真实 PowerPoint / WPS 打开与缺字回退测试须由用户完成，AI 严禁宣称已代测**。
3. **字号与版本红线**：全篇任何文字（含页码、图表轴/标签、表头、图注）**不得小于 `12pt`**（溢文只能精简文案）；每次修改必须按递增版本号（`v1` → `v2` → `v3`…）另存，**永不覆盖旧版**。
4. **门禁硬暂停与双模式协议（最高优先级）**：
   - **前置三道强制卡点（任何模式均不可跳过）**：风格选择（门禁 1）、**1 页单页样版先行确认（门禁 2，直接替代原 4 页样张）**、**门禁模式二选一（门禁 3）**。到达任一强制人工确认门禁时，先展示审核清单，再单独一行输出：  
     `【已暂停：等待用户确认。在收到明确放行回复前，不执行后续任何步骤。】`  
     随后立即结束本轮回复，禁止附带下一步产物。
   - **放行判定**：仅收到「确认放行」/「样版通过」或明确模式选择（`选项 A` / `选项 B`）才算放行；含糊回复须追问确认。
   - **后续双模式切换**：单页样版通过后，按用户在门禁 3 的选择执行 **选项 A（手动确认门禁）** 或 **选项 B（AI 自动确认门禁；同一质量问题自动修复 2 次仍未通过校验必须硬暂停汇报）**。
   - 每轮回复开头固定三行（`【当前步骤】` / `【执行类型】` / `【状态】`），结尾固定一行（`【下一步】`）。
5. **隐私与凭据零接触红线（任何模式下均不可自动放行）**：
   - 严禁读取、索取、猜测、缓存或输出用户的任何账号、密码、Token、API Key、Cookie、系统钥匙串、浏览器登录态或工作区外的个人隐私文件。
   - 即使处于 **选项 B（AI 自动确认门禁）**，执行过程中一旦遇到需要登录账号、输入凭据、系统授权或付费/外发弹窗，**必须立即硬暂停并交由用户人工处理**。
6. **中间产物自主清理权限与防误删红线（选项 B 下强制约束）**：
   - 每次运行必须在独立临时目录（如 `<workspace>/.tmp_pptx_run_<YYYYMMDD_HHMMSS>/`）写入全部临时中间产物，并在该目录下维护运行级临时文件清单（`run_manifest.json`）。
   - 允许 AI 在任务完成或阶段结束时，**仅清理本次运行独立临时目录及 `run_manifest.json` 中登记的新增临时中间产物**（缓存目录、中间过渡草稿、临时转换 PDF/散图、一次性调试脚本等），不得凭文件名猜测清理并发任务或旧任务目录。
   - **严禁删除或覆盖**用户的原始输入资料、历史已交付版本（如 `v1`/`v2`）、最终交付成品及项目核心规范文档；每次自动清理完成后，**必须在交付说明中如实列出已清理的文件/目录清单**。

---

## 1. 输入参数解析规则（双轨 × 双引擎）

收到类似“输出一个【XXX 岗位/主题】的模板，采用【XXX 风格】”的指令时，先提取并显式复述以下参数（缺失项用默认值并在门禁确认）：

| 参数 | 说明 | 默认值 / 路由规则 |
| --- | --- | --- |
| `role_scenario` | 目标岗位、所属行业与汇报/展示场景（必填） | 若仅给岗位未给场景，默认「向管理层做年度/季度总结汇报」 |
| `deck_mode` | 内容轨道：`data_report`（商业数据汇报）/ `visual_art`（艺术画册·品牌提案·策展·作品集）/ `hybrid`（视觉叙事+少量核心数据） | 按岗位与风格自动路由：经营/销售/财务复盘 → `data_report`；品牌/策展/作品集/艺术风 → `visual_art`；发布会/融资路演 → `hybrid` |
| `render_engine` | 视觉渲染引擎：`vector_grid`（12 栏商业网格 `master_grid_lib.js`）/ `vector_art`（**引擎 A** 纯矢量艺术母版 `art_master_lib.js`）/ `art_layer_hybrid`（**引擎 B** 无文字艺术图层 + 原生可编辑文字层 `art_master_lib.js`） | 按风格自动匹配：商业报告 → `vector_grid`；包豪斯/新粗野/孟菲斯 → `vector_art`；宋代水墨/禅意画廊/印象派油画/胶片画册 → `art_layer_hybrid` |
| `style_id` | 商业风格 `S01`–`S17` 或艺术风格 `A01`–`A08`（详见 [style-catalog.md](./references/style-catalog.md)） | **无固定默认**：未指定时，按 `role_scenario` 与行业气质从 5 大派系中动态挑选 **3 个差异化风格**（如 1 浅色极简 + 1 深色旗舰/路演 + 1 清新可爱或行业特色）供用户点选，**严禁每次习惯性默认首推 `S02-A`** |
| `blueprint_id` | 叙事骨架蓝图（详见 [registry/blueprints.json](./registry/blueprints.json)）：`annual_review`（年度/季度经营复盘）/ `pitch_bp`（融资路演 BP）/ `product_launch`（新品发布会）/ `project_proposal`（方案立项与咨询提案） | 按 `role_scenario` 自动匹配叙事骨架与版式组合，**不再千篇一律套用年度复盘固定顺序** |
| `slide_count` | 模板总页数 | **无固定硬编码，按场景/蓝图/汇报时长/商品定位在门禁 1 动态推荐 2–3 个档位供点选**（底层引擎与验收支持任意页数）：精简/月度汇报 `10–12` 页、标准汇报（15–20 分钟）`16–20` 页、旗舰可删减商用全套 `20–24` 页；艺术画册/作品集 `10–14` 页（风格确认后均先出 `1` 页代表性样版定调；**严禁每次机械默认落入 16 页**） |
| `skin_variants` | 是否基于同一 `schemeClr` 骨架衍生多套主题皮肤 | 默认 `1` 套主皮肤；可按指令追加 2–3 套 |
| `transition` | 原生页面切换：`none` / `auto`（按风格动效人格自动匹配）/ `fade` / `morph`（平滑切换，自动附 `mc:Fallback` 淡出）/ `push` | 默认 `none`；选 `auto` 时按 6 套语法自动绑定 `motion_personality`（`premium` 静奢 `fade 500ms` / `corporate` 苹果路演 `morph 600ms` / `playful` 粉彩 `fade 400ms` / `energetic` 先锋 `push 350ms`） |
| `animate` | 可选轻量入场动画：`none` / `fade_in`（按版式视觉重要度与阅读顺序成组渐显；`auto` 模式下依据动效人格自适应单块时长并强制单页总 Stagger **封顶 ≤ 700ms**，封面/封底默认克制留静；自动去重 `cNvPr/@id` 防撞号） | 默认 `none`；门禁 1 与页面切换、动效人格一并供用户确认 |
| `include_notes` | 是否为每页写入原生演讲者备注（含「汇报话术示例 + 买家修改提示」） | 默认 `true`（`compile_deck.js` 默认自动写入原生备注，`verify_deck.py` 默认开启 `V26` 校验；若显式关闭则需在 spec 设 `includeNotes: false` 且验收传 `--no-require-notes`） |
| `use_icons` | 是否在卡片与逻辑图解页按需启用 72 个 `@tabler/icons`（MIT）离线布尔并集 `<a:custGeom>` 纯填充矢量图标（全绑 `schemeClr`） | 默认 `true`（按需启用）；用户可在门禁 1 显式关闭 |
| `brand_source` | 可选：参考旧 `.pptx`/截图（`.png`/`.jpg`/`.webp`）/`.pdf`（自动提炼 WCAG 12 槽位品牌色与字体审计）或业务源文档（`.docx/.xlsx/.csv/.pdf/.pptx/.md`） | 留空走从零创作；门禁 1 主动提示可传入，传入后先运行 `extract_brand_profile.py` / `ingest_source.py` |
| `figma_mode` | 可选 Figma 上游协同：`none`（默认纯本地）/ `from_url`（读 Figma 链接提炼精准色值与网格）/ `draft_in_figma`（AI 在 Figma 建 1 页可视样版供你拖拽微调再转 `.pptx`） | 默认 **`none`**（不依赖 Figma）；启用时按 [figma-bridge-spec.md](./references/figma-bridge-spec.md) 执行 |
| `show_disclaimer` | 是否每页右下角显示「示例数据/内容，请替换」 | **`false`（默认关闭）**；用户明确要求时开启 |
| `output_dir` | 输出目录与命名 | `<workspace>/outputs/<角色简称>_<风格简称>_v1.pptx` |

---

## 2. 端到端标准流程（先选风格 → 单页样版先行确认 → 门禁模式二选一）

详细检查清单与提示词模板见 [workflow-and-gates.md](./references/workflow-and-gates.md)；艺术双引擎详见 [art-engine-spec.md](./references/art-engine-spec.md)。

### 阶段 0：首次运行一次性初始化（环境检查 + 版权声明登记，仅首次执行一次）

1. **S0 读取本地持久化状态（`<skill>/.local/user_profile.json`，已加 `.gitignore` 绝不入库）**：
   - 运行 `<skill>/.venv/bin/python <skill>/scripts/user_state.py status`（若尚未建 `.venv` 则用系统 `python3`）查看本机是否已完成两项一次性初始化：
   - **① 一次性环境检查（仅安装后首次运行执行一次）**：
     - 若 `env_check_completed == false`：运行 [env_check.py](./scripts/env_check.py) 检查 `node` + `pptxgenjs`、`python` + `lxml`/`Pillow`/`python-pptx`/`defusedxml`、`soffice`、`pdftoppm`/`pdffonts` 及思源宋体/思源黑体静态版；通过后脚本自动写入 `env_check.completed = true`（若受沙箱限制写入 `<skill>/.local/` 失败，须提示申请放行写入以持久化状态）；若能力受限则立即报告并暂停。
     - 若 `env_check_completed == true`：**直接跳过环境检查，不再重复执行**（仅当用户显式要求重新检查，或后续构建/渲染实际报错缺失工具时，再执行 `env_check.py --force`）。
   - **② 一次性【版权声明与使用授权】登记（仅安装后首次运行填写一次）**：
     - 若 `copyright_configured == false`：**在进入风格选择前必须先暂停一次**，请用户一次性填写以下 3 项版权与授权参数（完整声明模板见 [workflow-and-gates.md](./references/workflow-and-gates.md)）：
       1. `[作者名/店铺名]`（署名主体）
       2. `© 20XX`（版权年份，如 `2026`）
       3. 第 2 条「购买者可以」中**是否保留**「在对客户的交付中使用修改后的成品」（是 / 否）
     - 收到用户回复后，调用 `<skill>/.venv/bin/python <skill>/scripts/user_state.py set-copyright --author "<作者名/店铺名>" --year "<年份>" --allow-client-delivery <true|false>` 持久化保存到 `<skill>/.local/user_profile.json`。
     - 若 `copyright_configured == true`：**直接自动复用已保存配置，严禁再次询问或要求重复填写**（除非用户主动提出修改）。
   - **共享运行环境优先规则**：若本 Skill 目录存在共享虚拟环境 `<skill>/.venv/bin/python`，后续所有 Python 脚本（`polish_ooxml.py`、`validate.py`、`verify_deck.py`、`layout_preflight.py`、`test_theme_swap.py`、`generate_theme_skins.py`）一律直接调用 `<skill>/.venv/bin/python`；`master_grid_lib.js` 与 `art_master_lib.js` 会自动解析本 Skill 目录的 `<skill>/node_modules`（含 `pptxgenjs`），无需在目标工作区重复安装依赖。

### 阶段 1：先选风格 → 单页样版先行确认 → 门禁模式二选一（强制前置卡点）

2. **S1 主动展示全量风格与皮肤菜单 → `【门禁 1：确认风格、引擎与版面参数】`**：
   - 查阅 [style-catalog.md](./references/style-catalog.md)、[anti-ai-aesthetics.md](./references/anti-ai-aesthetics.md) 与 [art-engine-spec.md](./references/art-engine-spec.md)；
    - **主动呈现完整可选菜单 + 按场景动态推荐 3 个不同派系（严禁只丢 2–3 个简单商务皮肤，也严禁每次习惯性首推 `S02-A`）**：无论用户是否已初步提到风格，均须在门禁 1 中按 **5 大派系**清晰列出全部 30 套可落地风格与皮肤供点选；若用户未指定风格，须结合其岗位/行业场景从**不同派系**动态挑出 **3 个气质差异明显的推荐项**并简述理由（用户已指定风格时，标出对应风格并附 2 个同赛道备选皮肤）：
      1. **商业极简 / 杂志与咨询系**：`S01` 瑞士克莱因蓝、`S02-A` 画廊冷灰钴蓝、`S02-B` 投行深翠暖铜、`S02-C` 暖纸朱砂杂志、`S02-D` Flexoki 暖纸墨韵、`S02-E` Flexoki 暗夜墨纸、`S03` 东方留白、`S04` 麦肯锡咨询极简；
     2. **苹果设计风 / 科技旗舰系**：`S05` 暗调 Apple Keynote Bento、`S05-L` 亮调苹果极简产品发布 Bento（通体亮白封面/封底）、`S06` 深翠流金路演、`S07` 工业钴蓝 HUD、`S08` 黑金静奢峰会；
     3. **清新可爱 / 粉彩手账系（`soft_pastel`，可选叠加无字可爱贴纸槽）**：`S15` 奶油马卡龙、`S16` 晴空樱花苏打、`S17` 暖橘元气糖；
     4. **先锋几何 / 行业清爽系**：`S09` 新粗野先锋海报、`S10` 暗盒孟菲斯波普、`S11` 包豪斯原色构成、`S12` 冰川澄蓝医疗教育、`S13` 宋锦宣纸国风、`S14` 北欧森系 ESG；
     5. **艺术画册双引擎系（零表格画廊风）**：`A01` 新中式宋代水墨（引擎 B）、`A02` 包豪斯构成主义画册（引擎 A）、`A03` 新粗野拼贴 Zine（引擎 A）、`A04` 原研哉禅意光影画廊（引擎 B）、`A05` 莫奈印象派油画肌理（引擎 B）、`A06` 暗房复古胶片摄影（引擎 B）、`A07` 手作剪纸拼贴绘本（引擎 B）、`A08` 晴空果冻黏土 3D（引擎 B）。
   - **门禁 1 主动提示的增强选项与素材入口**（不新增门禁，随确认单一并展示）：
     - **页数档位动态建议**：结合目标岗位、汇报时长与虚拟商品定价定位，给出 2–3 个页数建议（如精简 `12` 页 / 标准 `16–20` 页 / 旗舰可删减全套 `24` 页；艺术画册 `10–14` 页），避免每次机械默认 16 页；
     - **动效选项（按动效人格统一，禁止混搭）**：页面切换（`none` 无 / `auto` 按风格动效人格自动推荐 / `fade` / `morph` / `push`）+ 轻量入场动画（`none` 无 / `fade_in(auto)` 自动渐显、总 Stagger 封顶 ≤700ms 且封面克制留静 / `fade_in(click)` 点击渐显）；
     - **视觉与交付增强**：逐页原生演讲者备注（默认开启：汇报话术示例 + 买家修改提示）+ 卡片/图解原生矢量图标（默认按需启用，72 个全绑 `schemeClr` 纯填充矢量图标）；
     - **外部素材与 Figma 协同提示（可选，默认纯本地不启用）**：主动提示用户“① 如手头有参考旧 `.pptx` / 参考截图（`.png`/`.jpg`）/ 参考 `.pdf` 或 `.docx`/`.xlsx`/`.csv`/`.pdf`/`.md` 业务资料，可直接发我接入；② 如想借 **Figma** 提炼精准版式色盘或可视化微调样版，可选填 `from_url`（发 Figma 链接）或 `draft_in_figma`（让 AI 先在 Figma 建 1 页样版供鼠标微调），不选则默认纯本地执行”。
   - 用户选定后，一次性确认并锁死：`blueprint_id`（从 [registry/blueprints.json](./registry/blueprints.json) 匹配叙事骨架）、`deck_mode`（`data_report` / `visual_art` / `hybrid`）、`render_engine`（`vector_grid` / 引擎 A `vector_art` / 引擎 B `art_layer_hybrid`）、`figma_mode`（默认 `none`；若选 `from_url` 则先按 [figma-bridge-spec.md](./references/figma-bridge-spec.md) 读取色值与网格比例，严禁搬运版权文案/素材）、16:9 画布与 12 槽位主题色（WCAG AA ≥ 4.5:1；若用户提供旧 `.pptx`/参考截图/参考 `.pdf`，先运行 `scripts/extract_brand_profile.py` 提炼品牌色与字体审计报告）、双字体方案、字号阶梯（≥12pt）、可用母版版式清单（商业 `L01`–`L21`〔含异构语法拓扑与居中/分割封面、横卡目录、四等分KPI、右文左图、三栏卡片、图文展示、极简金句〕或艺术规范 ID `AL01`–`AL08`〔旧别名 `A01`–`A08` 仅兼容，严禁与艺术风格 ID `A01`–`A08` 混用〕）、页面切换与轻量入场动画、逐页演讲者备注与原生矢量图标开关、单页字数/信息密度上限、`show_disclaimer`（默认 `false`）及递增命名规则，**暂停等待放行**。
3. **S1.2 单页样版先行制作与确认 → `【门禁 2：单页样版确认（强制卡点，直接替代原 4 页样张）】`**：
   - 用户选定风格后，**严禁直接生成整套 PPT**；若门禁 1 启用了 `figma_mode = draft_in_figma`，先按 [figma-bridge-spec.md](./references/figma-bridge-spec.md) 在 Figma 中创建 1 页 `1920×1080` 可视化样版供用户拖拽微调，待用户确认后再读回精确坐标编译。随后构建、精修、XSD 校验（可先用 `verify_deck.py --stage early` 秒级预检结构）并渲染 **1 页最具代表性的原生样版页**（交付可编辑单页 `.pptx` + `1920×1080` PNG 预览图，完整体现该风格的网格/构图、12 槽位配色、字体层级与排版质感）。
   - 展示单页样版后**必须硬暂停**，等待用户明确回复 **「样版通过」**（或等价明确确认）；若用户提出调整意见，仅修改该单页样版并递增版本重新提交确认，未获放行不得进入下一步。
4. **S1.3 门禁模式二选一询问 → `【门禁 3：选择后续门禁模式（强制卡点）】`**：
   - 单页样版获用户明确通过后，AI **必须先停下并明确询问用户**后续流程采用哪种门禁模式，收到明确选择后再继续执行：
     - **选项 A｜手动确认门禁**：沿用下方各预设人工确认门禁（门禁 4–7），每道门禁处硬暂停展示审核清单并等待用户逐一放行；
     - **选项 B｜AI 自动确认门禁**：后续常规内容与排版门禁由 AI 依据既定验收标准（字号 ≥12pt、原生可编辑、`validate.py` OOXML 全量校验通过、1920×1080 渲染无重叠溢出）自动自检并放行，直至输出最终成品；若同一质量问题自动修复 **2 次** 仍未通过校验，必须硬暂停并向用户汇报，不得盲目循环；全程严格执行全局铁律第 5 条（隐私与凭据零接触红线）与第 6 条（中间产物自主清理及清理清单汇报）。

### 阶段 2：按已锁定风格匹配角色卡与带版式映射的大纲

5. **S2.1 匹配角色/项目卡 → `【门禁 4：确认角色/项目卡】`（选项 A 硬暂停 / 选项 B 自动自检放行）**：
   - 在已锁定风格调性与内容轨道的前提下，生成虚构角色/项目卡（`data_report` 含岗位、行业、体量、团队、汇报对象、核心 3 指标；`visual_art` / `hybrid` 含品牌/策展/作品集定位、受众、美学意象与叙事主线）+ 一句话复述。
6. **S2.2 生成带版式映射的模块清单与逐页大纲 → `【门禁 5：确认模块清单与逐页大纲】`（选项 A 硬暂停 / 选项 B 自动自检放行）**：
   - 基于阶段 1 已锁定的 `blueprint_id`（[registry/blueprints.json](./registry/blueprints.json)）与 `L01`–`L21` 版式池规划全篇模块结构与逐页版式映射：**相邻页面主动错开空间拓扑**（例如 `L05` 与 `L18` 左右镜像交替、`L04` 与 `L17` 错开、`L21` 极简金句打断连续数据页疲劳、产品/案例页启用 `L20` 图文并排）；仅在 `annual_review` 复盘场景必含「问题与短板」页，路演/发布会/提案按对应蓝图组织叙事；并行条目不用 `01/02` 假序号；原生 Excel 图表支持 `bar` / `hbar` / `stacked_100` / `combo` / `line` / `doughnut` / `radar` / `scatter` / `bubble` 共 9 种；若包含 `L13_逻辑图解` 页，须在逐页映射表中明确标出所选**图解原子类型**：`order` 流程 / `link` 因果 / `parent` 拆解树 / `membership` 归属 / `contrast` 对比 / `overlap` 协同 / `waterfall` 瀑布桥图 / `matrix_2x2` 战略四象限 / `pyramid` 金字塔模型 / `gantt` 项目甘特图 / `nine_box` 人才盘点九宫格 / `funnel` 转化漏斗 / `cycle` 飞轮闭环 / `swimlane` 跨角色泳道，方便用户核对调整；艺术轨道规划视觉叙事节拍表，不强塞表格/KPI。

### 阶段 3：按已锁定大纲精准生成底稿与逐页文案（生成即适配）

7. **S3 按大纲与版面容量生成底稿与逐页内容 → `【门禁 6：确认底稿与逐页内容】`（选项 A 硬暂停 / 选项 B 自动自检放行）**：
   - 若用户提供了原始业务文档（`.docx` / `.xlsx` / `.csv` / `.pdf` / `.pptx` / `.md`），先运行 [scripts/ingest_source.py](./scripts/ingest_source.py) `<文件或目录> --out source_brief.md --status-json ingest_status.json` 统一提取为结构化 Markdown 底稿（零 AGPL 依赖；**退出码语义**：`0` = 完整提取，`2` = 存在单文件解析失败，`3` = 触发 CSV/Excel/字符上限截断；非 `0` 时 `source_brief.md` 仍会写出部分内容，须先核对 `ingest_status.json` 确认未漏关键数据或调大 `--max-chars` / 显式传 `--allow-partial` 后再进入底稿映射），再做脱敏与大纲映射。
   - 严格按已锁定版式与字数上限产出内容，避免冗余或溢文：
     - `data_report`：仅针对大纲用得到的指标/图表生成 100% 虚构数据底稿 + **闭环算术验算表** + 逐页草稿（结论式标题 ≤18 字、正文 ≤5 条且每条 ≤25 字、涨跌必带 `▲/▼` 与 `+/−`；逻辑图解页按需选用 `L13_逻辑图解` + 14 种原生图解原子 `order`/`link`/`parent`/`membership`/`contrast`/`overlap`/`waterfall`/`matrix_2x2`/`pyramid`/`gantt`/`nine_box`/`funnel`/`cycle`/`swimlane`；每页规划简短「汇报话术示例 + 买家修改提示」写入原生演讲者备注）。
     - `visual_art`：产出**视觉意象分镜稿 + 克制画廊文案**（每页极简金句/短段落 + 材质/作品图注 + 引擎 B 逐页无文字艺术层画面脚本与负空间安全区定义）。
     - `hybrid`：视觉页走分镜稿，仅对穿插的数据页做算术闭环验算。
   - **中文去 AI 味强制润色（调用 `humanizer-zh`）**：凡产出面向买家的逐页示例文案、原生演讲者备注、述职逐字稿及老板追问 Q&A，定稿前必须按本机 `~/.gemini/config/skills/humanizer-zh/SKILL.md` 规范过一遍去 AI 味与真印刷中文标点自检（保留全部事实、数字与限定，清零“全面赋能/形成闭环/不仅…更是…”套话及 `--`/`...`/混用英文直引号）。

### 阶段 4：全篇构建、OOXML 精修与自动/视觉全检

8. **S4 全篇生成、OOXML 精修与自动/视觉全检**（AI 自动执行）：
   - 严格沿用门禁 2 已定调的单页样版母版与引擎直接生成全篇 `v1.pptx`（**首选声明式编译**：按阶段 2 选定的 [registry/blueprints.json](./registry/blueprints.json) 规划叙事骨架，输出 ~220 行 `deck_spec.json`〔显式指定 `style_id` 与 `layout_id`：`L01`–`L21`（支持 5 组 `variant` 快捷路由：`L01:centered`→`L14`、`L01:split`→`L15`、`L02:horizontal`→`L16`、`L04:quad`→`L17`、`L05:mirror`→`L18`；`L02`/`L16` 按 `PH_目录*_N` 自动推断 `tocRows`，亦支持 `meta.tocRows` 显式覆盖）或艺术轨 `AL01`–`AL08`，支持 `fonts` 覆盖扩展开源字体、`L20` 原生配图槽及 `sticker: "fluent:<slug>"` 调用 23 枚 Fluent 3D 透明贴纸〕，调用 [scripts/compile_deck.js](./scripts/compile_deck.js) `--polish` 一次完成 6 套异构造型语法母版编译 + 单遍主题精修；编译底层基于 [registry/styles.json](./registry/styles.json)、共享原语 [surface_primitives.js](./scripts/surface_primitives.js)、[grammar_masters.js](./scripts/grammar_masters.js)（`keynote_bento` / `soft_pastel` / `brutalist_poster` / `tech_hud` 异构空间拓扑）、[master_grid_lib.js](./scripts/master_grid_lib.js) 与 [art_master_lib.js](./scripts/art_master_lib.js)，内置 14 种原生图解原子 [diagram_atoms.js](./scripts/diagram_atoms.js)、矢量图标 [icon_registry.js](./scripts/icon_registry.js) 及 `addSlideNotes()` 演讲者备注；引擎 B 须按 [art-engine-spec.md](./references/art-engine-spec.md) 先顺序生成无文字艺术层并看图确认 0 伪字后再嵌入）。
   - 依次调用内嵌引擎与精修/校验脚本：
     1. **单遍主题注入与 OOXML 精修**：[scripts/polish_ooxml.py](./scripts/polish_ooxml.py)（传入 `--theme <theme.json>` 单遍内存完成 5 项快速失败校验 + 12 槽位主题注入 + `theme1.xml` `latin`/`ea`/`Hans`/`Hant` 字体绑定 + 清空 `pitchFamily`/`charset` + 自动去重多 run 段落 `<a:pPr>` 并置首 + 全量 `srgbClr→schemeClr`（含 `notesSlides`）+ `≥12pt` 兜底 + 传播 `PH_*` 占位符名 + 图表去噪与 XSD 严序 + 剥离遮挡占位符与空 ZIP 目录；按需附加 `--transition fade|morph|push` 与 `--animate fade_in`；使用 `compile_deck.js --polish` 时自动联动执行；详见 [ooxml-pitfalls.md](./references/ooxml-pitfalls.md)）
     2. **渲染前强制早检（必跑，先拦截结构与孤字隐患再渲染）**：
        - `validate.py` OOXML 全量校验：`<skill>/.venv/bin/python <skill>/scripts/ooxml_engine/office/validate.py <out.pptx>`（覆盖 PPTX 15 项校验，必须 0 报错）；
        - **强制必跑**早期结构快检：`<skill>/.venv/bin/python <skill>/scripts/verify_deck.py <out.pptx> --stage early --style-id <S01..S17|A01..A08> [--grammar swiss|bento|pastel|brutalist|hud|gallery] [--no-require-notes]`（自动从 `registry/styles.json` 映射造型语法与线宽白名单，默认开启 `V26` 备注校验，先拦掉 `V17` 超字数、字体、对比度、占位符等问题）；
        - 轻量字宽预演（5–8% 安全余量预警）：`<skill>/.venv/bin/python <skill>/scripts/layout_preflight.py <out.pptx>`（~15ms 事前预警高风险末行孤字与表格撑行，优先精简文案后再进入渲染）。
     3. **PDF 转换（优先使用 `PATH` 或 `env_check.py` 探测出的 `soffice` 实际路径；macOS Apple Silicon 必带 `FONTCONFIG_FILE=/opt/homebrew/etc/fonts/fonts.conf`，若运行环境启用了命令沙箱，仅对本条命令解除沙箱隔离；多皮肤支持单次批量传多个 `.pptx` 共用一次 VCL 冷启）**：
        ```bash
        # macOS Apple Silicon 示例（Intel Mac / Linux 按 env_check.py 实际路径省略或调整 FONTCONFIG_FILE）：
        FONTCONFIG_FILE=/opt/homebrew/etc/fonts/fonts.conf soffice \
          -env:UserInstallation=file:///tmp/lo_studio_run --headless --norestore --nofirststartwizard \
          --convert-to pdf --outdir <preview_dir> <out.pptx> [<skin2.pptx> ...]
        ```
     4. **字体核验与精确 1920×1080 转图（优先使用 `PATH` 或 `env_check.py` 探测出的 `pdffonts` / `pdftoppm` 路径）**：
        ```bash
        pdffonts <preview_dir>/<name>.pdf
        pdftoppm -png -scale-to-x 1920 -scale-to-y 1080 <preview_dir>/<name>.pdf <preview_dir>/slide
        ```
     5. **自动结构 + 零误差像素全检 + 拼图总览**：运行 [scripts/verify_deck.py](./scripts/verify_deck.py)（`--stage final --style-id <style_id> --json <validation.json>`，960×540 `getcolors()` 0 误差像素门禁；艺术轨道加 `--deck-mode visual_art`，混合加 `--deck-mode hybrid`，显式 `--grammar` 优先决定视觉几何/线宽/圆角规则；默认强检 `V26` 演讲者备注，仅在用户显式关闭备注时传 `--no-require-notes`；默认不要求免责标注，开启时传 `--require-disclaimer`；**注意**：JSON 中的 `auto_checks_passed: true` 仅代表自动项通过，必须完成 `pending_checks` 中的 `V15` 视觉目检与 `V23`/`V24` 换肤验证，且对 `V25` 有限黑名单之外的品牌/图片 Logo/虚构合规做人工复核后，才算完整过关）、[scripts/test_theme_swap.py](./scripts/test_theme_swap.py)（纯矢量模式验证 V23/V24 一键换色换字），并运行 [scripts/build_contact_sheet.py](./scripts/build_contact_sheet.py) 生成全套高清缩略图拼图总览 `contact_sheet.png`。
     6. **AI 两级视觉审稿（兼顾效率与小字防漏检）**：
        - **Tier 1（全局节奏与留白总览）**：先读取 `contact_sheet.png` 核验全篇配色节奏、留白与构图变化；
        - **Tier 2（强制读取 `1920×1080` 原图精检，缩略图不可替代小字/表格细查）**：以下页面**必须逐张读取 `1920×1080` 原图**对照 [anti-ai-aesthetics.md](./references/anti-ai-aesthetics.md) 10 项清单与「工作室级审稿自检三问」复核：① **每种新造型语法的首套成品：全页原图精检**；② **复用成熟语法时**：所有**图表页、图解页、表格页、密集文字页、引擎 B 艺术页**以及**任何触发 `layout_preflight.py` / `verify_deck.py` 预警或告警的页面**（仅复用成熟语法且零告警的低密度封面/过渡/封底页可依托拼图总览抽检）。若发现瑕疵，全篇问题改母版、单页问题改单页，递增保存为 `v2/v3…` 重验直至全通过（选项 B 下同一质量问题自动修复 2 次仍未通过必须硬暂停汇报）。

### 阶段 5：多皮肤衍生、中间产物清理与最终交付

9. **S5 多皮肤衍生（按需）、清理与交付归档 → `【门禁 7：真机验收与终稿放行】`**：
    - 若需多皮肤，运行 [scripts/generate_theme_skins.py](./scripts/generate_theme_skins.py) 仅替换 `theme1.xml` 衍生皮肤，并使用单次批量 `soffice --convert-to pdf skin1.pptx skin2.pptx ...` 统一转 PDF 复检。
    - **选项 B（AI 自动确认门禁）下**：仅允许清理本次运行独立临时目录（`.tmp_pptx_run_*`）及 `run_manifest.json` 中登记的新增临时中间产物，**严禁删除/覆盖原始输入、历史版本、最终成品与核心规范文档**，并在交付说明中如实列出**已清理文件/目录清单**，随后一次性交付最终成品包并提醒用户完成真机实测（AI 不代测 PowerPoint / 缺字回退；若启用了演讲者备注或 Morph/切换动效，提醒用户顺手复核备注栏与放映切换效果）。
    - **选项 A（手动确认门禁）下**：交付 PPTX、PDF、1920×1080 PNG、版本记录、自检报告、底图来源说明（引擎 B 时）与开源字体官方下载链接，提醒真机复核 PowerPoint/WPS 编辑性、缺字回退以及已启用的备注栏与放映切换动效，硬暂停等待用户真机实测与终稿放行。
10. **S5.2 终稿结项：自动整理交付包并弹出 macOS 系统保存窗口**：
    - **触发条件（严禁提前触发）**：**仅限**在用户明确回复确认最终成品通过、且明确表示结束项目（如「确认通过，结束项目」）后触发；未收到明确结项指令前严禁拉起保存窗口。
      > **与选项 B 衔接规则**：选项 B 自动在工作区完成成品交付与临时产物清理，但严禁提前弹窗；仍须等待用户明确回复确认最终成品通过且结束项目后，才触发 `S5.2` 交付包整理与系统保存窗口（原选项 B 其余条款保持不变）。
    - **自动整理最终交付物**：按项目交付清单汇总全部已定稿最终产物（带角色与版本号的终版 `.pptx`、PDF 预览版、逐页 `1920×1080` 预览图、全套拼图总览 `contact_sheet.png` 及必要说明文档；调用 `scripts/user_state.py render-copyright --pptx <终版.pptx>` 自动检测是否嵌入 `ICON_` 图标与 `IMG_可爱贴纸_FLUENT_` 贴纸并按实附入【版权声明与使用授权】，且**当成品实际内嵌了 Tabler 矢量图标或 Fluent 3D 贴纸时，强制调用 `scripts/user_state.py render-third-party-notices --pptx <终版.pptx> --out <交付包>/开源许可与第三方声明.txt`** 随交付包一并附带 MIT 版权与许可原文），归集至命名清晰的交付包目录（如 `<模板名>_最终交付_<版本号>/`）。整理时必须确保包内**不含任何临时缓存、调试脚本或中间草稿**，且**严禁删除或覆盖**工作区内历史版本与原始归档。
    - **自动弹出 macOS 原生保存 / 选目录窗口**：
      - 若交付物为**单个文件**（如终版 `.pptx` 或打包 `.zip`），调用 macOS 原生「另存为」窗口（`osascript` `choose file name`，预填规范文件名）；
      - 若交付物为**完整交付文件夹**（含 `.pptx`、PDF、预览图与文档），调用 macOS 原生「选择保存目录」窗口（`osascript` `choose folder`），由用户自主指定目标目录；
      - 必须以**复制（Copy）**方式写入用户选定路径，保留工作区原始归档不动；若目标位置已存在同名文件/文件夹，**严禁静默覆盖**，须经原生弹窗确认或自动追加版本号/时间戳后缀。
    - **异常与权限兜底（禁止静默失败）**：
      - **用户点击「取消」**：优雅中止另存流程，不得报错中断项目，如实告知「已取消另存，最终交付物仍完整保留在工作区目录 `<路径>`」；
      - **环境/沙箱限制**：若当前执行环境无法拉起系统 GUI 弹窗或无权写入工作区外目录，**严禁**自行改存至桌面或其他默认路径冒充完成，必须立即提示用户申请放行权限，或请用户直接输入目标保存路径。
    - **写入后校验与结项汇报**：复制完成后校验目标路径下文件已完整落地且非空，随后向用户输出：① 最终保存的绝对路径；② 交付包内文件清单与数量；③ 工作区归档路径（若启用了自动清理，一并附上本次已清理的临时产物清单）。

---

## 2.5 条件触发式外部 T0 Skill 协同路由（仅命中条件时加载，零上下文浪费）

> 核心色彩、微排版、空间分组、图解密度与动效人格铁律已直接蒸馏固化进 [anti-ai-aesthetics.md](./references/anti-ai-aesthetics.md)、[grid-and-chart-spec.md](./references/grid-and-chart-spec.md) 及底层脚本，任何模型执行均默认生效；以下 3 类高阶场景命中时，再按需加载对应已安装外部 Skill：

| 触发阶段与条件 | 调用外部 Skill | 具体动作与边界 |
| --- | --- | --- |
| **S3 文案/备注/逐字稿润色**（每套商用模板必过） | `humanizer-zh`（`~/.gemini/config/skills/humanizer-zh/SKILL.md`） | 清理页内要点、演讲者备注、述职逐字稿与 Q&A 的 AI 腔与翻译腔；严禁新增未核实事实或改动验算数字 |
| **S1 参考网站/海报/大厂发布会“照这个审美调性做”** | `extract-taste`（`~/.gemini/config/skills/extract-taste/SKILL.md`） | 配合 `extract_brand_profile.py`（12 槽色盘），额外拆解 3–6 条定量审美铁律、招牌元素（Signature Moment）与 Avoid 清单；严禁搬运对方 Logo、文案或版权图片 |
| **S2/S4 含 SaaS / App / 网页产品实景展示页** | `device-frames` & `photographing-software`（`~/.gemini/config/skills/`） | 零积分生成精确硬件比例套壳图或 3D 棚拍光影界面图，作为独立可替换图片层嵌入 PPTX（不与 AI 畸变画图混用） |

---

## 3. 按需加载的参考文档与工具脚本

- **流程与门禁细则**：[references/workflow-and-gates.md](./references/workflow-and-gates.md)
- **28+2 套商业与艺术风格目录（22 商业 S01–S17 含子皮肤与 Flexoki `S02-D`/`S02-E` + 8 艺术 A01–A08）**：[references/style-catalog.md](./references/style-catalog.md)
- **艺术双引擎与 AL01–AL08 母版规范**：[references/art-engine-spec.md](./references/art-engine-spec.md)
- **视觉美学与「去 AI 味」设计参考**：[references/anti-ai-aesthetics.md](./references/anti-ai-aesthetics.md)
- **12 栏商业网格、9 种原生图表/三线表、14 种逻辑/咨询图解原子与 V01–V26 验收标准**：[references/grid-and-chart-spec.md](./references/grid-and-chart-spec.md)
- **OOXML 中文、原生切换/备注与 macOS 渲染避坑手册**：[references/ooxml-pitfalls.md](./references/ooxml-pitfalls.md)
- **Figma 上游协同规范（可选：读链接 / 可视样版微调）**：[references/figma-bridge-spec.md](./references/figma-bridge-spec.md)
- **单一真相源与声明式编译**：[registry/styles.json](./registry/styles.json)（30 套极性无关风格 × 6 套造型语法 × `L01`–`L21`/`AL01`–`AL08` 版式表；`keynote_bento` 与 `soft_pastel` 开启 `allow_subtle_effects`）、[registry/blueprints.json](./registry/blueprints.json)（4 套场景化叙事骨架蓝图：`annual_review`/`pitch_bp`/`product_launch`/`project_proposal`）、[scripts/compile_deck.js](./scripts/compile_deck.js)（声明式 `deck_spec.json` 编译器，支持 `bar`/`hbar`/`line`/`doughnut`/`combo` 双轴柱线组合图/`stacked_100` 100% 横向堆叠图/`radar` 雷达图/`scatter` 散点图/`bubble` 2D 气泡图、`directLabel` 直接标注、`baselineKpi` 同基线多 Run 大数字锁排、`fonts` 扩展字体覆盖、`L20` 原生配图槽位及 `fluent:<slug>` 23 枚 3D 透明贴纸槽）、[scripts/surface_primitives.js](./scripts/surface_primitives.js)（商业/艺术双轨共用造型原语 + `formatBaselineNumber`）、[scripts/grammar_masters.js](./scripts/grammar_masters.js)（`keynote_bento` / `soft_pastel` / `brutalist_poster` / `tech_hud` 异构拓扑商业母版）
- **扩展工具脚本与评测**：[scripts/layout_preflight.py](./scripts/layout_preflight.py)（基于 [registry/font_metrics.json](./registry/font_metrics.json) 的 ~15ms 孤字/表格折行 5–8% 余量预警，已校准 3 款扩展开源字体）、[scripts/diagram_atoms.js](./scripts/diagram_atoms.js)（14 种逻辑/咨询图解原子〔含 `gantt`/`nine_box`/`funnel`/`cycle`/`swimlane`〕+ 演讲者备注）、[scripts/icon_registry.js](./scripts/icon_registry.js)（72 个 `@tabler/icons` MIT 离线布尔并集 `<a:custGeom>` 纯填充单形状矢量图标，数据见 [registry/icons_custgeom.json](./registry/icons_custgeom.json)，商用分发须随交付包附 MIT 声明）、[assets/fluent_stickers/manifest.json](./assets/fluent_stickers/manifest.json)（23 枚 Microsoft Fluent Emoji 3D 透明贴纸，MIT）、[scripts/color_harmony.js](./scripts/color_harmony.js)（`spectral.js` Kubelka-Munk 物理颜料混色 + OKLCH 色阶）、[scripts/extract_brand_profile.py](./scripts/extract_brand_profile.py)（旧 PPT / 参考截图 / PDF 配色提炼，OKLCH 对比度调优）、[scripts/ingest_source.py](./scripts/ingest_source.py)（多格式源文档转 Markdown）、[scripts/build_contact_sheet.py](./scripts/build_contact_sheet.py)（全套高清缩略图拼图总览 / 商品展示长图）、[evals/README.md](./evals/README.md)（Promptfoo 回归评测与 `assert_deck_spec.js` 确定性校验器）
- **第三方开源协议声明**：[THIRD_PARTY_NOTICES.md](./THIRD_PARTY_NOTICES.md)
