# Figma 上游协同规范（可选分支：读链接 / 画样版）

> 本规范为 `commercial-pptx-studio` 的**可选上游增强分支**。**默认完全走纯本地流程（`figma_mode = none`）**，仅当用户在门禁 1 显式选择接入 Figma 时按需加载，不增加常规本地运行的任何步骤或依赖。

---

## 一、两种可选切入模式（门禁 1 点选）

| 模式 | 适用场景 | 用户需要提供什么 | 核心产出 |
| --- | --- | --- | --- |
| **`none`（默认）** | 日常高速批量生产商用 `.pptx` 模板 | 无需任何操作 | 保持 100% 纯本地闭环 |
| **`from_url`（参考链接驱动）** | 看到高审美 Figma Design / Slides 设计稿，想精准对齐其网格比例、字号层级与配色氛围 | 1 个你有查看权限的 Figma 文件/节点链接（Community 文件需先点击「Open in Figma」存至个人草稿箱） | 提取精确 12 槽位主题色 JSON + 网格/字号参数 → 直通本 Skill 原生母版构建 |
| **`draft_in_figma`（可视化样版微调）** | 不找参考稿，希望在可视化画布里用鼠标亲手微调 1 页样版的构图、留白或色块 | 无需找参考（仅需完成一次 Figma 账号授权） | AI 在你的 Figma 账号中新建 1 页可编辑样版 → 你在画布拖拽调好后 → AI 读回坐标与色值并编译为 100% 原生 `.pptx` |

---

## 二、前置铁律（合规与安全红线）

1. **商用版权边界（仅学骨架与色盘，严禁搬运资产）**：
   - 使用 `from_url` 读取参考稿时，**仅提取**画布网格比例、留白节奏、字号阶梯、色彩体系（映射为 12 个 `schemeClr` 槽位并校准 WCAG AA ≥ 4.5:1）；
   - **严禁**直接搬运原稿的版权文案、公司名/Logo、非开源商用字体（一律替换为 SIL OFL 1.1 的思源宋体 CN / 思源黑体 CN）或第三方付费插画/照片素材。
2. **OAuth 授权与权限硬暂停（遵守全局铁律第 5 条）**：
   - 即使在 **选项 B（AI 自动确认门禁）** 下，只要调用 Figma MCP 遇到未登录、OAuth 授权弹窗或目标文件无权访问，**必须立即硬暂停交由用户人工完成授权**；严禁尝试绕过或索取凭据。
3. **必载配套 Figma 技能（避免 Plugin API 报错）**：
   - 调用 `get_design_context` 前，须先加载 `figma-design-to-code` 技能；
   - 调用 `create_new_file` 前，须先加载 `figma-create-new-file` 技能；
   - 调用 `use_figma` 前，须先加载 `figma-use` 技能（操作 Figma Slides 时同步加载 `figma-use-slides`）。
4. **终稿质量标准不变**：
   - 无论上游是否经过 Figma，阶段 4 仍必须严格产出 **100% 原生可编辑 `.pptx`**（命名中文母版 + `PH_*` 占位符 + 100% `schemeClr` + 原生图表/三线表 + `polish_ooxml.py --theme` + `validate.py` OOXML 全量校验 + `verify_deck.py` V01–V26 + `1920×1080` 渲染目检）。

---

## 三、标准执行链路

### 分支 A：`from_url`（读取 Figma 参考链接 → 落地原生母版）
1. **读取设计上下文**：
   - 优先通过 `figma_figma` MCP 调用 `get_variable_defs`（读取 Color/Typography Variables）、`get_metadata`（获取画板尺寸与层级树）、`get_screenshot`（视觉复核整体气质），必要时先加载 `figma-design-to-code` 后调用 `get_design_context`。
2. **映射到 `commercial-pptx-studio` 参数**：
   - 将提取的主背景、正文墨色、卡片面、品牌主色、强调色映射至标准 12 槽位（`lt1`/`dk1`/`lt2`/`dk2`/`accent1..6`/`hlink`/`folHlink`），并用对比度规则校准正文 `≥ 4.5:1`、大字 `≥ 3.0:1`；
   - 将原稿字体映射为商用开源字体对（默认标题 `Source Han Serif CN` / 正文 `Source Han Sans CN`，纯现代无衬线风全用 `Source Han Sans CN`）；
   - 记录画布主留白区、标题区高度、栏宽比例与卡片圆角/边框倾向（如 Bento 风格在 `verify_deck.py` 中传入 `--grammar bento`）。
3. **回流门禁 1 与门禁 2**：
   - 在门禁 1 确认单中展示提炼后的 12 槽位色表与版式映射；放行后直接进入门禁 2 生成 1 页原生 `.pptx` + `1920×1080` PNG 单页样版。

### 分支 B：`draft_in_figma`（AI 在 Figma 建 1 页可视样版 → 用户微调 → 读回编译 `.pptx`）
1. **在 Figma 创建 16:9 单页样版**：
   - 确认 `whoami` 账号可用后，加载 `figma-create-new-file`、`figma-use` 与 `figma-use-slides`，调用 `create_new_file` 新建 `1920×1080`（16:9）Figma Slides（或 Design）文件；
   - 按门禁 1 已确认的 12 槽位配色、12 栏网格与内容轨道，用 `use_figma` 绘制 1 页代表性样版，并附 `get_screenshot` 预览与 Figma 编辑链接发给用户。
2. **用户可视化微调（画布协作暂停点）**：
   - 暂停等待用户在 Figma 画布里自由拖动、调整留白/配色/字号；用户调完后回复 **「Figma 样版已调好」**（或无需修改直接确认）。
3. **读回精确参数并编译为原生 `.pptx` 单页样版（衔接门禁 2）**：
   - 通过 `get_metadata` / `get_variable_defs` / `get_screenshot` 读取用户微调后的最新坐标、色值与层级，将其精确翻译回 `master_grid_lib.js` / `art_master_lib.js` 的 16:9 英寸坐标（`px / 144 = in`），经 `polish_ooxml.py` + `validate.py` + `1920×1080` 渲染后提交门禁 2 最终确认；
   - 门禁 2 通过后，进入门禁 3（选项 A / B）并沿用同一母版完成整套 `.pptx` 生产。
