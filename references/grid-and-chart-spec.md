# 12 栏瑞士网格、原生图表/三线表、逻辑图解原子与 V01–V26 验收清单

---

## 一、画布与 12 栏网格数学体系（16:9 宽屏）

- **画布尺寸**：`13.333in × 7.500in`（渲染 `1920×1080` PNG 时精确满足 `1in = 144px`）
- **安全区**：
  - 内容主体：`x ∈ [0.667, 12.667]`（左右各留 `0.667in`），`y ∈ [0.60, 6.60]`
  - 页脚带：`y ∈ [6.90, 7.225]`（`0.5pt accent4` 通栏页脚线在 `y = 6.90`，文字/页码在 `y = 6.975`）
- **12 栏参数**：单栏宽 `0.78in`，栏间距（Gutter）`0.24in`，步长 `1.02in`
  - 栏起点：`colX(c) = 0.667 + (c - 1) × 1.02`
  - 栏终点：`colEnd(c) = 0.667 + (c - 1) × 1.02 + 0.78`
  - 跨栏宽：`span(c1, c2).w = (c2 - c1 + 1) × 1.02 - 0.24`

---

## 二、内置 13 套命名中文母版版式蓝图（`scripts/master_grid_lib.js`）

| 版式名称 | 网格构图 | 视觉重心 | 适用页面类型 |
| --- | --- | --- | --- |
| `L01_封面` | 标题栏 1–8；竖线在 `colEnd(9)`；元信息栏 10–12 | 深底 `dk2` + 54pt 大标题 + `accent2` 短块（留白 ≥55%） | 封面 |
| `L02_目录` | 标题/导语栏 1–4；栏 5 空；条目栏 6–12 | 右侧细线分隔的有序章节列表 | 目录 |
| `L03_章节过渡` | 160pt 序号栏 1–5；标题栏 7–12 | 左侧超大章节序号 + 标题上方短块（留白 ≥55%） | 章节过渡页 |
| `L04_核心KPI看板` | 主 KPI 栏 1–6（96pt）；栏 7 空；次 KPI ×3 栏 8–12（54pt） | 左侧 96pt 主数字 | 年度/季度核心 KPI 总账 |
| `L05_单图解读` | 54pt 锚点数字+标签+3 要点栏 1–4；栏 5 空；图表栏 6–12 | 右侧大图表 + 左侧清晰数字锚点 | 目标完成、品类排行等单图分析 |
| `L06_双图对比` | 左图栏 1–7；中竖线 `x=7.687`；右图栏 8–12 | 7:5 非对称双图对比（须说明是否同刻度） | 渠道占比+ROI、大促对比+增速 |
| `L07_复盘归因矩阵` | 6+6 四象限（十字线 `x=6.667`/`y=4.50`，0.75pt） | 左上 Q1 象限 `lt2` 微底色 + 短块高亮 | 问题与短板归因矩阵 |
| `L08_明年路线图` | Q1–Q4 各占 3 栏；横轴 `y=3.75`（0.75pt）+ 4 个圆点节点 | 通栏时间轴 + `accent2` 关键节点 | 季度/阶段路线图 |
| `L09_预算人手表格` | 54pt 锚点数字+3 要点栏 1–4；原生三线表栏 5–12 | 右侧编辑部三线表 | 预算、人手、ROI 测算 |
| `L10_封底` | 主文案栏 1–7；联系信息栏 10–12；反白底线 `y=6.90` | 深底 `dk2` + 54pt 结束大字（留白 ≥55%） | 封底 |
| `L11_要点与引文` | 左侧 54pt 次级大数栏 1–4；右侧指标短标栏 6–7 + 说明栏 8–12 | 左侧大数 + 右侧真实指标短标（无 `01–05` 假序号） | 团队/服务/能力亮点汇总 |
| `L12_通栏趋势图` | 上方 12 栏通栏宽幅折线图；下方 3 栏横向洞察条 | 全幅时间序列走势（专门用于打破连续 `L05` 重复） | 12 月趋势、年度波动曲线 |
| `L13_逻辑图解` | 顶部标题 + `y=2.20–5.75` 12 栏开放矢量图解区 + 底部 `PH_导语` 收口条 | 原生 DrawingML 逻辑图示（避开难改的 SmartArt） | 流程/因果/拆解树/归属矩阵/对比/协同页 |

---

## 二·补充：14 种原生矢量逻辑/咨询图解原子、Tabler 图标与 Fluent 3D 贴纸

1. **14 种逻辑与咨询图解原子**（[scripts/diagram_atoms.js](../scripts/diagram_atoms.js)，已从 `master_grid_lib.js` 统一导出，全绑 `schemeClr` 与 `+mj-lt`/`+mn-lt`，字号 ≥12pt，元素前缀 `DIAG_`）：
   - `order` → `drawOrderFlow()`：3–5 步横向流程/阶段推进卡 + 方向箭头 + 可选图标；
   - `link` → `drawLinkCausal()`：左侧驱动因子 → 中央核心引擎枢纽 → 右侧产出结果；
   - `parent` → `drawParentTree()`：顶层目标 → 2–4 个战略支柱 → 底层执行子项（正交树连线）；
   - `membership` → `drawMembershipGrid()`：2–4 个带标头分组容器 + 内部独立成员卡片；
   - `contrast` → `drawContrastSplit()`：左栏现状/方案 A vs 右栏目标/方案 B + 中央 `VS` 分界轴；
   - `overlap` → `drawOverlapSynergy()`：2–3 个半透明主题色交叠圆 + 中央协同核心标注 + 右侧结构化解读卡；
   - `waterfall` → `drawWaterfallBridge()`：4–8 柱盈亏/营收方差拆解瀑布桥图（自动累计基线、虚线桥接、涨跌 `▲+`/`▼−` 语义色）；
   - `matrix_2x2` → `drawMatrix2x2()`：带坐标轴箭头的 2×2 战略优先级/SWOT/风险四象限矩阵；
   - `pyramid` → `drawPyramidModel()`：3–4 层阶梯金字塔 + 水平引导线对齐右侧结构化解读卡；
   - `gantt` → `drawGanttTimeline()`：左侧任务泳道 + 顶部周期网格 + 语义状态条 + 里程碑菱形；
   - `nine_box` → `drawNineBoxGrid()`：HRBP 3×3 人才绩效/潜力九宫格；
   - `funnel` → `drawFunnelStages()`：3–5 层转化/筛选漏斗（倒梯形 + 诚实比例宽度 + 右侧转化率对齐卡，仅 1 个瓶颈/转化焦点层用 `accent2`）；
   - `cycle` → `drawCycleFlywheel()`：3–6 节点顺时针飞轮闭环 + 虚线回写中央共享枢纽 + 右侧沉淀清单（吸收自 `diagram-design` Loop 规范）；
   - `swimlane` → `drawSwimlaneProcess()`：2–4 条跨角色/部门泳道 + 正交交接连线（禁止单步骤跨双泳道）。

   > **图解设计铁律（吸收自 `cathrynlavery/diagram-design`，MIT）**：① **删除即最高级设计（密度 4/10）**：单张图解严格控制在 **≤ 9 个节点**，超过 9 个必须拆为两页；凡是 3 列表格就能讲清的内容，绝不强行画图解；② **焦点克制**：每张图解仅允许 **1–2 个** `accent2` 焦点元素，其余退回 `accent1`/`text2`/`accent4`；③ **去投影 + 正交连线**：零默认投影，改用细边框（`0.5–0.75pt`）与微底色（`lt2`）区分层级；若布局本身已清晰表达关系则删除多余连线，连线走正交折线不斜拉、不穿过非端点框、标签不压线；④ **诚实比例**：漏斗宽度须按真实比例或有序递减，禁止欺骗性等宽。
2. **72 个原生 `<a:custGeom>` 纯填充矢量图标注册表**（[scripts/icon_registry.js](../scripts/icon_registry.js) + [registry/icons_custgeom.json](../registry/icons_custgeom.json)）：
   - 由 `@tabler/icons` v3.56.0（**MIT License**，`Copyright (c) 2020-2026 Paweł Kuna`，`https://github.com/tabler/tabler-icons`）经离线 Stroke-to-Outline + 2D 布尔并集（[scripts/build_icon_registry.py](../scripts/build_icon_registry.py)）预编译为严格 Y-down 外环顺时针 / 内孔逆时针闭合填充路径；
   - 每个图标均为**单个原生 `<a:custGeom>` 纯填充形状**（`<a:solidFill><a:schemeClr/></a:solidFill>` + `<a:ln><a:noFill/></a:ln>`），任意缩放（`0.24in–4.0in`）笔触等比不变形、无 V09 线宽冲突、100% 支持一键换色（V23），元素前缀 `ICON_`；
   - 完整兼容原有 32 个业务图标 ID 并扩展 40 个高频财务/科技/供应链/咨询图标（共 72 个，同时支持直接传入 Tabler slug）；
   - **商用合规必做**：Tabler Icons 允许商用但不可免署名，商业交付包必须通过 `scripts/user_state.py render-third-party-notices` 随包附带 MIT 版权与许可声明原文（详见 [THIRD_PARTY_NOTICES.md](../THIRD_PARTY_NOTICES.md)）。
3. **23 枚 Microsoft Fluent Emoji 3D 透明贴纸库（MIT）**（[assets/fluent_stickers/manifest.json](../assets/fluent_stickers/manifest.json)）：
   - 精选 `rocket`、`sparkles`、`light_bulb`、`chart_increasing`、`trophy`、`robot` 等 23 枚高频透明 PNG，专供 `soft_pastel`（`S15`–`S17`）及轻潮风格 Layer-2 贴纸槽位使用；
   - 声明式调用：`sticker: "fluent:rocket"` 或 `{ fluent: "rocket", slot: "cover_right" }`，`compile_deck.js` 自动嵌入并命名为 `IMG_可爱贴纸_FLUENT_<slug>`（通过 V11 透明度与面积 `≤22%` 校验）；
   - **商用合规必做**：`user_state.py render-third-party-notices --pptx <out.pptx>` 与 `render-copyright --pptx <out.pptx>` 会自动检测内嵌贴纸并随包附带 `microsoft/fluentui-emoji` MIT 原文声明。
4. **逐页原生演讲者备注、同基线数字锁排 & 可选原生切换**：
   - 使用 `addSlideNotes(slide, { script, editTip, dataTip })` 写入结构化原生备注；
   - 使用 `formatBaselineNumber(pres, value, unit, opts)`（或声明式 `baselineKpi`）在单段落多 Run 内锁排大数字与单位（如 `2.86` + `亿元`），杜绝跨框基线漂移；
   - 在 `polish_ooxml.py` 通过 `--motion-personality auto|premium|corporate|playful|energetic`、`--transition auto|none|fade|morph|push` 与 `--animate none|fade_in` 注入通过 `validate.py` OOXML 校验的原生切换与分层入场（吸收自 `motion-art-direction` + `animation-principles`：按 6 套语法自动锁定动效人格与时长，单页 `auto` Stagger 总时长自动封顶 `≤ 700ms`，封面/封底默认克制留静；Morph 自动携带 `<mc:Fallback><p:transition><p:fade/></p:transition></mc:Fallback>`）。

---

## 三、原生图表与三线编辑表规范

1. **所有原生图表通用规范**（由 `scripts/polish_ooxml.py` 自动强化）：
   - 必须内嵌 `.xlsx` 数据，颜色 100% 为 `schemeClr`，字体 100% 引用 `+mn-lt`/`+mn-ea` 且 **≥ 12pt**；
   - 图表区与绘图区：`<a:noFill/>` + 无边框；无 3D/阴影/渐变；**无图表内标题**（标题写在页标题或 `PH_KPI标签`）；
   - 网格线：仅水平主网格线（`0.5pt accent4`），无垂直网格线；纵轴隐藏轴线与刻度线；横轴 `0.75pt dk1` 无刻度线；
   - **数据形状定图型与主体占幅（吸收自 `chart-animation`）**：图表区应占该页主体视觉面积的 60–80%，依据数据关系选图（趋势→折线、构成→100%堆叠/环形、方差→瀑布、双指标→双轴组合、多维→雷达、关联→散点/气泡），优先使用 `directLabel` 直接标注减少视线往返；
   - 色彩策略：单色主系列（`accent1`）+ 至多 1 个重点柱/点/扇区高亮（`accent2`），非重点数据退为 `accent4`；
   - 柱状/条形图：`gapWidth=80`、纯色无边框；折线图：主线 `2.25pt` 无平滑、仅起点/峰值/终点标圆点与数据标签（终点在下降段时标签置下方防撞线）；环形图：孔径 `72%`、扇区 `≤ 4`、扇区间 `1.5pt lt1` 描边、按扇区明暗对比自动选用 `lt1`/`dk1` Bold 百分比标签；
   - **高阶原生图表（Phase 3，`compile_deck.js` + `polish_ooxml.py` 原生支持）**：
     - **双轴柱线组合图（`type: "combo"`）**：主左轴柱状体（`accent1`）+ 次右轴折线率值（`accent2`，`2.25pt` + 圆点标记），隐藏次横轴并设 `crosses="max"` 确保右轴停靠右侧、仅主左轴保留 `0.5pt accent4` 水平网格线；
     - **100% 横向堆叠占比条（`type: "stacked_100"`）**：`barGrouping="percentStacked"` + `overlap=100` + 隐藏冗余横轴 + 内部直接居中标注（自动按各段明暗选高对比度 `lt1`/`dk1` 标签）。
2. **原生三线编辑表规范**：
   - 无竖线、无斑马纹、无整体填充；表头 `12pt Bold accent3` 底部 `0.75pt dk1`；表体 `16pt dk1` 行底 `0.5pt accent4`；合计行顶部 `0.75pt dk1`；至多 1 个重点格填 `lt2`；
   - 文字列左对齐、数字列右对齐；单元格边距左右 `0.08in`（`73152 EMU`）、上下 `0.06in`（`54864 EMU`）；行高 `≥ 0.60in`；行列上限 `1 表头 + ≤6 数据行`、`≤5 列`。

---

## 四、V01–V26 二元验收清单（支持 `--stage early` 与 `--stage final` 两阶段质检）

> - `--stage early`：仅执行 XML 结构/字体/配色/网格/对比度/图表/备注秒级快检（无需先跑 LibreOffice 渲染，适合单页样版与高频调试）。
> - `--stage final`（默认）：执行全量 XML + `1920×1080` PNG 留白与撞色像素硬门禁；附加 `--json <validation.json>` 输出按页归类的结构化质检报告，配合 `build_contact_sheet.py` 生成全套拼图总览。

| 编号 | 检查项 | 方法 | 通过标准 |
| --- | --- | --- | --- |
| **V01** | 画布尺寸 | 结构 | `13.333in × 7.500in` |
| **V02** | 最小字号 | 结构 | 全篇所有文字（含页码、图表、表格）`≥ 12pt` |
| **V03** | 字体白名单 | 结构 + `pdffonts` | 仅含指定开源商用字体（Regular/Bold），0 `Light`/`Medium`/`SemiBold`/`Heavy`、0 `Arial` |
| **V04** | 颜色主题化 | 结构 | `theme1.xml` 外硬编码 `srgbClr` = `0`，全部为 `schemeClr` |
| **V05** | 版式与占位符 | 结构 | 每页绑定命名版式；非占位符文本框仅限 `FIX_`（每页 `≤ 2` 个）或 `DIAG_`（原生图解原子）开头 |
| **V06** | 网格对齐 | 结构 | 元素左右边缘落在 12 栏起点/终点集合内（±0.025in），短强调块/节点左对齐栏起点（`DIAG_`/`ICON_` 子元件由 V07 安全区统一约束） |
| **V07** | 安全区 | 结构 | 主体在 `x 0.667–12.667`、`y 0.60–6.60` 内；页脚在 `y 6.90–7.225` 内 |
| **V08** | 留白占比 | 渲染 PNG | 内容页背景像素 `≥ 30%`；封面/章节/封底 `≥ 55%`（精确 `1920×1080`；`--stage early` 跳过并记入 `pending_checks`；`visual_art` 肌理艺术轨仅输出信息指标、不因肌理背景判失败） |
| **V09** | 分割线线宽 | 结构 | 按语法白名单严格校验（`swiss`: `0.5/0.75pt`；`bento`: `0.5/0.75/1.0pt`；`hud`: `0.5–1.5pt`；`brutalist`/`gallery`: 最高 `2.5pt`；`DIAG_`/`ICON_` 允许 `0.5–1.5pt`，图表允许 `1.5pt`/`2.25pt`） |
| **V10** | 无禁用效果 | 结构 | 发光、内阴影、3D、倒影在全语法严格为 `0`；渐变与外阴影仅对 **`keynote_bento`（`S05`/`S05-L`/`S06`/`S08`）白名单放行**「100% `schemeClr` 线性微渐变（2–3 stop）+ `≤ 8%` 不透明度 `schemeClr` 柔和环境外投影」，其余 4 套语法仍严格禁止一切渐变与投影 |
| **V11** | 圆角与图片 | 结构 | `swiss`/`hud` 严格 `roundRect = 0`；`bento`/`brutalist`/`gallery` 允许圆角；非艺术轨道 `<p:pic>` 与 `ppt/media/*` = `0` |
| **V12** | 图表原生 | 结构 | 全部图表为原生对象且含内嵌 `.xlsx` 数据 |
| **V13** | 表格原生 | 结构 | 全部表格为原生 `a:tbl`，行列与行高符合规范 |
| **V14** | 无溢出无重叠 | 结构预检 + 渲染目检 | `verify_deck.py` 自动执行同页文本框碰撞与中英文溢框高度估算预检（`--stage early` 即可拦截），并结合 1920×1080 PNG 逐页目检确认无截断、无异常遮挡与孤字断行 |
| **V15** | 单一视觉重心 | 渲染目检 | 每页具清晰单一主视觉锚点 |
| **V16** | 展示数字数量 | 结构 | 每页 L1（`≥ 96pt`）元素 `≤ 1` 个 |
| **V17** | 文案体量 | 结构 | 标题单行 `≤ 18` 汉字且 `≤ 2` 行；正文 `≤ 5` 条且每条 `≤ 25` 字 |
| **V18** | 对比度 | 结构 + 渲染 | 正文对比度 `≥ 4.5:1`；`accent2` 文字仅用于 `≥ 24pt` |
| **V19** | 撞色控制 | 结构 + 渲染 | 每页 `accent2` 元素 `≤ 3` 个；全篇撞色像素占比：常规商业语法 `≤ 2.0%`、粗野主义（`brutalist`）`≤ 4.0%`、艺术轨（`visual_art`）`≤ 12.0%` |
| **V20** | 涨跌表达 | 结构 | 所有涨跌数值同时带 `▲`/`▼` 与 `+`/`−` 符号 |
| **V21** | 页面标配元素 | 结构 | 内页具备 `PH_眉标`、页眉线、`PH_页码`；角标按 `show_disclaimer` 参数严格一致 |
| **V22** | 图表样式 | 结构 | 无图区/绘图区边框与填充、无 3D、仅水平 `0.5pt accent4` 网格线、无内标题 |
| **V23** | 一键换配色 | 实测渲染 | 仅修改 `theme1.xml` 色表重渲染：图形/图表/表格全同步变色，旧色残留 ≈ `0%` |
| **V24** | 一键换字体 | 实测渲染 | 仅修改 `theme1.xml` 字体重渲染：全篇文字（含图表/表格）全同步切换且版式不乱 |
| **V25** | 真实品牌文字初筛 | 结构（有限黑名单） | 扫描预设真实品牌/平台黑名单文字为 0（**仅作有限文字初筛，不能替代未列名品牌、图片 Logo 与数据虚构性的人工合规审查**） |
| **V26** | 演讲者备注（默认开启） | 结构 | 默认要求每页均含非空原生演讲者备注（汇报话术 + 买家修改提示）；仅当显式关闭备注时传 `--no-require-notes` 跳过 |
