# OOXML 中文排版、PptxGenJS 与 macOS 渲染避坑手册

本手册沉淀自真实工程排障，**所有陷阱均已在 `scripts/polish_ooxml.py` 与标准命令行中固化解决**；当扩展新母版或新风格时须严格遵守以下规则。

---

## 1. OOXML 中文字体绑定铁律（解决中文缺字与乱回退）
- **根因**：
  1. `pptxgenjs` 默认仅更新 `theme1.xml` 的 `<a:latin>`，却把 `<a:font script="Hans" typeface="等线 Light"/>` 留在主题里；
  2. `pptxgenjs` 写入 `<a:latin typeface="+mn-lt" pitchFamily="34" charset="0"/>`、`<a:ea ... charset="-122"/>`、`<a:cs typeface="+mn-lt" charset="-120"/>`，导致 LibreOffice 将中文错误路由至无中文字形的西文/希伯来字体（如 `FrankRuhlHofshi-Bold` / `LinuxLibertineG`）。
- **唯一正确写法**（已固化于 `scripts/polish_ooxml.py`）：
  1. 在 `ppt/theme/theme1.xml` 的 `majorFont` / `minorFont` 中同时写入 `<a:latin>`、`<a:ea>`、`<a:font script="Hans">` 与 `<a:font script="Hant">`，并将 `<a:cs typeface=""/>` 置空；
  2. 全篇清理所有 `<a:latin>`、`<a:ea>`、`<a:cs>`、`<a:buFont>` 上的 `pitchFamily` 与 `charset` 属性，将 `<a:cs>` 规范为 `+mj-cs` / `+mn-cs`，并设置 `lang="zh-CN"`；
  3. 替换 `docProps/app.xml` 与母版 `<a:buFont>` 中残留的 `Arial`。

## 2. macOS Apple Silicon 下 LibreOffice 无头转换规范
- **根因**：
  1. 若当前运行环境启用了 macOS 命令沙箱，沙箱会拦截 LibreOffice 的 AppKit `InitVCL`（Signal 6 崩溃），此时须**仅对 `soffice` 单独解除沙箱隔离执行**（其余 `node`/`python`/`pdffonts`/`pdftoppm` 可留在沙箱内）；无沙箱的普通本地终端直接执行即可；
  2. LibreOffice 捆绑的 Fontconfig 默认查找 Intel 路径 `/usr/local/etc/fonts/fonts.conf`，在 Apple Silicon 上找不到 `~/Library/Fonts/` 里的思源字体；
  3. 并发或多轮转换共用默认用户配置目录容易卡死或锁文件冲突。
- **标准命令**（多皮肤可单次传入多个 `.pptx` 批量转换，共用一次 VCL 冷启）：
  ```bash
  FONTCONFIG_FILE=/opt/homebrew/etc/fonts/fonts.conf /opt/homebrew/bin/soffice \
    -env:UserInstallation=file:///tmp/lo_studio_run \
    --headless --norestore --nofirststartwizard \
    --convert-to pdf --outdir <preview_dir> <pptx_path> [<skin2.pptx> ...]
  ```
- **精确 1920×1080 转图**（避免 `-r 144` 舍入成 `1921×1080`）：
  ```bash
  /opt/homebrew/bin/pdftoppm -png -scale-to-x 1920 -scale-to-y 1080 <pdf_path> <preview_dir>/slide
  ```

## 3. PptxGenJS 5 个高频陷阱与固化解法
1. **`defineSlideMaster` 静默忽略 `oval` 键**：仅支持 `rect` / `line` / `text` / `placeholder` / `image`。画时间轴圆点时，在母版中先建 `rect`（命名为 `DECO_节点_*`），由 `polish_ooxml.py` 将 `<a:prstGeom prst="rect"/>` 精准改为 `ellipse`。
2. **填充图形传 `line: { width: 0 }` 反生成 `1pt` 边框**：`pptxgenjs` 将 `0` 视作 falsy 而默认回退为 `1pt`（`w="12700"`）。填充色块/短块一律**不传 `line` 属性**，并由 `polish_ooxml.py` 强制写入 `<a:ln><a:noFill/></a:ln>`。
3. **`addTable` 的 `margin` 单位是 pt 而非 inch**：`0.06in = 4.3pt`、`0.08in = 5.8pt`；同时在 `polish_ooxml.py` 中对 `<a:tcPr>` 统一写入精确 EMU（`marL="73152" marR="73152" marT="54864" marB="54864"`）。
4. **占位符 `<p:cNvPr name="..."/>` 被 PptxGenJS 写成 `Text 0`**：须由 `polish_ooxml.py` 根据版式顺序映射表将语义名称（`PH_眉标`、`PH_标题`、`PH_正文`、`PH_页码` 等）同步回写至 `slideLayout*.xml` 与 `slide*.xml`。
5. **母版预置未绑定 `PH_图表`/`PH_表格` 占位符会遮挡原生对象导致无法点击编辑（含 PptxGenJS 丢弃 `type="tbl"` 陷阱）**：在 `defineSlideMaster` 中定义了 `PH_图表` / `PH_表格` 占位符但页内用坐标 `addChart`/`addTable` 添加对象时，PptxGenJS 会在 `<p:graphicFrame>` 正上方残留一层同尺寸透明 `<p:sp>` 拦截鼠标点击；且 PptxGenJS v4 序列化 `type: "tbl"` 时会直接丢弃 `type` 属性，输出无类型的 `<p:ph idx="..."/>`。解法：不在母版预置未绑定图表/表格占位符；同时 `polish_ooxml.py` 与 `verify_deck.py`（V12）均已升级为按 `type in ("chart", "tbl", None)`、`PH_图表`/`PH_表格` 前缀及**与 `<p:graphicFrame>` 几何重叠**三重规则自动剥离与拦截。

## 4. OOXML XSD 校验与图表细节
- **空 ZIP 目录项与单遍主题注入**：`pptxgenjs`（内嵌 `JSZip`）会写出空目录项触发 `validate.py` 告警，`polish_ooxml.py --theme <theme.json>` 已合并原 `apply_theme.js` 的 5 项快速失败校验、`<c:crossesAt val="autoZero"/>` 修复与空目录项剥离，单遍内存完成并经 `try/finally + os.replace` 原子写盘。
- **多 run 富文本段落重复 `<a:pPr>`（`pptxgenjs 4.0.1` 已知缺陷）**：当同一段落包含多个富文本 run（如同段变色指标或 `matrix_2x2` 标题+副标）时，`pptxgenjs 4.0.1` 会在每个 `<a:r>` 前重复写入 `<a:pPr>`，违反 OOXML `CT_TextParagraph` XSD（`<a:p>` 内仅允许最多 1 个 `<a:pPr>` 且须居首位）。`polish_ooxml.py` 的 `dedup_paragraph_ppr()` 已自动在所有 slide/layout/master/notes/chart XML 中清除重复 `<a:pPr>` 并将保留的 `<a:pPr>` 置首。
- **图表 XSD 子元素严格序（含 `CT_DLbl`）**：`c:catAx`/`c:valAx`、`c:dLbls`、`c:dLbl`、`c:ser`（柱/折线/环形）、`c:legend` 的子标签顺序在 XSD 中极严格，任何新增节点必须通过 `insert_ordered()` 按各自专属顺序表插入。特别注意：**单个 `<c:dLbl>` 必须使用 `DLBL_ORDER`（`<c:idx>` 必须排首位），严禁混用 `DLBLS_ORDER` 把 `<c:txPr>` 插在 `<c:idx>` 之前**，否则 PowerPoint/WPS 桌面端会锁定图表无法编辑数据（已在 `polish_ooxml.py` 自动重排、`verify_deck.py` V22 自动校验）。
- **环形图各扇区百分比对比度与中心数字边界**：`pptxgenjs` 会为每个扇区生成独立 `<c:dLbl>` 并写死 `dk1` Regular，须在 `polish_ooxml.py` 中遍历每个 `<c:dLbl>` 按扇区底色明暗分别设为 `lt1 Bold` 或 `dk1 Bold`；环形中心叠加大数字（如 `FIX_环形居中数字`）须将文本框边界收紧在空心圆内部，并使用 `breakLine: true` 独立段落居中，避免遮挡扇区点击编辑。
- **折线图峰值与终点防碰撞**：为 `accent2` 峰值圆点同时补 `0.5pt accent2` 边框（确保 LibreOffice 显色），并将下降段终点标签设为 `<c:dLblPos val="b"/>` 避开折线。

## 5. 原生页面切换（Morph）、克制动画与演讲者备注 XSD 规范
- **Morph 平滑切换的跨版本兼容与 XSD 校验**：PowerPoint 2016+ Morph 属于扩展命名空间 `p159`（`http://schemas.microsoft.com/office/powerpoint/2015/09/main`），直接写 `<p:transition><p159:morph/></p:transition>` 会导致 ISO-29500 `pml.xsd` 校验失败。正确写法是包裹在 `<mc:AlternateContent>` 内（`Choice Requires="p159"` 放 `<p159:morph option="byObject"/>` 与 `p14:dur`，`Fallback` 放标准 `<p:transition><p:fade/></p:transition>`），并按 `CT_Slide` 顺序插在 `<p:timing>` / `<p:extLst>` 之前（已固化于 `polish_ooxml.py --transition morph`）。
- **克制入场动画（`--animate fade_in`）与 PptxGenJS `id="25"` 撞号坑**：严禁按 `<p:spTree>` 写入顺序硬截断前 6 个元素或给每个 `withEffect` 拆独立顶层 `<p:par>` 并写死相同延迟（会导致后半页开场常驻、底部结论先于主图出场、同组元素同时乱飘）。`polish_ooxml.py` 已升级为：**① 先执行 `_ensure_unique_spids()` 全页去重 `cNvPr/@id`**（根除 PptxGenJS 硬编码页码 `sldNum id="25"` 与多元素页第 25 个图形撞号的隐藏 Bug）；**② 按 `L01–L13` 版式语义与视觉阅读顺序归为逻辑区块**（页眉/标题/页码/坐标轴常驻，主图先于底部结论，同卡/同行/同象限/同流程步含图标与底框同步入场）；**③ 在单个自动入口 `mainSeq` `<p:par>` 容器内以 `afterEffect (0ms)` + `withEffect` 递增延迟（默认 `--animate-stagger-ms 180`，即 `0 → 180 → 360ms…`）输出**（`click` 模式则为每个逻辑块生成独立 `delay="indefinite"` 点击组），100% 通过 `validate.py` OOXML 校验。支持 `--animate-only` 仅重排动效而不改动既有图表与视觉。
- **演讲者备注（`notesSlides`）字体清理**：PptxGenJS `slide.addNotes()` 会生成 `notesMaster1.xml` 与 `notesSlide*.xml`（默认可能带西文字体或小字号），`polish_ooxml.py` 已同步对其执行 `replace_srgb_with_scheme` 与 `normalize_fonts_in_tree`，确保备注页同样零硬编码 RGB、字体规范为 `+mn-lt`/`+mn-ea`。
