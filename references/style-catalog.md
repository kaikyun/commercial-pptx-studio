# 14 种商用可编辑 PPTX 风格目录与 12 槽位主题色表（S01–S14）

> **设计原则**：所有风格均基于 100% `schemeClr` 12 槽位主题色 + 开源可商用思源字体（`Source Han Serif CN` / `Source Han Sans CN`，仅 Regular/Bold）+ 纯原生矢量与图表，确保买家一键换色/换字与跨平台不乱版。部分风格（如 S01/S02/S03/S05–S07/S09–S10/S12–S13）的审美原型参考自 MIT 协议仓库 `qybaihe/codex-ppt` 并针对纯原生可编辑 PPTX 做了去位图重构与 WCAG AA 对比度校准。

---

## 一、快速路由总览（按用户指令匹配 `style_id`）

| 编号 | 风格名称 | 派系 | 字体搭配（Major / Minor） | 母版引擎路径 | 最适岗位 / 场景 |
| --- | --- | --- | --- | --- | --- |
| **S01** | 瑞士国际主义 · 克莱因蓝网格 | 杂志极简 | `Source Han Sans CN` / `Source Han Sans CN` | 直接复用 `master_grid_lib.js`（开网格线） | 科技战略、增长复盘、互联网汇报 |
| **S02** | 独立杂志 · Monocle / 经济学人风 | 杂志极简 | `Source Han Serif CN` / `Source Han Sans CN` | 直接复用 `master_grid_lib.js`（内置 3 套皮肤） | 年终总结、经营复盘、品牌白皮书 |
| **S03** | 东方留白 · 原研哉“空”之美学 | 杂志极简 | `Source Han Serif CN` / `Source Han Sans CN` | 直接复用 `master_grid_lib.js`（加大留白） | 消费美学、建筑空间、高管思辨 |
| **S04** | 麦肯锡 / BCG 顶级咨询极简风 | 杂志极简 | `Source Han Sans CN` / `Source Han Sans CN` | 直接复用 `master_grid_lib.js`（结论横条+来源脚注） | 战略咨询、投行研报、商业计划书 |
| **S05** | 暗调旗舰 · Apple Keynote Bento 风 | 苹果 / 科技旗舰 | `Source Han Sans CN` / `Source Han Sans CN` | 动态扩展 Bento 模块母版（暗底 + `1px` 细描边） | 新品发布、SaaS 路演、AI 技术大会 |
| **S05-L** | 亮调苹果极简 · 产品发布会 Bento 风 | 苹果 / 科技旗舰 | `Source Han Sans CN` / `Source Han Sans CN` | 动态扩展 Bento 模块母版（纯白+浅云灰卡片+克制蓝，零侵权字体/商标） | 消费电子/软硬件发布、产品经理复盘、极简商业方案 |
| **S06** | 深翠流金 · AI 与科创路演风 | 苹果 / 科技旗舰 | `Source Han Sans CN` / `Source Han Sans CN` | 动态扩展暗底证据面板 + 顶导航母版 | 科创路演、国创赛/挑战杯、AI 融资 BP |
| **S07** | 深海钴蓝 · 工业智造 HUD 风 | 暗调科技 | `Source Han Sans CN` / `Source Han Sans CN` | 动态扩展工程蓝图网格 + 遥测细线母版 | 工业智造、机器人、供应链、硬件汇报 |
| **S08** | 黑金静奢 · 私人银行 / 峰会风 | 暗调科技 | `Source Han Serif CN` / `Source Han Sans CN` | 直接复用 `master_grid_lib.js`（全篇暗底反转） | 财富管理、集团年会、高端峰会 |
| **S09** | 新粗野主义 · 创客先锋海报风 | 先锋创意 | `Source Han Sans CN` / `Source Han Sans CN` | 动态扩展粗黑 `2.5pt` 框 + 45° 硬偏移矢量阴影母版 | 创意提案、黑客松、年轻化营销 |
| **S10** | 暗盒孟菲斯 · 高饱和波普风 | 先锋创意 | `Source Han Sans CN` / `Source Han Sans CN` | 动态扩展纯黑舞台 + 顶白条 + 矢量几何色块母版 | Z 世代策划、消费营销、潮流电商 |
| **S11** | 包豪斯几何 · 原色构成派 | 先锋创意 | `Source Han Sans CN` / `Source Han Sans CN` | 动态扩展粗黑轴线 + 原色几何构成母版 | 品牌重塑、设计作品集、文化艺术 |
| **S12** | 冰川澄蓝 · 医疗与智慧教育风 | 清爽行业 | `Source Han Sans CN` / `Source Han Sans CN` | 直接复用 `master_grid_lib.js`（冰白底+浅蓝框） | 医疗健康、学术答辩、智慧教育 |
| **S13** | 宋锦宣纸 · 新中式东方人文风 | 清爽行业 | `Source Han Serif CN` / `Source Han Sans CN` | 直接复用 `master_grid_lib.js`（宣纸底+卷轴细框） | 文旅非遗、国风消费、茶酒品牌 |
| **S14** | 北欧森系 · 可持续 ESG / 消费自然风 | 清爽行业 | `Source Han Serif CN` / `Source Han Sans CN` | 直接复用 `master_grid_lib.js`（燕麦底+鼠尾草绿） | ESG 报告、美妆/家居/食品、组织文化 |

---

## 二、标准 12 槽位 OOXML 主题色预设（可直接写入 `theme1.xml`）

> 槽位约定：`lt1` 主画布、`lt2` 高亮辅助底、`dk1` 主墨正文、`dk2` 深底/章节大数主色、`accent1` 图表主系列、`accent2` 唯一高亮点睛色（全篇像素 ≤ 2%）、`accent3` 次要灰、`accent4` 极细分割线/非重点柱、`accent5` 上涨语义绿、`accent6` 下跌语义红、`hlink`/`folHlink` 链接色。

> **推荐原则（无固定默认皮肤）**：当用户未指定具体风格时，须根据其岗位/行业场景从 4 大派系中**动态挑选 3 个不同派系、明暗/气质有区分度的风格**供点选（例如：科技/产品类优先推 `S05-L` / `S05` / `S07`；路演/战略/高管汇报优先推 `S06` / `S08` / `S02-B`；咨询/财务/复盘优先推 `S04` / `S01` / `S02-A`；品牌/营销/策展优先推 `S09` / `S13` / `A01`–`A06`），**严禁无论什么场景都习惯性首推 `S02-A`**。

### S02-A · 画廊冷灰钴蓝（克制冷调杂志风皮肤，已全检实测）
```json
{
  "name": "GalleryColdCobalt",
  "lt1": "F8F9FA", "dk1": "111318", "dk2": "141923", "lt2": "EBEEF2",
  "accent1": "1F2937", "accent2": "2563EB", "accent3": "525C68", "accent4": "BCC4CE",
  "accent5": "157347", "accent6": "B42318", "hlink": "1D4ED8", "folHlink": "525C68"
}
```

### S02-B · 投行深翠暖铜（静奢金融年报皮肤，已全检实测）
```json
{
  "name": "BankerEmeraldBronze",
  "lt1": "F7F8F6", "dk1": "141716", "dk2": "12372A", "lt2": "E9EDE8",
  "accent1": "12372A", "accent2": "9A6728", "accent3": "555E5A", "accent4": "B8C1BC",
  "accent5": "1F6E4A", "accent6": "9E2A2B", "hlink": "12372A", "folHlink": "555E5A"
}
```

### S02-C · 暖纸朱砂（经典 Monocle 杂志风，已全检实测）
```json
{
  "name": "SwissEditorialMagazine",
  "lt1": "F6F3EC", "dk1": "1A1A1A", "dk2": "17243E", "lt2": "ECE7DC",
  "accent1": "17243E", "accent2": "E4572E", "accent3": "6B6B66", "accent4": "B9B4A8",
  "accent5": "2E7D5B", "accent6": "A4262C", "hlink": "17243E", "folHlink": "6B6B66"
}
```

### S01 · 瑞士国际主义 · 克莱因蓝网格
```json
{
  "name": "SwissKleinEditorial",
  "lt1": "FAFAF8", "dk1": "0A0A0A", "dk2": "002FA7", "lt2": "F0F0EE",
  "accent1": "0A0A0A", "accent2": "002FA7", "accent3": "595959", "accent4": "D4D4D2",
  "accent5": "157347", "accent6": "C81E1E", "hlink": "002FA7", "folHlink": "595959"
}
```

### S03 · 东方留白 · 原研哉“空”之美学
```json
{
  "name": "KenyaHaraZen",
  "lt1": "F7F5F0", "dk1": "1C1B19", "dk2": "2B2926", "lt2": "ECE9E1",
  "accent1": "2B2926", "accent2": "B83B2B", "accent3": "635F58", "accent4": "CBC6BC",
  "accent5": "2F6F4E", "accent6": "A4262C", "hlink": "2B2926", "folHlink": "635F58"
}
```

### S04 · 麦肯锡 / BCG 顶级咨询极简风
```json
{
  "name": "ConsultingExecutive",
  "lt1": "FFFFFF", "dk1": "111827", "dk2": "0A2540", "lt2": "F1F5F9",
  "accent1": "0A2540", "accent2": "0066CC", "accent3": "4B5563", "accent4": "CBD5E1",
  "accent5": "15803D", "accent6": "B91C1C", "hlink": "0066CC", "folHlink": "4B5563"
}
```

### S05 · 暗调旗舰 · Apple Keynote Bento 风（暗底系）
```json
{
  "name": "AppleKeynoteBento",
  "lt1": "090A0F", "dk1": "F5F7FA", "dk2": "161822", "lt2": "161822",
  "accent1": "2997FF", "accent2": "F5A623", "accent3": "9CA3AF", "accent4": "2A2F42",
  "accent5": "34D399", "accent6": "F87171", "hlink": "2997FF", "folHlink": "9CA3AF"
}
```

### S05-L · 亮调苹果极简 · 产品发布会 Bento 风（商用合规：思源黑体 CN，无专有字体/图标）
```json
{
  "name": "AppleLightKeynote",
  "lt1": "FFFFFF", "dk1": "1D1D1F", "dk2": "1D1D1F", "lt2": "F5F5F7",
  "accent1": "1D1D1F", "accent2": "0071E3", "accent3": "6E6E73", "accent4": "D2D2D7",
  "accent5": "1E7E34", "accent6": "C9302C", "hlink": "0071E3", "folHlink": "6E6E73"
}
```

### S06 · 深翠流金 · AI 与科创路演风（暗底系）
```json
{
  "name": "DarkEmeraldRoadshow",
  "lt1": "061A17", "dk1": "F4FBF9", "dk2": "0F3830", "lt2": "0F3830",
  "accent1": "2DD4BF", "accent2": "F3C663", "accent3": "9CB5B0", "accent4": "1E4D44",
  "accent5": "34D399", "accent6": "F87171", "hlink": "2DD4BF", "folHlink": "9CB5B0"
}
```

### S07 · 深海钴蓝 · 工业智造 HUD 风（暗底系）
```json
{
  "name": "IndustrialCobaltHUD",
  "lt1": "071326", "dk1": "F1F5F9", "dk2": "102A52", "lt2": "102A52",
  "accent1": "38BDF8", "accent2": "FFB800", "accent3": "94A3B8", "accent4": "1E3A5F",
  "accent5": "34D399", "accent6": "FB7185", "hlink": "38BDF8", "folHlink": "94A3B8"
}
```

### S08 · 黑金静奢 · 私人银行 / 峰会风（暗底系）
```json
{
  "name": "ObsidianChampagneLuxury",
  "lt1": "111214", "dk1": "F4F1EA", "dk2": "1C1E22", "lt2": "1C1E22",
  "accent1": "8E8A82", "accent2": "C6A46C", "accent3": "A39F96", "accent4": "2F3136",
  "accent5": "4ADE80", "accent6": "F87171", "hlink": "C6A46C", "folHlink": "A39F96"
}
```

### S09 · 新粗野主义 · 创客先锋海报风
```json
{
  "name": "NeoBrutalistZine",
  "lt1": "FFFDF5", "dk1": "000000", "dk2": "000000", "lt2": "FEF08A",
  "accent1": "000000", "accent2": "7C3AED", "accent3": "3F3F46", "accent4": "E4E4E7",
  "accent5": "15803D", "accent6": "DC2626", "hlink": "7C3AED", "folHlink": "3F3F46"
}
```

### S10 · 暗盒孟菲斯 · 高饱和波普风（暗底系）
```json
{
  "name": "MemphisPopPlayful",
  "lt1": "000000", "dk1": "FFFFFF", "dk2": "141414", "lt2": "1A1A1A",
  "accent1": "00CFFF", "accent2": "FFE600", "accent3": "BDBDBD", "accent4": "333333",
  "accent5": "00E699", "accent6": "FF2E7E", "hlink": "FFE600", "folHlink": "BDBDBD"
}
```

### S11 · 包豪斯几何 · 原色构成派
```json
{
  "name": "BauhausPrimary",
  "lt1": "F4F1EA", "dk1": "141414", "dk2": "1D3557", "lt2": "E8E3D9",
  "accent1": "1D3557", "accent2": "D62828", "accent3": "57534E", "accent4": "C7C0B5",
  "accent5": "2A7F62", "accent6": "B91C1C", "hlink": "1D3557", "folHlink": "57534E"
}
```

### S12 · 冰川澄蓝 · 医疗与智慧教育风
```json
{
  "name": "ClinicalIceBlue",
  "lt1": "F6FAFD", "dk1": "0F172A", "dk2": "0F52BA", "lt2": "E6F1FC",
  "accent1": "0F52BA", "accent2": "D95D00", "accent3": "475569", "accent4": "CBDCEB",
  "accent5": "15803D", "accent6": "B91C1C", "hlink": "0F52BA", "folHlink": "475569"
}
```

### S13 · 宋锦宣纸 · 新中式东方人文风
```json
{
  "name": "HeritageParchmentGold",
  "lt1": "F3EAD8", "dk1": "1A1615", "dk2": "2C1D14", "lt2": "E6DAC3",
  "accent1": "2C1D14", "accent2": "9E2A2B", "accent3": "5C4E44", "accent4": "C4B49A",
  "accent5": "2B6E4B", "accent6": "9E2A2B", "hlink": "9E2A2B", "folHlink": "5C4E44"
}
```

### S14 · 北欧森系 · 可持续 ESG / 消费自然风
```json
{
  "name": "NordicSageESG",
  "lt1": "F5F5F0", "dk1": "24312C", "dk2": "2C4037", "lt2": "E8ECE6",
  "accent1": "486357", "accent2": "9B6B3B", "accent3": "56635D", "accent4": "C2CAC4",
  "accent5": "2D724F", "accent6": "A43832", "hlink": "2C4037", "folHlink": "56635D"
}
```

---

## 三、艺术视觉风格扩展目录（A01–A06 · 双引擎 `art_master_lib.js`）

> 用于 `deck_mode = visual_art` 或 `hybrid` 的品牌提案、艺术策展、作品集、发布会与人文美学模板；详细母版蓝图与无文字 AI 艺术层铁律见 [art-engine-spec.md](./art-engine-spec.md)。

| 编号 | 艺术风格名称 | 推荐引擎 | 字体搭配（Major / Minor） | 核心视觉特征 | 最适场景 |
| --- | --- | --- | --- | --- | --- |
| **A01** | **新中式宋代水墨 · 宣纸石青画册风** | **引擎 B**（无文字水墨底图 + 原生文字） | `Source Han Serif CN` / `Source Han Sans CN` | 温润宣纸 `#F5F1E8` + 远山枯枝负空间留白 + 宋瓷石青 `#2C4A47` + 朱砂点睛 | 东方美学品牌、茶器/非遗/文旅、文化策展、国风发布会 |
| **A02** | **包豪斯构成主义 · 原色几何海报风** | **引擎 A**（100% 纯矢量艺术母版） | `Source Han Sans CN` / `Source Han Sans CN` | 非对称大原色几何构成块 + 强对比黑线与硬边画框 + 原生图片占位符 | 品牌重塑、设计师作品集、建筑/工业创意提案 |
| **A03** | **新粗野拼贴 Zine · 先锋实验画册风** | **引擎 A**（100% 纯矢量艺术母版） | `Source Han Sans CN` / `Source Han Sans CN` | 2pt 粗黑描边 + 45° 硬阴影色块 + 醒目荧光黄/玫红撞色拼贴 | 潮流营销、独立出版、创意工作室、黑客松路演 |
| **A04** | **原研哉禅意画廊 · 极简光影留白风** | **引擎 B**（极简光影摄影 + 原生文字） | `Source Han Serif CN` / `Source Han Sans CN` | ≥60% 呼吸留白 + 静谧建筑/器物自然光影摄影 + 极细银灰线条 | 空间设计、极简消费品、高管理念发布、艺术展画册 |
| **A05** | **印象派油画肌理 · 莫奈艺术画册风** | **引擎 B**（无文字油画笔触底图 + 原生文字） | `Source Han Serif CN` / `Source Han Sans CN` | 柔和灰蓝/雾绿/陶粉油画质感笔触 + 干净负空间留白 + 诗意宋体排印 | 美妆香氛、艺术教育、文旅活动、高端生活美学 |
| **A06** | **暗房复古胶片 · 摄影画册风** | **引擎 B**（胶片纪实摄影 + 暗底原生文字） | `Source Han Serif CN` / `Source Han Sans CN` | 深炭黑底 `#161513` + 暖琥珀/陶红点睛 + 画廊三联摄影拼贴 | 摄影作品集、影视/音乐企划、先锋生活方式品牌 |

### A01 · 新中式宋代水墨（`SongInkEditorial`，引擎 B 实测）
```json
{
  "name": "SongInkEditorial",
  "lt1": "F5F1E8", "dk1": "1E2224", "dk2": "2C4A47", "lt2": "EAE3D5",
  "accent1": "2C4A47", "accent2": "B83B28", "accent3": "67635B", "accent4": "CFC7B8",
  "accent5": "3A6B5C", "accent6": "A33224", "hlink": "2C4A47", "folHlink": "67635B"
}
```

### A02 · 包豪斯构成主义（`BauhausConstructivist`，引擎 A）
```json
{
  "name": "BauhausConstructivist",
  "lt1": "F4F0E6", "dk1": "141414", "dk2": "1D3557", "lt2": "E6DFD1",
  "accent1": "1D3557", "accent2": "D62828", "accent3": "524E48", "accent4": "C9C1B2",
  "accent5": "E9B44C", "accent6": "9B2226", "hlink": "1D3557", "folHlink": "524E48"
}
```

### A05 · 印象派油画肌理（`MonetGalleryOil`，引擎 B）
```json
{
  "name": "MonetGalleryOil",
  "lt1": "F6F5F0", "dk1": "1E262C", "dk2": "2F4858", "lt2": "E8ECE9",
  "accent1": "3B6273", "accent2": "C97B63", "accent3": "5E6B73", "accent4": "C8D0CE",
  "accent5": "5D8A78", "accent6": "B35A4A", "hlink": "2F4858", "folHlink": "5E6B73"
}
```

### A06 · 暗房复古胶片（`RetroFilmEditorial`，引擎 B）
```json
{
  "name": "RetroFilmEditorial",
  "lt1": "161513", "dk1": "F3EEE4", "dk2": "24211D", "lt2": "24211D",
  "accent1": "C4A77D", "accent2": "D95D39", "accent3": "A39B8F", "accent4": "3A352E",
  "accent5": "6B9E78", "accent6": "C94A4A", "hlink": "C4A77D", "folHlink": "A39B8F"
}
```
