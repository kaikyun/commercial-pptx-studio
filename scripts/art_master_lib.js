/**
 * Dual-Engine Artistic Slide Master Library (Engine A: Vector Art + Engine B: Textless Art Layer + Native Text)
 * for commercial-pptx-studio.
 *
 * Canvas: 13.333 x 7.5 in (16:9 LAYOUT_WIDE)
 * Layouts: A01_艺术封面 through A08_艺术封底
 * - 100% schemeClr + major/minor theme font slots (Source Han Serif CN / Source Han Sans CN)
 * - Zero forced tables or KPI charts; gallery breathing room & native replaceable image frames
 * - Auto-resolves skill-local node_modules/pptxgenjs
 */

const pptxgen = require("pptxgenjs");
const { applyTheme } = require("./ooxml_engine/apply_theme.js");
const { addSlideNotes } = require("./diagram_atoms.js");
const { ICON_NAMES, addIcon, listIcons } = require("./icon_registry.js");

const FONT_MAJOR = "+mj-lt";
const FONT_MINOR = "+mn-lt";

const ART_LAYOUTS = {
  A01: "A01_艺术封面",
  A02: "A02_画廊大图叙事",
  A03: "A03_三联摄影拼贴",
  A04: "A04_大留白宣言引文",
  A05: "A05_非对称图文画册",
  A06: "A06_艺术目录序言",
  A07: "A07_色块拼贴作品展",
  A08: "A08_艺术封底",
};

const ART_THEMES = {
  SongInkEditorial: {
    name: "SongInkEditorial",
    engine: "art_layer_hybrid",
    headFontFace: "Source Han Serif CN",
    bodyFontFace: "Source Han Sans CN",
    colors: {
      lt1: "F5F1E8", // 温润宣纸底
      dk1: "1E2224", // 松烟深墨正文
      dk2: "2C4A47", // 宋瓷石青主色
      lt2: "EAE3D5", // 浅宣纸画框底
      accent1: "2C4A47", // 石青青瓷
      accent2: "B83B28", // 印泥朱砂点睛
      accent3: "67635B", // 淡墨次要灰
      accent4: "CFC7B8", // 宣纸细线灰
      accent5: "3A6B5C", // 竹青绿
      accent6: "A33224", // 赭红
      hlink: "2C4A47",
      folHlink: "67635B",
    },
  },
  BauhausConstructivist: {
    name: "BauhausConstructivist",
    engine: "vector_art",
    headFontFace: "Source Han Sans CN",
    bodyFontFace: "Source Han Sans CN",
    colors: {
      lt1: "F4F0E6",
      dk1: "141414",
      dk2: "1D3557",
      lt2: "E6DFD1",
      accent1: "1D3557",
      accent2: "D62828",
      accent3: "524E48",
      accent4: "C9C1B2",
      accent5: "E9B44C",
      accent6: "9B2226",
      hlink: "1D3557",
      folHlink: "524E48",
    },
  },
  NeoBrutalistZine: {
    name: "NeoBrutalistZine",
    engine: "vector_art",
    headFontFace: "Source Han Sans CN",
    bodyFontFace: "Source Han Sans CN",
    colors: {
      lt1: "FFFDF4",
      dk1: "0D0D0D",
      dk2: "0D0D0D",
      lt2: "FDE047",
      accent1: "0D0D0D",
      accent2: "E11D48",
      accent3: "3F3F46",
      accent4: "D4D4D8",
      accent5: "16A34A",
      accent6: "7C3AED",
      hlink: "E11D48",
      folHlink: "3F3F46",
    },
  },
  ZenGalleryMinimal: {
    name: "ZenGalleryMinimal",
    engine: "art_layer_hybrid",
    headFontFace: "Source Han Serif CN",
    bodyFontFace: "Source Han Sans CN",
    colors: {
      lt1: "F7F5F0",
      dk1: "1C1B19",
      dk2: "2B2926",
      lt2: "ECE8DF",
      accent1: "2B2926",
      accent2: "9E3A2B",
      accent3: "6E6A63",
      accent4: "D4CFC4",
      accent5: "3D6352",
      accent6: "8C3B2B",
      hlink: "2B2926",
      folHlink: "6E6A63",
    },
  },
  MonetGalleryOil: {
    name: "MonetGalleryOil",
    engine: "art_layer_hybrid",
    headFontFace: "Source Han Serif CN",
    bodyFontFace: "Source Han Sans CN",
    colors: {
      lt1: "F6F5F0",
      dk1: "1E262C",
      dk2: "2F4858",
      lt2: "E8ECE9",
      accent1: "3B6273",
      accent2: "C97B63",
      accent3: "5E6B73",
      accent4: "C8D0CE",
      accent5: "5D8A78",
      accent6: "B35A4A",
      hlink: "2F4858",
      folHlink: "5E6B73",
    },
  },
  RetroFilmEditorial: {
    name: "RetroFilmEditorial",
    engine: "art_layer_hybrid",
    headFontFace: "Source Han Serif CN",
    bodyFontFace: "Source Han Sans CN",
    colors: {
      lt1: "161513",
      dk1: "F3EEE4",
      dk2: "24211D",
      lt2: "24211D",
      accent1: "C4A77D",
      accent2: "D95D39",
      accent3: "A39B8F",
      accent4: "3A352E",
      accent5: "6B9E78",
      accent6: "C94A4A",
      hlink: "C4A77D",
      folHlink: "A39B8F",
    },
  },
};

/**
 * Helper: Set a full-bleed textless art background image (Engine B) as the slide's true OOXML background
 * (<p:bg><p:bgPr><a:blipFill>), so slide master accents, hairlines, footers, page numbers, and native
 * text placeholders ALWAYS render cleanly above the artwork and buyers can replace it via Format Background.
 */
function addArtBackground(slide, imagePath) {
  slide.background = { path: imagePath };
}

/**
 * Helper: Insert a gallery/editorial artwork image with distortion-free cover cropping.
 */
function addArtImage(slide, { path, x, y, w, h, objectName = "ART_作品图" }) {
  slide.addImage({
    path,
    x,
    y,
    w,
    h,
    sizing: { type: "cover", w, h },
    altText: objectName,
  });
}

/**
 * Create a 16:9 Artistic Presentation supporting Engine A (Vector Art) & Engine B (Art Layer Hybrid).
 *
 * @param {object} [opts]
 * @param {string} [opts.title="艺术视觉模板_v1"]
 * @param {string} [opts.subject=""]
 * @param {string} [opts.author=""]
 * @param {string} [opts.footerText="艺术策展与品牌提案 · 2026"]
 * @param {boolean} [opts.showDisclaimer=false]
 * @param {string} [opts.disclaimerText="示例内容，请替换"]
 * @param {object} [opts.theme=ART_THEMES.SongInkEditorial]
 * @param {"vector_art"|"art_layer_hybrid"} [opts.renderEngine]
 * @param {boolean} [opts.vectorDecor=false] - Enable bold geometric accents (Bauhaus/Brutalist Engine A)
 */
function createArtPresentation(opts = {}) {
  const {
    title = "艺术视觉模板_v1",
    subject = "",
    author = "",
    footerText = "艺术策展与品牌提案 · 2026",
    showDisclaimer = false,
    disclaimerText = "示例内容，请替换",
    theme = ART_THEMES.SongInkEditorial,
    renderEngine,
    vectorDecor,
  } = opts;

  const resolvedTheme = theme || ART_THEMES.SongInkEditorial;
  const engine = renderEngine || resolvedTheme.engine || "art_layer_hybrid";
  const useBoldVector = typeof vectorDecor === "boolean" ? vectorDecor : engine === "vector_art";

  const pres = new pptxgen();
  pres.layout = "LAYOUT_WIDE"; // 13.333 x 7.5 in
  pres.title = title;
  pres.subject = subject;
  pres.author = author;
  pres.company = "";

  pres.theme = {
    headFontFace: resolvedTheme.headFontFace || "Source Han Serif CN",
    bodyFontFace: resolvedTheme.bodyFontFace || "Source Han Sans CN",
  };

  const C = pres.SchemeColor;

  const galleryFooterObjects = () => {
    const objs = [
      {
        text: {
          text: footerText,
          options: {
            objectName: "DECO_页脚文字",
            x: 0.72,
            y: 6.96,
            w: 6.0,
            h: 0.28,
            fontFace: FONT_MINOR,
            fontSize: 12,
            charSpacing: 0.8,
            color: C.accent3,
            align: "left",
            valign: "middle",
            margin: 0,
          },
        },
      },
    ];
    if (showDisclaimer) {
      objs.push({
        text: {
          text: disclaimerText,
          options: {
            objectName: "DECO_示例标注",
            x: 8.6,
            y: 6.96,
            w: 3.1,
            h: 0.28,
            fontFace: FONT_MINOR,
            fontSize: 12,
            color: C.accent3,
            align: "right",
            valign: "middle",
            margin: 0,
          },
        },
      });
    }
    return objs;
  };

  const gallerySlideNum = {
    x: 11.85,
    y: 6.96,
    w: 0.76,
    h: 0.28,
    fontFace: FONT_MINOR,
    fontSize: 12,
    color: C.accent3,
    align: "right",
    valign: "middle",
  };

  // ==========================================================================
  // A01_艺术封面 — Open left negative space for title; right/full canvas for art
  // ==========================================================================
  const a01Objs = [
    ...(useBoldVector
      ? [
          {
            rect: {
              objectName: "DECO_构成主色块",
              x: 8.6,
              y: 0,
              w: 4.733,
              h: 7.5,
              fill: { color: C.text2 },
            },
          },
          {
            rect: {
              objectName: "DECO_构成点睛条",
              x: 8.32,
              y: 0.9,
              w: 0.28,
              h: 2.6,
              fill: { color: C.accent2 },
            },
          },
        ]
      : []),
    {
      placeholder: {
        options: {
          name: "PH_眉标",
          type: "body",
          x: 0.82,
          y: 0.76,
          w: 6.2,
          h: 0.34,
          fontFace: FONT_MINOR,
          fontSize: 12,
          bold: true,
          charSpacing: 2.4,
          color: C.accent3,
          align: "left",
          valign: "top",
          margin: 0,
        },
        text: "2026 / SPRING EXHIBITION",
      },
    },
    {
      rect: {
        objectName: "DECO_封面朱砂标",
        x: 0.82,
        y: 2.42,
        w: 0.42,
        h: 0.06,
        fill: { color: C.accent2 },
      },
    },
    {
      placeholder: {
        options: {
          name: "PH_标题",
          type: "title",
          x: 0.82,
          y: 2.66,
          w: 6.4,
          h: 2.05,
          fontFace: FONT_MAJOR,
          fontSize: 52,
          bold: true,
          color: C.text1,
          align: "left",
          valign: "top",
          lineSpacingMultiple: 1.15,
          margin: 0,
        },
        text: "艺术主标题",
      },
    },
    {
      placeholder: {
        options: {
          name: "PH_导语",
          type: "body",
          x: 0.82,
          y: 4.86,
          w: 5.8,
          h: 0.82,
          fontFace: FONT_MAJOR,
          fontSize: 18,
          color: C.accent3,
          align: "left",
          valign: "top",
          lineSpacingMultiple: 1.45,
          margin: 0,
        },
        text: "副标题与策展意象一句话",
      },
    },
    {
      line: {
        objectName: "DECO_封面细底线",
        x: 0.82,
        y: 6.18,
        w: 5.2,
        h: 0,
        line: { color: C.accent4, width: 0.6 },
      },
    },
    {
      placeholder: {
        options: {
          name: "PH_正文",
          type: "body",
          x: 0.82,
          y: 6.34,
          w: 5.6,
          h: 0.56,
          fontFace: FONT_MINOR,
          fontSize: 12,
          charSpacing: 0.8,
          color: C.accent3,
          align: "left",
          valign: "top",
          lineSpacingMultiple: 1.4,
          margin: 0,
        },
        text: "品牌 / 策展方 · 2026",
      },
    },
  ];
  pres.defineSlideMaster({
    title: ART_LAYOUTS.A01,
    background: { color: C.background1 },
    objects: a01Objs,
  });

  // ==========================================================================
  // A02_画廊大图叙事 — Left 60% full-height gallery artwork frame, Right 40% serene text
  // ==========================================================================
  pres.defineSlideMaster({
    title: ART_LAYOUTS.A02,
    background: { color: C.background1 },
    objects: [
      ...galleryFooterObjects(),
      {
        rect: {
          objectName: "DECO_作品画框底",
          x: 0.72,
          y: 0.68,
          w: 7.15,
          h: 5.98,
          fill: { color: C.background2 },
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_配图_主",
            type: "pic",
            x: 0.72,
            y: 0.68,
            w: 7.15,
            h: 5.98,
          },
          text: "点击插入画廊作品图",
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_眉标",
            type: "body",
            x: 8.42,
            y: 0.78,
            w: 4.18,
            h: 0.32,
            fontFace: FONT_MINOR,
            fontSize: 12,
            bold: true,
            charSpacing: 2.0,
            color: C.accent2,
            align: "left",
            valign: "top",
            margin: 0,
          },
          text: "02 / 器物与光影",
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_标题",
            type: "title",
            x: 8.42,
            y: 1.32,
            w: 4.18,
            h: 1.45,
            fontFace: FONT_MAJOR,
            fontSize: 32,
            bold: true,
            color: C.text1,
            align: "left",
            valign: "top",
            lineSpacingMultiple: 1.2,
            margin: 0,
          },
          text: "画廊叙事标题",
        },
      },
      {
        line: {
          objectName: "DECO_画廊短线",
          x: 8.42,
          y: 2.98,
          w: 0.68,
          h: 0,
          line: { color: C.text2, width: 1.0 },
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_正文",
            type: "body",
            x: 8.42,
            y: 3.24,
            w: 4.18,
            h: 2.1,
            fontFace: FONT_MINOR,
            fontSize: 15,
            charSpacing: 0.4,
            color: C.text1,
            align: "left",
            valign: "top",
            lineSpacingMultiple: 1.65,
            margin: 0,
          },
          text: "克制的三行策展叙事文字",
        },
      },
      {
        line: {
          objectName: "DECO_注脚细线",
          x: 8.42,
          y: 5.58,
          w: 4.18,
          h: 0,
          line: { color: C.accent4, width: 0.5 },
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_图注",
            type: "body",
            x: 8.42,
            y: 5.74,
            w: 4.18,
            h: 0.88,
            fontFace: FONT_MINOR,
            fontSize: 12,
            charSpacing: 0.5,
            color: C.accent3,
            align: "left",
            valign: "top",
            lineSpacingMultiple: 1.5,
            margin: 0,
          },
          text: "材质 · 尺寸 · 工艺说明",
        },
      },
    ],
    slideNumber: gallerySlideNum,
  });

  // ==========================================================================
  // A03_三联摄影拼贴 — Staggered 3-panel exhibition triptych + clean captions
  // ==========================================================================
  const triSpecs = [
    { idx: 1, x: 0.72, y: 2.12, w: 3.72, h: 3.18 },
    { idx: 2, x: 4.8, y: 1.82, w: 3.72, h: 3.48 },
    { idx: 3, x: 8.88, y: 2.12, w: 3.72, h: 3.18 },
  ];
  const a03Objs = [
    ...galleryFooterObjects(),
    {
      placeholder: {
        options: {
          name: "PH_眉标",
          type: "body",
          x: 0.72,
          y: 0.62,
          w: 4.2,
          h: 0.3,
          fontFace: FONT_MINOR,
          fontSize: 12,
          bold: true,
          charSpacing: 2.0,
          color: C.accent2,
          align: "left",
          valign: "top",
          margin: 0,
        },
        text: "03 / 工艺与空间三联",
      },
    },
    {
      placeholder: {
        options: {
          name: "PH_标题",
          type: "title",
          x: 0.72,
          y: 0.98,
          w: 7.4,
          h: 0.72,
          fontFace: FONT_MAJOR,
          fontSize: 30,
          bold: true,
          color: C.text1,
          align: "left",
          valign: "top",
          margin: 0,
        },
        text: "三联画廊主题标题",
      },
    },
    {
      placeholder: {
        options: {
          name: "PH_导语",
          type: "body",
          x: 8.6,
          y: 1.04,
          w: 4.0,
          h: 0.66,
          fontFace: FONT_MINOR,
          fontSize: 13,
          color: C.accent3,
          align: "right",
          valign: "top",
          lineSpacingMultiple: 1.45,
          margin: 0,
        },
        text: "右上简短策展引言",
      },
    },
  ];
  triSpecs.forEach((p) => {
    a03Objs.push(
      {
        rect: {
          objectName: `DECO_三联框底_${p.idx}`,
          x: p.x,
          y: p.y,
          w: p.w,
          h: p.h,
          fill: { color: C.background2 },
        },
      },
      {
        placeholder: {
          options: {
            name: `PH_配图_${p.idx}`,
            type: "pic",
            x: p.x,
            y: p.y,
            w: p.w,
            h: p.h,
          },
          text: `展品图 ${p.idx}`,
        },
      },
      {
        placeholder: {
          options: {
            name: `PH_图题_${p.idx}`,
            type: "body",
            x: p.x,
            y: 5.48,
            w: p.w,
            h: 0.34,
            fontFace: FONT_MAJOR,
            fontSize: 16,
            bold: true,
            color: C.text1,
            align: "left",
            valign: "top",
            margin: 0,
          },
          text: `展品标题 ${p.idx}`,
        },
      },
      {
        placeholder: {
          options: {
            name: `PH_图注_${p.idx}`,
            type: "body",
            x: p.x,
            y: 5.86,
            w: p.w,
            h: 0.76,
            fontFace: FONT_MINOR,
            fontSize: 13,
            charSpacing: 0.3,
            color: C.accent3,
            align: "left",
            valign: "top",
            lineSpacingMultiple: 1.45,
            margin: 0,
          },
          text: "两行极简工艺或空间描述",
        },
      }
    );
  });
  pres.defineSlideMaster({
    title: ART_LAYOUTS.A03,
    background: { color: C.background1 },
    objects: a03Objs,
    slideNumber: gallerySlideNum,
  });

  // ==========================================================================
  // A04_大留白宣言引文 — >=60% poetic negative space, manifesto left, brush/art right
  // ==========================================================================
  pres.defineSlideMaster({
    title: ART_LAYOUTS.A04,
    background: { color: C.background1 },
    objects: [
      ...galleryFooterObjects(),
      {
        placeholder: {
          options: {
            name: "PH_眉标",
            type: "body",
            x: 0.92,
            y: 0.82,
            w: 5.4,
            h: 0.32,
            fontFace: FONT_MINOR,
            fontSize: 12,
            bold: true,
            charSpacing: 2.2,
            color: C.accent2,
            align: "left",
            valign: "top",
            margin: 0,
          },
          text: "01 / 策展宣言",
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_标题",
            type: "title",
            x: 0.92,
            y: 2.12,
            w: 7.0,
            h: 2.2,
            fontFace: FONT_MAJOR,
            fontSize: 36,
            bold: true,
            color: C.text1,
            align: "left",
            valign: "top",
            lineSpacingMultiple: 1.38,
            margin: 0,
          },
          text: "留白处的品牌美学宣言",
        },
      },
      {
        rect: {
          objectName: "DECO_宣言短标",
          x: 0.92,
          y: 4.56,
          w: 0.56,
          h: 0.05,
          fill: { color: C.accent2 },
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_正文",
            type: "body",
            x: 0.92,
            y: 4.82,
            w: 6.4,
            h: 1.32,
            fontFace: FONT_MINOR,
            fontSize: 15,
            charSpacing: 0.4,
            color: C.accent3,
            align: "left",
            valign: "top",
            lineSpacingMultiple: 1.65,
            margin: 0,
          },
          text: "两句克制的理念诠释，与画布右侧水墨意象保持宽阔呼吸距离。",
        },
      },
    ],
    slideNumber: gallerySlideNum,
  });

  // ==========================================================================
  // A05_非对称图文画册 — Asymmetric 4:8 spread
  // ==========================================================================
  pres.defineSlideMaster({
    title: ART_LAYOUTS.A05,
    background: { color: C.background1 },
    objects: [
      ...galleryFooterObjects(),
      {
        placeholder: {
          options: {
            name: "PH_眉标",
            type: "body",
            x: 0.72,
            y: 0.72,
            w: 4.0,
            h: 0.3,
            fontFace: FONT_MINOR,
            fontSize: 12,
            bold: true,
            charSpacing: 2.0,
            color: C.accent3,
            align: "left",
            valign: "top",
            margin: 0,
          },
          text: "CHAPTER 04",
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_标题",
            type: "title",
            x: 0.72,
            y: 1.24,
            w: 4.1,
            h: 1.5,
            fontFace: FONT_MAJOR,
            fontSize: 32,
            bold: true,
            color: C.text1,
            align: "left",
            valign: "top",
            lineSpacingMultiple: 1.2,
            margin: 0,
          },
          text: "非对称画册主题",
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_正文",
            type: "body",
            x: 0.72,
            y: 3.05,
            w: 4.1,
            h: 3.4,
            fontFace: FONT_MINOR,
            fontSize: 15,
            color: C.text1,
            align: "left",
            valign: "top",
            lineSpacingMultiple: 1.6,
            margin: 0,
          },
          text: "左栏观点与故事叙述",
        },
      },
      {
        rect: {
          objectName: "DECO_右栏画框底",
          x: 5.26,
          y: 0.72,
          w: 7.35,
          h: 4.88,
          fill: { color: C.background2 },
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_配图_主",
            type: "pic",
            x: 5.26,
            y: 0.72,
            w: 7.35,
            h: 4.88,
          },
          text: "点击插入横幅视觉图",
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_图注",
            type: "body",
            x: 5.26,
            y: 5.78,
            w: 7.35,
            h: 0.72,
            fontFace: FONT_MINOR,
            fontSize: 13,
            color: C.accent3,
            align: "left",
            valign: "top",
            lineSpacingMultiple: 1.45,
            margin: 0,
          },
          text: "作品图注与细节阐释",
        },
      },
    ],
    slideNumber: gallerySlideNum,
  });

  // ==========================================================================
  // A06_艺术目录序言 — Editorial preface left + frameless chapter list right
  // ==========================================================================
  const a06Objs = [
    ...galleryFooterObjects(),
    {
      placeholder: {
        options: {
          name: "PH_眉标",
          type: "body",
          x: 0.72,
          y: 0.72,
          w: 4.5,
          h: 0.3,
          fontFace: FONT_MINOR,
          fontSize: 12,
          bold: true,
          charSpacing: 2.0,
          color: C.accent2,
          align: "left",
          valign: "top",
          margin: 0,
        },
        text: "CONTENTS / 序目",
      },
    },
    {
      placeholder: {
        options: {
          name: "PH_标题",
          type: "title",
          x: 0.72,
          y: 1.26,
          w: 4.6,
          h: 1.2,
          fontFace: FONT_MAJOR,
          fontSize: 34,
          bold: true,
          color: C.text1,
          align: "left",
          valign: "top",
          margin: 0,
        },
        text: "策展脉络",
      },
    },
    {
      placeholder: {
        options: {
          name: "PH_导语",
          type: "body",
          x: 0.72,
          y: 2.58,
          w: 4.5,
          h: 2.6,
          fontFace: FONT_MINOR,
          fontSize: 15,
          color: C.accent3,
          align: "left",
          valign: "top",
          lineSpacingMultiple: 1.65,
          margin: 0,
        },
        text: "目录导语与策展脉络简述",
      },
    },
  ];
  for (let i = 0; i < 4; i++) {
    const ry = Number((1.36 + i * 1.28).toFixed(3));
    a06Objs.push(
      {
        line: {
          objectName: `DECO_艺目线_${i + 1}`,
          x: 6.1,
          y: ry,
          w: 6.5,
          h: 0,
          line: { color: C.accent4, width: 0.5 },
        },
      },
      {
        placeholder: {
          options: {
            name: `PH_目录号_${i + 1}`,
            type: "body",
            x: 6.1,
            y: Number((ry + 0.22).toFixed(3)),
            w: 0.9,
            h: 0.52,
            fontFace: FONT_MAJOR,
            fontSize: 22,
            bold: true,
            color: C.text2,
            align: "left",
            valign: "top",
            margin: 0,
          },
          text: `0${i + 1}`,
        },
      },
      {
        placeholder: {
          options: {
            name: `PH_目录名_${i + 1}`,
            type: "body",
            x: 7.15,
            y: Number((ry + 0.22).toFixed(3)),
            w: 5.45,
            h: 0.85,
            fontFace: FONT_MAJOR,
            fontSize: 20,
            color: C.text1,
            align: "left",
            valign: "top",
            lineSpacingMultiple: 1.35,
            margin: 0,
          },
          text: `章节标题 ${i + 1}`,
        },
      }
    );
  }
  pres.defineSlideMaster({
    title: ART_LAYOUTS.A06,
    background: { color: C.background1 },
    objects: a06Objs,
    slideNumber: gallerySlideNum,
  });

  // ==========================================================================
  // A07_色块拼贴作品展 — Engine A Bauhaus / Brutalist bold color-block composition
  // ==========================================================================
  pres.defineSlideMaster({
    title: ART_LAYOUTS.A07,
    background: { color: C.background1 },
    objects: [
      ...galleryFooterObjects(),
      // Hard-offset geometric shadow + primary color block (100% schemeClr vector!)
      {
        rect: {
          objectName: "DECO_拼贴硬阴影",
          x: 0.86,
          y: 1.98,
          w: 6.65,
          h: 4.55,
          fill: { color: C.text1 },
        },
      },
      {
        rect: {
          objectName: "DECO_拼贴主画框",
          x: 0.72,
          y: 1.84,
          w: 6.65,
          h: 4.55,
          fill: { color: C.background2 },
          line: { color: C.text1, width: 2.0 },
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_配图_主",
            type: "pic",
            x: 0.76,
            y: 1.88,
            w: 6.57,
            h: 4.47,
          },
          text: "作品主视觉图",
        },
      },
      {
        rect: {
          objectName: "DECO_构成主块",
          x: 7.95,
          y: 1.84,
          w: 4.65,
          h: 2.15,
          fill: { color: C.text2 },
        },
      },
      {
        rect: {
          objectName: "DECO_构成点睛块",
          x: 7.95,
          y: 4.24,
          w: 1.35,
          h: 2.15,
          fill: { color: C.accent2 },
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_眉标",
            type: "body",
            x: 0.72,
            y: 0.62,
            w: 5.0,
            h: 0.3,
            fontFace: FONT_MINOR,
            fontSize: 12,
            bold: true,
            charSpacing: 2.0,
            color: C.accent2,
            align: "left",
            valign: "top",
            margin: 0,
          },
          text: "WORKS / 构成展板",
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_标题",
            type: "title",
            x: 0.72,
            y: 0.96,
            w: 11.88,
            h: 0.72,
            fontFace: FONT_MAJOR,
            fontSize: 32,
            bold: true,
            color: C.text1,
            align: "left",
            valign: "top",
            margin: 0,
          },
          text: "几何构成拼贴页标题",
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_导语",
            type: "body",
            x: 8.22,
            y: 2.1,
            w: 4.12,
            h: 1.65,
            fontFace: FONT_MAJOR,
            fontSize: 20,
            bold: true,
            color: C.background1,
            align: "left",
            valign: "top",
            lineSpacingMultiple: 1.35,
            margin: 0,
          },
          text: "核心创意主张",
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_正文",
            type: "body",
            x: 9.54,
            y: 4.3,
            w: 3.06,
            h: 2.1,
            fontFace: FONT_MINOR,
            fontSize: 14,
            color: C.text1,
            align: "left",
            valign: "top",
            lineSpacingMultiple: 1.55,
            margin: 0,
          },
          text: "右侧极简作品阐释与关键词",
        },
      },
    ],
    slideNumber: gallerySlideNum,
  });

  // ==========================================================================
  // A08_艺术封底 — Serene dark/mineral closing anchor
  // ==========================================================================
  pres.defineSlideMaster({
    title: ART_LAYOUTS.A08,
    background: { color: C.text2 },
    objects: [
      {
        placeholder: {
          options: {
            name: "PH_眉标",
            type: "body",
            x: 0.86,
            y: 0.82,
            w: 6.0,
            h: 0.32,
            fontFace: FONT_MINOR,
            fontSize: 12,
            bold: true,
            charSpacing: 2.2,
            color: C.background1,
            align: "left",
            valign: "top",
            margin: 0,
          },
          text: "FIN / 致谢",
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_标题",
            type: "title",
            x: 0.86,
            y: 2.9,
            w: 8.2,
            h: 1.5,
            fontFace: FONT_MAJOR,
            fontSize: 50,
            bold: true,
            color: C.background1,
            align: "left",
            valign: "bottom",
            margin: 0,
          },
          text: "感谢聆听",
        },
      },
      {
        rect: {
          objectName: "DECO_封底短标",
          x: 0.86,
          y: 4.62,
          w: 0.56,
          h: 0.06,
          fill: { color: C.accent2 },
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_导语",
            type: "body",
            x: 0.86,
            y: 4.88,
            w: 7.0,
            h: 0.8,
            fontFace: FONT_MAJOR,
            fontSize: 18,
            color: C.background1,
            align: "left",
            valign: "top",
            margin: 0,
          },
          text: "期待与您共赴东方造物之约",
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_正文",
            type: "body",
            x: 0.86,
            y: 6.26,
            w: 8.0,
            h: 0.54,
            fontFace: FONT_MINOR,
            fontSize: 12,
            charSpacing: 0.8,
            color: C.background1,
            align: "left",
            valign: "top",
            margin: 0,
          },
          text: "联系邮箱 · 工作室地址 · 2026",
        },
      },
    ],
  });

  return { pres, C, theme: resolvedTheme, engine };
}

module.exports = {
  pptxgen,
  applyTheme,
  ART_LAYOUTS,
  ART_THEMES,
  FONT_MAJOR,
  FONT_MINOR,
  createArtPresentation,
  addArtBackground,
  addArtImage,
  addSlideNotes,
  ICON_NAMES,
  addIcon,
  listIcons,
};
