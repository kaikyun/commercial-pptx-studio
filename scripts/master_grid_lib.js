/**
 * Parameterized 12-Column Swiss Grid & Slide Master Library for commercial-pptx-studio.
 *
 * Canvas: 13.333 x 7.5 in (16:9 LAYOUT_WIDE)
 * Margins: L/R 0.667 in, Top 0.60 in | 12 Columns: W=0.78 in, Gutter=0.24 in, Step=1.02 in
 * Layouts: L01_封面 through L12_通栏趋势图 (100% schemeClr + major/minor theme font slots)
 *
 * Note: When running a deck build script from a project workspace while requiring this library
 * from ~/.gemini/config/skills/commercial-pptx-studio/scripts/master_grid_lib.js, set
 * NODE_PATH=<workspace>/node_modules (or install pptxgenjs globally) so Node resolves pptxgenjs.
 */

const fs = require("fs");
const os = require("os");
const path = require("path");
const { execFileSync } = require("child_process");
const pptxgen = require("pptxgenjs");

/**
 * [DEPRECATED] Backward-compatible theme injection shim.
 * Theme injection is now unified into scripts/polish_ooxml.py (--theme <theme.json>) in a single ZIP pass.
 */
async function applyTheme(deckPath, theme, outPath = deckPath) {
  console.error("[DEPRECATED] applyTheme() is superseded by `polish_ooxml.py --theme <theme.json>`; delegating to polish_ooxml.py --theme-only.");
  const skillRoot = path.resolve(__dirname, "..");
  const venvPy = path.join(skillRoot, ".venv", "bin", "python");
  const pyBin = fs.existsSync(venvPy) ? venvPy : "python3";
  const polishScript = path.join(__dirname, "polish_ooxml.py");
  const tmpTheme = path.join(os.tmpdir(), `pptx_theme_${process.pid}_${Date.now()}.json`);
  fs.writeFileSync(tmpTheme, JSON.stringify(theme), "utf8");
  try {
    const args = [polishScript, deckPath, "--theme", tmpTheme, "--theme-only"];
    if (outPath && outPath !== deckPath) args.push("--out", outPath);
    execFileSync(pyBin, args, { stdio: "inherit" });
  } finally {
    if (fs.existsSync(tmpTheme)) fs.unlinkSync(tmpTheme);
  }
}
const {
  DIAGRAM_ATOMS,
  addSlideNotes,
  drawOrderFlow,
  drawLinkCausal,
  drawParentTree,
  drawMembershipGrid,
  drawContrastSplit,
  drawOverlapSynergy,
  drawWaterfallBridge,
  drawMatrix2x2,
  drawPyramidModel,
  drawGanttTimeline,
  drawNineBoxGrid,
  drawFunnelStages,
  drawCycleFlywheel,
  drawSwimlaneProcess,
} = require("./diagram_atoms.js");
const { ICON_NAMES, addIcon, listIcons } = require("./icon_registry.js");
const {
  loadStylesRegistry,
  getStyleById,
  resolvePolaritySlots,
} = require("./surface_primitives.js");
const { defineGrammarMasters } = require("./grammar_masters.js");

// ============================================================================
// Swiss 12-Column Grid Math
// ============================================================================
const MARGIN_L = 0.667;
const COL_W = 0.78;
const GUTTER = 0.24;
const STEP = 1.02; // COL_W + GUTTER

function colX(c) {
  return Number((MARGIN_L + (c - 1) * STEP).toFixed(3));
}

function colEnd(c) {
  return Number((MARGIN_L + (c - 1) * STEP + COL_W).toFixed(3));
}

function span(c1, c2) {
  return {
    x: colX(c1),
    w: Number(((c2 - c1 + 1) * STEP - GUTTER).toFixed(3)),
  };
}

// ============================================================================
// All 22 Commercial Theme Presets Loaded Dynamically from registry/styles.json
// (WCAG AA/AAA Calibrated, 12 OOXML Slots, Polarity & Grammar Metadata Included)
// ============================================================================
const PRESET_THEMES = (() => {
  const reg = loadStylesRegistry();
  const out = {};
  for (const st of Object.values(reg.styles)) {
    if (st.deck_mode !== "visual_art") {
      out[st.name] = {
        style_id: st.style_id,
        name: st.name,
        grammar: st.grammar,
        verify_grammar: st.verify_grammar,
        polarity: st.polarity,
        headFontFace: st.headFontFace,
        bodyFontFace: st.bodyFontFace,
        colors: { ...st.colors },
      };
    }
  }
  return out;
})();

const LAYOUTS = {
  L01: "L01_封面",
  L02: "L02_目录",
  L03: "L03_章节过渡",
  L04: "L04_核心KPI看板",
  L05: "L05_单图解读",
  L06: "L06_双图对比",
  L07: "L07_复盘归因矩阵",
  L08: "L08_明年路线图",
  L09: "L09_预算人手表格",
  L10: "L10_封底",
  L11: "L11_要点与引文",
  L12: "L12_通栏趋势图",
  L13: "L13_逻辑图解",
  L14: "L14_居中宣言封面",
  L15: "L15_上下分割封面",
  L16: "L16_横向卡片目录",
  L17: "L17_四等分KPI横排",
  L18: "L18_右文左图解读",
  L19: "L19_三栏并列卡片",
  L20: "L20_图文并排展示",
  L21: "L21_极简金句冲击页",
};

// Theme font slot tokens (polished by polish_ooxml.py to bind Hans/Hant East Asian scripts)
const FONT_MAJOR = "+mj-lt";
const FONT_MINOR = "+mn-lt";

/**
 * Create a 16:9 PptxGenJS presentation pre-loaded with 12 named Swiss-grid slide masters.
 *
 * @param {object} [opts]
 * @param {string} [opts.title="商业汇报模板_v1"]
 * @param {string} [opts.subject=""]
 * @param {string} [opts.author=""]
 * @param {string} [opts.company=""]
 * @param {string} [opts.footerText="年度经营总结 · 2026"]
 * @param {string} [opts.coverBrow="2026 / 年度经营报告"]
 * @param {boolean} [opts.showDisclaimer=false] - Default OFF per commercial template policy
 * @param {string} [opts.disclaimerText="示例数据，请替换"]
 * @param {number} [opts.tocRows=3] - Number of TOC placeholder rows in L02 (3..5)
 * @param {object} [opts.theme=PRESET_THEMES.GalleryColdCobalt]
 * @param {string} [opts.headFontFace] - Override theme.headFontFace
 * @param {string} [opts.bodyFontFace] - Override theme.bodyFontFace
 */
function createGridPresentation(opts = {}) {
  const {
    title = "商业汇报模板_v1",
    subject = "",
    author = "",
    company = "",
    footerText = "年度经营总结 · 2026",
    coverBrow = "2026 / 年度经营报告",
    showDisclaimer = false,
    disclaimerText = "示例数据，请替换",
    tocRows = 3,
    styleId,
    grammar,
    theme,
    coverTone,
    headFontFace,
    bodyFontFace,
  } = opts;

  const resolvedTheme = theme || (styleId ? getStyleById(styleId) : PRESET_THEMES.GalleryColdCobalt);
  const resolvedGrammar = grammar || resolvedTheme.grammar || "swiss_editorial";
  const resolvedCoverTone = coverTone || resolvedTheme.cover_tone;
  const majorFont = headFontFace || resolvedTheme.headFontFace || "Source Han Serif CN";
  const minorFont = bodyFontFace || resolvedTheme.bodyFontFace || "Source Han Sans CN";
  const clampedTocRows = Math.max(2, Math.min(5, Number(tocRows) || 3));

  const pres = new pptxgen();
  pres.layout = "LAYOUT_WIDE"; // 13.333 x 7.5 in
  pres.title = title;
  pres.subject = subject;
  pres.author = author;
  pres.company = company;

  pres.theme = {
    headFontFace: majorFont,
    bodyFontFace: minorFont,
  };

  const C = pres.SchemeColor;
  const pol = resolvePolaritySlots(C, resolvedTheme, resolvedCoverTone);

  // Route non-Swiss commercial surface grammars to dedicated multi-grammar master builder
  if (resolvedGrammar !== "swiss_editorial") {
    defineGrammarMasters(pres, C, {
      LAYOUTS,
      grammar: resolvedGrammar,
      resolvedTheme,
      coverTone: resolvedCoverTone,
      footerText,
      coverBrow,
      showDisclaimer,
      disclaimerText,
      tocRows: clampedTocRows,
    });
    return { pres, C, theme: resolvedTheme, grammar: resolvedGrammar };
  }

  // Common light-page chrome (Header line y=0.90, Footer line y=6.90, Footer text, Optional Disclaimer, Slide Number)
  const lightChromeObjects = () => {
    const objs = [
      {
        placeholder: {
          options: {
            name: "PH_眉标",
            type: "body",
            ...span(1, 8),
            y: 0.6,
            h: 0.3,
            fontFace: FONT_MINOR,
            fontSize: 12,
            bold: true,
            charSpacing: 1.5,
            color: C.text1,
            align: "left",
            valign: "top",
            margin: 0,
          },
          text: "00 / 章节名",
        },
      },
      {
        line: {
          objectName: "DECO_页眉通栏线",
          ...span(1, 12),
          y: 0.9,
          h: 0,
          line: { color: C.text1, width: 0.75 },
        },
      },
      {
        line: {
          objectName: "DECO_页脚线",
          ...span(1, 12),
          y: 6.9,
          h: 0,
          line: { color: C.accent4, width: 0.5 },
        },
      },
      {
        text: {
          text: footerText,
          options: {
            objectName: "DECO_页脚文字",
            ...span(1, 6),
            y: 6.975,
            h: 0.25,
            fontFace: FONT_MINOR,
            fontSize: 12,
            charSpacing: 0.3,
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
            ...span(8, 11),
            y: 6.975,
            h: 0.25,
            fontFace: FONT_MINOR,
            fontSize: 12,
            charSpacing: 0.3,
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

  const darkDisclaimerObj = () =>
    showDisclaimer
      ? [
          {
            text: {
              text: disclaimerText,
              options: {
                objectName: "DECO_示例标注",
                ...span(9, 12),
                y: 6.975,
                h: 0.25,
                fontFace: FONT_MINOR,
                fontSize: 12,
                charSpacing: 0.3,
                color: pol.heroInk,
                align: "right",
                valign: "middle",
                margin: 0,
              },
            },
          },
        ]
      : [];

  const lightSlideNum = {
    x: colX(12),
    y: 6.975,
    w: COL_W,
    h: 0.25,
    fontFace: FONT_MINOR,
    fontSize: 12,
    color: C.text1,
    align: "right",
    valign: "middle",
  };

  // Standard content page title placeholder (L3: 32pt major Bold, y=1.20, h=1.05, cols 1-10)
  const contentTitlePh = (c2 = 10) => ({
    placeholder: {
      options: {
        name: "PH_标题",
        type: "title",
        ...span(1, c2),
        y: 1.2,
        h: 1.05,
        fontFace: FONT_MAJOR,
        fontSize: 32,
        bold: true,
        color: C.text1,
        align: "left",
        valign: "top",
        lineSpacingMultiple: 1.15,
        margin: 0,
      },
      text: "页标题占位符",
    },
  });

  // ==========================================================================
  // L01_封面 — Polarity-invariant Hero anchor, 54pt major title, accent2 short bar
  // ==========================================================================
  pres.defineSlideMaster({
    title: LAYOUTS.L01,
    background: { color: pol.heroBg },
    objects: [
      {
        placeholder: {
          options: {
            name: "PH_眉标",
            type: "body",
            ...span(1, 8),
            y: 0.6,
            h: 0.3,
            fontFace: FONT_MINOR,
            fontSize: 12,
            bold: true,
            charSpacing: 1.5,
            color: pol.heroInk,
            align: "left",
            valign: "top",
            margin: 0,
          },
          text: coverBrow,
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_标题",
            type: "title",
            ...span(1, 8),
            y: 3.3,
            h: 1.8,
            fontFace: FONT_MAJOR,
            fontSize: 54,
            bold: true,
            color: pol.heroInk,
            align: "left",
            valign: "bottom",
            lineSpacingMultiple: 1.05,
            margin: 0,
          },
          text: "封面大标题",
        },
      },
      {
        rect: {
          objectName: "DECO_封面强调短块",
          x: colX(1),
          y: 5.25,
          w: 0.6,
          h: 0.06,
          fill: { color: C.accent2 },
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_导语",
            type: "body",
            ...span(1, 6),
            y: 5.4,
            h: 0.75,
            fontFace: FONT_MAJOR,
            fontSize: 20,
            color: pol.heroInk,
            align: "left",
            valign: "top",
            lineSpacingMultiple: 1.4,
            margin: 0,
          },
          text: "副标题占位符",
        },
      },
      {
        line: {
          objectName: "DECO_封面反白竖线",
          x: colEnd(9),
          y: 0.6,
          w: 0,
          h: 6.0,
          line: { color: pol.heroInk, width: 0.5 },
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_正文",
            type: "body",
            x: colX(10),
            y: 5.7,
            w: span(10, 12).w,
            h: 0.9,
            fontFace: FONT_MINOR,
            fontSize: 12,
            charSpacing: 0.3,
            color: pol.heroInk,
            align: "left",
            valign: "top",
            lineSpacingMultiple: 1.3,
            margin: 0,
          },
          text: "汇报元信息占位符",
        },
      },
      ...darkDisclaimerObj(),
    ],
  });

  // ==========================================================================
  // L02_目录 — Left cols 1-4, Right cols 6-12 (configurable 2..5 rows)
  // ==========================================================================
  const l02Objs = [
    ...lightChromeObjects(),
    contentTitlePh(4),
    {
      placeholder: {
        options: {
          name: "PH_导语",
          type: "body",
          ...span(1, 4),
          y: 2.4,
          h: 1.5,
          fontFace: FONT_MAJOR,
          fontSize: 20,
          color: C.accent3,
          align: "left",
          valign: "top",
          lineSpacingMultiple: 1.4,
          margin: 0,
        },
        text: "目录导语占位符",
      },
    },
  ];
  const tocStep = clampedTocRows <= 3 ? 1.2 : Number((4.05 / clampedTocRows).toFixed(3));
  for (let i = 0; i < clampedTocRows; i++) {
    const ry = Number((2.4 + i * tocStep).toFixed(3));
    const entryH = Number(Math.max(0.55, tocStep - 0.25).toFixed(3));
    l02Objs.push(
      {
        line: {
          objectName: `DECO_目录线_${i + 1}`,
          ...span(6, 12),
          y: ry,
          h: 0,
          line: { color: C.accent4, width: 0.5 },
        },
      },
      {
        placeholder: {
          options: {
            name: `PH_目录序号_${i + 1}`,
            type: "body",
            ...span(6, 6),
            y: Number((ry + 0.14).toFixed(3)),
            h: 0.45,
            fontFace: FONT_MAJOR,
            fontSize: 20,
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
            name: `PH_目录条目_${i + 1}`,
            type: "body",
            ...span(7, 11),
            y: Number((ry + 0.14).toFixed(3)),
            h: entryH,
            fontFace: FONT_MAJOR,
            fontSize: 20,
            color: C.text1,
            align: "left",
            valign: "top",
            lineSpacingMultiple: 1.35,
            margin: 0,
          },
          text: "章节名称",
        },
      },
      {
        placeholder: {
          options: {
            name: `PH_目录页码_${i + 1}`,
            type: "body",
            ...span(12, 12),
            y: Number((ry + 0.14).toFixed(3)),
            h: 0.45,
            fontFace: FONT_MINOR,
            fontSize: 12,
            color: C.accent3,
            align: "right",
            valign: "top",
            margin: 0,
          },
          text: "P03",
        },
      }
    );
  }
  pres.defineSlideMaster({
    title: LAYOUTS.L02,
    background: { color: C.background1 },
    objects: l02Objs,
    slideNumber: lightSlideNum,
  });

  // ==========================================================================
  // L03_章节过渡 — 160pt number cols 1-5, Title cols 7-12
  // ==========================================================================
  pres.defineSlideMaster({
    title: LAYOUTS.L03,
    background: { color: C.background1 },
    objects: [
      ...lightChromeObjects(),
      {
        placeholder: {
          options: {
            name: "PH_KPI数字",
            type: "body",
            ...span(1, 5),
            y: 2.1,
            h: 2.7,
            fontFace: FONT_MAJOR,
            fontSize: 160,
            bold: true,
            charSpacing: -2,
            color: pol.isDark ? C.accent1 : C.text2,
            align: "left",
            valign: "top",
            lineSpacingMultiple: 0.9,
            margin: 0,
          },
          text: "01",
        },
      },
      {
        rect: {
          objectName: "DECO_章节强调短块",
          x: colX(7),
          y: 2.25,
          w: 0.6,
          h: 0.06,
          fill: { color: C.accent2 },
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_标题",
            type: "title",
            ...span(7, 12),
            y: 2.4,
            h: 1.65,
            fontFace: FONT_MAJOR,
            fontSize: 54,
            bold: true,
            color: C.text1,
            align: "left",
            valign: "top",
            lineSpacingMultiple: 1.05,
            margin: 0,
          },
          text: "章节标题",
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_导语",
            type: "body",
            ...span(7, 11),
            y: 4.35,
            h: 1.05,
            fontFace: FONT_MAJOR,
            fontSize: 20,
            color: C.accent3,
            align: "left",
            valign: "top",
            lineSpacingMultiple: 1.4,
            margin: 0,
          },
          text: "一句话章节摘要",
        },
      },
    ],
    slideNumber: lightSlideNum,
  });

  // ==========================================================================
  // L04_核心KPI看板 — Main KPI cols 1-6 (96pt), 3 Sub KPIs cols 8-12 (54pt)
  // ==========================================================================
  const l04Objs = [
    ...lightChromeObjects(),
    contentTitlePh(10),
    {
      placeholder: {
        options: {
          name: "PH_KPI标签",
          type: "body",
          ...span(1, 6),
          y: 2.4,
          h: 0.3,
          fontFace: FONT_MINOR,
          fontSize: 16,
          color: C.accent3,
          align: "left",
          valign: "top",
          margin: 0,
        },
        text: "主指标名称",
      },
    },
    {
      placeholder: {
        options: {
          name: "PH_KPI数字",
          type: "body",
          ...span(1, 6),
          y: 2.7,
          h: 1.65,
          fontFace: FONT_MAJOR,
          fontSize: 96,
          bold: true,
          charSpacing: -2,
          color: C.accent2,
          align: "left",
          valign: "top",
          lineSpacingMultiple: 0.9,
          margin: 0,
        },
        text: "0,000",
      },
    },
    {
      placeholder: {
        options: {
          name: "PH_KPI同比",
          type: "body",
          ...span(1, 6),
          y: 4.5,
          h: 0.45,
          fontFace: FONT_MINOR,
          fontSize: 16,
          bold: true,
          color: C.accent5,
          align: "left",
          valign: "top",
          margin: 0,
        },
        text: "▲+0.0%",
      },
    },
    {
      placeholder: {
        options: {
          name: "PH_导语",
          type: "body",
          ...span(1, 6),
          y: 5.25,
          h: 1.2,
          fontFace: FONT_MAJOR,
          fontSize: 20,
          color: C.text1,
          align: "left",
          valign: "top",
          lineSpacingMultiple: 1.4,
          margin: 0,
        },
        text: "一句话经营总评",
      },
    },
  ];
  const subYs = [2.4, 3.9, 5.4];
  subYs.forEach((sy, idx) => {
    l04Objs.push(
      {
        line: {
          objectName: `DECO_次KPI线_${idx + 1}`,
          ...span(8, 12),
          y: sy,
          h: 0,
          line: { color: C.accent4, width: 0.5 },
        },
      },
      {
        placeholder: {
          options: {
            name: `PH_KPI标签_${idx + 1}`,
            type: "body",
            ...span(8, 10),
            y: Number((sy + 0.1).toFixed(3)),
            h: 0.32,
            fontFace: FONT_MINOR,
            fontSize: 16,
            color: C.accent3,
            align: "left",
            valign: "top",
            margin: 0,
          },
          text: "次级指标",
        },
      },
      {
        placeholder: {
          options: {
            name: `PH_KPI同比_${idx + 1}`,
            type: "body",
            ...span(11, 12),
            y: Number((sy + 0.1).toFixed(3)),
            h: 0.32,
            fontFace: FONT_MINOR,
            fontSize: 16,
            bold: true,
            color: C.accent5,
            align: "right",
            valign: "top",
            margin: 0,
          },
          text: "▲+0.0%",
        },
      },
      {
        placeholder: {
          options: {
            name: `PH_KPI数字_${idx + 1}`,
            type: "body",
            ...span(8, 12),
            y: Number((sy + 0.42).toFixed(3)),
            h: 0.78,
            fontFace: FONT_MAJOR,
            fontSize: 54,
            bold: true,
            color: C.text1,
            align: "left",
            valign: "top",
            lineSpacingMultiple: 1.05,
            margin: 0,
          },
          text: "0.0",
        },
      }
    );
  });
  pres.defineSlideMaster({
    title: LAYOUTS.L04,
    background: { color: C.background1 },
    objects: l04Objs,
    slideNumber: lightSlideNum,
  });

  // ==========================================================================
  // L05_单图解读 — Hero Stat Anchor cols 1-4 | Native Chart cols 6-12
  // ==========================================================================
  pres.defineSlideMaster({
    title: LAYOUTS.L05,
    background: { color: C.background1 },
    objects: [
      ...lightChromeObjects(),
      contentTitlePh(10),
      {
        line: {
          objectName: "DECO_解读顶线",
          ...span(1, 4),
          y: 2.4,
          h: 0,
          line: { color: C.accent4, width: 0.5 },
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_KPI数字",
            type: "body",
            ...span(1, 4),
            y: 2.52,
            h: 0.92,
            fontFace: FONT_MAJOR,
            fontSize: 54,
            bold: true,
            color: C.text2,
            align: "left",
            valign: "top",
            lineSpacingMultiple: 1.0,
            margin: 0,
          },
          text: "100%",
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_KPI标签",
            type: "body",
            ...span(1, 4),
            y: 3.52,
            h: 0.36,
            fontFace: FONT_MINOR,
            fontSize: 16,
            bold: true,
            charSpacing: 0.3,
            color: C.text1,
            align: "left",
            valign: "top",
            margin: 0,
          },
          text: "核心结论指标说明",
        },
      },
      {
        line: {
          objectName: "DECO_解读中线",
          ...span(1, 4),
          y: 4.02,
          h: 0,
          line: { color: C.accent4, width: 0.5 },
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_正文",
            type: "body",
            ...span(1, 4),
            y: 4.18,
            h: 2.42,
            fontFace: FONT_MINOR,
            fontSize: 16,
            charSpacing: 0.3,
            color: C.text1,
            align: "left",
            valign: "top",
            lineSpacingMultiple: 1.5,
            margin: 0,
          },
          text: "核心解读要点",
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_图表",
            type: "chart",
            ...span(6, 12),
            y: 2.4,
            h: 4.2,
            color: C.text1,
          },
          text: "图表占位符",
        },
      },
    ],
    slideNumber: lightSlideNum,
  });

  // ==========================================================================
  // L06_双图对比 — Left cols 1-7, Gutter line x=7.687, Right cols 8-12
  // ==========================================================================
  pres.defineSlideMaster({
    title: LAYOUTS.L06,
    background: { color: C.background1 },
    objects: [
      ...lightChromeObjects(),
      contentTitlePh(10),
      {
        placeholder: {
          options: {
            name: "PH_KPI标签_左",
            type: "body",
            ...span(1, 7),
            y: 2.4,
            h: 0.35,
            fontFace: FONT_MINOR,
            fontSize: 16,
            bold: true,
            color: C.text1,
            align: "left",
            valign: "top",
            margin: 0,
          },
          text: "左图标题",
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_图表_左",
            type: "chart",
            ...span(1, 7),
            y: 2.85,
            h: 3.0,
            color: C.text1,
          },
          text: "左图占位符",
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_正文_左",
            type: "body",
            ...span(1, 7),
            y: 6.0,
            h: 0.6,
            fontFace: FONT_MINOR,
            fontSize: 16,
            charSpacing: 0.3,
            color: C.accent3,
            align: "left",
            valign: "top",
            lineSpacingMultiple: 1.4,
            margin: 0,
          },
          text: "左图一句话解读",
        },
      },
      {
        line: {
          objectName: "DECO_双图竖线",
          x: 7.687,
          y: 2.4,
          w: 0,
          h: 4.2,
          line: { color: C.accent4, width: 0.5 },
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_KPI标签_右",
            type: "body",
            ...span(8, 12),
            y: 2.4,
            h: 0.35,
            fontFace: FONT_MINOR,
            fontSize: 16,
            bold: true,
            color: C.text1,
            align: "left",
            valign: "top",
            margin: 0,
          },
          text: "右图标题",
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_图表_右",
            type: "chart",
            ...span(8, 12),
            y: 2.85,
            h: 3.0,
            color: C.text1,
          },
          text: "右图占位符",
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_正文_右",
            type: "body",
            ...span(8, 12),
            y: 6.0,
            h: 0.6,
            fontFace: FONT_MINOR,
            fontSize: 16,
            charSpacing: 0.3,
            color: C.accent3,
            align: "left",
            valign: "top",
            lineSpacingMultiple: 1.4,
            margin: 0,
          },
          text: "右图一句话解读",
        },
      },
    ],
    slideNumber: lightSlideNum,
  });

  // ==========================================================================
  // L07_复盘归因矩阵 — 6+6 exception, cross 0.75pt dk1, Q1 highlight lt2
  // ==========================================================================
  const l07Objs = [
    ...lightChromeObjects(),
    contentTitlePh(10),
    {
      rect: {
        objectName: "DECO_重点象限底色",
        ...span(1, 6),
        y: 2.4,
        h: 1.95,
        fill: { color: C.background2 },
      },
    },
    {
      rect: {
        objectName: "DECO_重点象限短块",
        x: colX(1),
        y: 2.4,
        w: 0.6,
        h: 0.06,
        fill: { color: C.accent2 },
      },
    },
    {
      line: {
        objectName: "DECO_矩阵竖线",
        x: 6.667,
        y: 2.4,
        w: 0,
        h: 4.2,
        line: { color: C.text1, width: 0.75 },
      },
    },
    {
      line: {
        objectName: "DECO_矩阵横线",
        ...span(1, 12),
        y: 4.5,
        h: 0,
        line: { color: C.text1, width: 0.75 },
      },
    },
  ];
  const quads = [
    { id: "Q1", cols: [1, 6], yTitle: 2.58, yBody: 3.0, hBody: 1.28 },
    { id: "Q2", cols: [7, 12], yTitle: 2.58, yBody: 3.0, hBody: 1.28 },
    { id: "Q3", cols: [1, 6], yTitle: 4.68, yBody: 5.1, hBody: 1.45 },
    { id: "Q4", cols: [7, 12], yTitle: 4.68, yBody: 5.1, hBody: 1.45 },
  ];
  quads.forEach((q) => {
    l07Objs.push(
      {
        placeholder: {
          options: {
            name: `PH_KPI标签_${q.id}`,
            type: "body",
            ...span(q.cols[0], q.cols[1]),
            y: q.yTitle,
            h: 0.35,
            fontFace: FONT_MINOR,
            fontSize: 16,
            bold: true,
            color: C.text1,
            align: "left",
            valign: "top",
            margin: 0,
          },
          text: "象限标题",
        },
      },
      {
        placeholder: {
          options: {
            name: `PH_正文_${q.id}`,
            type: "body",
            ...span(q.cols[0], q.cols[1]),
            y: q.yBody,
            h: q.hBody,
            fontFace: FONT_MINOR,
            fontSize: 16,
            charSpacing: 0.3,
            color: C.text1,
            align: "left",
            valign: "top",
            lineSpacingMultiple: 1.4,
            margin: 0,
          },
          text: "象限要点",
        },
      }
    );
  });
  pres.defineSlideMaster({
    title: LAYOUTS.L07,
    background: { color: C.background1 },
    objects: l07Objs,
    slideNumber: lightSlideNum,
  });

  // ==========================================================================
  // L08_明年路线图 — 4 Phases × 3 cols each, Axis y=3.75 (0.75pt dk1)
  // ==========================================================================
  const l08Objs = [
    ...lightChromeObjects(),
    contentTitlePh(10),
    {
      line: {
        objectName: "DECO_时间轴",
        ...span(1, 12),
        y: 3.75,
        h: 0,
        line: { color: C.text1, width: 0.75 },
      },
    },
  ];
  const qCols = [
    [1, 3],
    [4, 6],
    [7, 9],
    [10, 12],
  ];
  qCols.forEach(([c1, c2], idx) => {
    const isKey = idx === 3;
    l08Objs.push(
      {
        placeholder: {
          options: {
            name: `PH_KPI标签_Q${idx + 1}`,
            type: "body",
            ...span(c1, c2),
            y: 2.4,
            h: 0.28,
            fontFace: FONT_MINOR,
            fontSize: 12,
            bold: true,
            charSpacing: 1.5,
            color: C.accent3,
            align: "left",
            valign: "top",
            margin: 0,
          },
          text: `Q${idx + 1}`,
        },
      },
      {
        placeholder: {
          options: {
            name: `PH_导语_Q${idx + 1}`,
            type: "body",
            ...span(c1, c2),
            y: 2.68,
            h: 0.88,
            fontFace: FONT_MAJOR,
            fontSize: 20,
            color: C.text1,
            align: "left",
            valign: "top",
            lineSpacingMultiple: 1.25,
            margin: 0,
          },
          text: "里程碑标题",
        },
      },
      // Node circle diameter 0.15in (rect converted to ellipse in polish_ooxml.py)
      {
        rect: {
          objectName: `DECO_节点_Q${idx + 1}`,
          x: colX(c1),
          y: 3.675,
          w: 0.15,
          h: 0.15,
          fill: { color: isKey ? C.accent2 : C.text2 },
        },
      },
      {
        placeholder: {
          options: {
            name: `PH_正文_Q${idx + 1}`,
            type: "body",
            ...span(c1, c2),
            y: 4.05,
            h: 2.55,
            fontFace: FONT_MINOR,
            fontSize: 16,
            charSpacing: 0.3,
            color: C.text1,
            align: "left",
            valign: "top",
            lineSpacingMultiple: 1.5,
            margin: 0,
          },
          text: "阶段核心动作",
        },
      }
    );
  });
  pres.defineSlideMaster({
    title: LAYOUTS.L08,
    background: { color: C.background1 },
    objects: l08Objs,
    slideNumber: lightSlideNum,
  });

  // ==========================================================================
  // L09_预算人手表格 — Hero Stat Anchor cols 1-4 | Native Table cols 5-12
  // ==========================================================================
  pres.defineSlideMaster({
    title: LAYOUTS.L09,
    background: { color: C.background1 },
    objects: [
      ...lightChromeObjects(),
      contentTitlePh(10),
      {
        line: {
          objectName: "DECO_预算顶线",
          ...span(1, 4),
          y: 2.4,
          h: 0,
          line: { color: C.accent4, width: 0.5 },
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_KPI数字",
            type: "body",
            ...span(1, 4),
            y: 2.52,
            h: 0.92,
            fontFace: FONT_MAJOR,
            fontSize: 54,
            bold: true,
            color: C.text2,
            align: "left",
            valign: "top",
            lineSpacingMultiple: 1.0,
            margin: 0,
          },
          text: "0.0",
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_KPI标签",
            type: "body",
            ...span(1, 4),
            y: 3.52,
            h: 0.36,
            fontFace: FONT_MINOR,
            fontSize: 16,
            bold: true,
            charSpacing: 0.3,
            color: C.text1,
            align: "left",
            valign: "top",
            margin: 0,
          },
          text: "测算核心结论",
        },
      },
      {
        line: {
          objectName: "DECO_预算中线",
          ...span(1, 4),
          y: 4.02,
          h: 0,
          line: { color: C.accent4, width: 0.5 },
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_正文",
            type: "body",
            ...span(1, 4),
            y: 4.18,
            h: 2.42,
            fontFace: FONT_MINOR,
            fontSize: 16,
            charSpacing: 0.3,
            color: C.text1,
            align: "left",
            valign: "top",
            lineSpacingMultiple: 1.5,
            margin: 0,
          },
          text: "测算要点",
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_表格",
            type: "tbl",
            ...span(5, 12),
            y: 2.4,
            h: 4.2,
            color: C.text1,
          },
          text: "表格占位符",
        },
      },
    ],
    slideNumber: lightSlideNum,
  });

  // ==========================================================================
  // L10_封底 — Polarity-invariant closing anchor
  // ==========================================================================
  pres.defineSlideMaster({
    title: LAYOUTS.L10,
    background: { color: pol.heroBg },
    objects: [
      {
        placeholder: {
          options: {
            name: "PH_眉标",
            type: "body",
            ...span(1, 8),
            y: 0.6,
            h: 0.3,
            fontFace: FONT_MINOR,
            fontSize: 12,
            bold: true,
            charSpacing: 1.5,
            color: pol.heroInk,
            align: "left",
            valign: "top",
            margin: 0,
          },
          text: coverBrow,
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_标题",
            type: "title",
            ...span(1, 7),
            y: 3.3,
            h: 1.8,
            fontFace: FONT_MAJOR,
            fontSize: 54,
            bold: true,
            color: pol.heroInk,
            align: "left",
            valign: "bottom",
            lineSpacingMultiple: 1.05,
            margin: 0,
          },
          text: "感谢聆听",
        },
      },
      {
        rect: {
          objectName: "DECO_封底强调短块",
          x: colX(1),
          y: 5.25,
          w: 0.6,
          h: 0.06,
          fill: { color: C.accent2 },
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_导语",
            type: "body",
            ...span(1, 6),
            y: 5.4,
            h: 0.75,
            fontFace: FONT_MAJOR,
            fontSize: 20,
            color: pol.heroInk,
            align: "left",
            valign: "top",
            lineSpacingMultiple: 1.4,
            margin: 0,
          },
          text: "封底引导语",
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_正文",
            type: "body",
            ...span(10, 12),
            y: 5.7,
            h: 0.9,
            fontFace: FONT_MINOR,
            fontSize: 12,
            charSpacing: 0.3,
            color: pol.heroInk,
            align: "left",
            valign: "top",
            lineSpacingMultiple: 1.3,
            margin: 0,
          },
          text: "联系信息占位",
        },
      },
      {
        line: {
          objectName: "DECO_封底反白线",
          ...span(1, 12),
          y: 6.9,
          h: 0,
          line: { color: pol.heroInk, width: 0.5 },
        },
      },
      ...darkDisclaimerObj(),
    ],
  });

  // ==========================================================================
  // L11_要点与引文 — Left cols 1-4 (54pt stat), Right cols 6-12 (5 rows)
  // ==========================================================================
  const l11Objs = [
    ...lightChromeObjects(),
    contentTitlePh(10),
    {
      placeholder: {
        options: {
          name: "PH_KPI数字",
          type: "body",
          ...span(1, 4),
          y: 2.4,
          h: 1.05,
          fontFace: FONT_MAJOR,
          fontSize: 54,
          bold: true,
          color: C.accent2,
          align: "left",
          valign: "top",
          lineSpacingMultiple: 1.05,
          margin: 0,
        },
        text: "0.0",
      },
    },
    {
      placeholder: {
        options: {
          name: "PH_KPI标签",
          type: "body",
          ...span(1, 4),
          y: 3.6,
          h: 1.5,
          fontFace: FONT_MINOR,
          fontSize: 16,
          charSpacing: 0.3,
          color: C.accent3,
          align: "left",
          valign: "top",
          lineSpacingMultiple: 1.5,
          margin: 0,
        },
        text: "指标说明",
      },
    },
  ];
  for (let i = 0; i < 5; i++) {
    const ry = Number((2.4 + i * 0.84).toFixed(3));
    l11Objs.push(
      {
        line: {
          objectName: `DECO_要点线_${i + 1}`,
          ...span(6, 12),
          y: ry,
          h: 0,
          line: { color: C.accent4, width: 0.5 },
        },
      },
      {
        placeholder: {
          options: {
            name: `PH_要点指标_${i + 1}`,
            type: "body",
            ...span(6, 7),
            y: Number((ry + 0.14).toFixed(3)),
            h: 0.56,
            fontFace: FONT_MAJOR,
            fontSize: 20,
            bold: true,
            color: C.text2,
            align: "left",
            valign: "top",
            margin: 0,
          },
          text: "指标值",
        },
      },
      {
        placeholder: {
          options: {
            name: `PH_要点正文_${i + 1}`,
            type: "body",
            ...span(8, 12),
            y: Number((ry + 0.16).toFixed(3)),
            h: 0.62,
            fontFace: FONT_MINOR,
            fontSize: 16,
            charSpacing: 0.3,
            color: C.text1,
            align: "left",
            valign: "top",
            lineSpacingMultiple: 1.4,
            margin: 0,
          },
          text: "要点正文",
        },
      }
    );
  }
  pres.defineSlideMaster({
    title: LAYOUTS.L11,
    background: { color: C.background1 },
    objects: l11Objs,
    slideNumber: lightSlideNum,
  });

  // ==========================================================================
  // L12_通栏趋势图 — Panoramic 12-Col Chart + 3 Bottom Insight Strips
  // ==========================================================================
  const l12Objs = [
    ...lightChromeObjects(),
    contentTitlePh(10),
    {
      placeholder: {
        options: {
          name: "PH_图表",
          type: "chart",
          ...span(1, 12),
          y: 2.28,
          h: 3.12,
          color: C.text1,
        },
        text: "通栏图表占位符",
      },
    },
    {
      line: {
        objectName: "DECO_趋势底线",
        ...span(1, 12),
        y: 5.55,
        h: 0,
        line: { color: C.accent4, width: 0.5 },
      },
    },
  ];
  const stripCols = [
    [1, 4],
    [5, 8],
    [9, 12],
  ];
  stripCols.forEach(([c1, c2], idx) => {
    l12Objs.push(
      {
        placeholder: {
          options: {
            name: `PH_要点标签_${idx + 1}`,
            type: "body",
            ...span(c1, c2),
            y: 5.7,
            h: 0.26,
            fontFace: FONT_MINOR,
            fontSize: 12,
            bold: true,
            charSpacing: 1.5,
            color: C.accent3,
            align: "left",
            valign: "top",
            margin: 0,
          },
          text: "洞察维度",
        },
      },
      {
        placeholder: {
          options: {
            name: `PH_正文_${idx + 1}`,
            type: "body",
            ...span(c1, c2),
            y: 6.0,
            h: 0.58,
            fontFace: FONT_MINOR,
            fontSize: 16,
            charSpacing: 0.3,
            color: C.text1,
            align: "left",
            valign: "top",
            lineSpacingMultiple: 1.4,
            margin: 0,
          },
          text: "趋势洞察说明",
        },
      }
    );
  });
  pres.defineSlideMaster({
    title: LAYOUTS.L12,
    background: { color: C.background1 },
    objects: l12Objs,
    slideNumber: lightSlideNum,
  });

  // --------------------------------------------------------------------------
  // L13_逻辑图解 (12-column open canvas for 6 native relationship atoms + takeaway strip)
  // --------------------------------------------------------------------------
  pres.defineSlideMaster({
    title: LAYOUTS.L13,
    background: { color: C.background1 },
    objects: [
      ...lightChromeObjects(),
      {
        placeholder: {
          options: {
            name: "PH_标题",
            type: "title",
            ...span(1, 12),
            y: 1.05,
            h: 1.02,
            fontFace: FONT_MAJOR,
            fontSize: 28,
            bold: true,
            color: C.text1,
            align: "left",
            valign: "top",
            lineSpacingMultiple: 1.15,
            margin: 0,
          },
          text: "此处填写核心结论式主标题",
        },
      },
      {
        line: {
          objectName: "DECO_图解底线",
          ...span(1, 12),
          y: 5.82,
          h: 0,
          line: { color: C.accent4, width: 0.5 },
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_导语",
            type: "body",
            ...span(1, 12),
            y: 5.96,
            h: 0.56,
            fontFace: FONT_MINOR,
            fontSize: 15,
            charSpacing: 0.3,
            color: C.accent3,
            align: "left",
            valign: "middle",
            lineSpacingMultiple: 1.35,
            margin: 0,
          },
          text: "此处填写图解核心结论或下一步行动收口",
        },
      },
    ],
    slideNumber: lightSlideNum,
  });

  // ==========================================================================
  // L14_居中宣言封面 — Centered Minimalist Manifesto Cover
  // ==========================================================================
  pres.defineSlideMaster({
    title: LAYOUTS.L14,
    background: { color: pol.heroBg },
    objects: [
      {
        placeholder: {
          options: {
            name: "PH_眉标",
            type: "body",
            ...span(3, 10),
            y: 1.05,
            h: 0.34,
            fontFace: FONT_MINOR,
            fontSize: 12,
            bold: true,
            charSpacing: 2.2,
            color: pol.heroMuted,
            align: "center",
            valign: "top",
            margin: 0,
          },
          text: coverBrow,
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_标题",
            type: "title",
            ...span(2, 11),
            y: 2.05,
            h: 2.15,
            fontFace: FONT_MAJOR,
            fontSize: 52,
            bold: true,
            color: pol.heroInk,
            align: "center",
            valign: "middle",
            lineSpacingMultiple: 1.12,
            margin: 0,
          },
          text: "居中宣言封面主标题",
        },
      },
      {
        rect: {
          objectName: "DECO_封面短块",
          x: colX(6),
          y: 4.45,
          w: 0.6,
          h: 0.06,
          fill: { color: C.accent2 },
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_导语",
            type: "body",
            ...span(3, 10),
            y: 4.72,
            h: 0.78,
            fontFace: FONT_MINOR,
            fontSize: 18,
            color: pol.heroInk,
            align: "center",
            valign: "top",
            lineSpacingMultiple: 1.4,
            margin: 0,
          },
          text: "副标题与核心主旨宣言",
        },
      },
      {
        line: {
          objectName: "DECO_封面底线",
          ...span(4, 9),
          y: 5.75,
          h: 0,
          line: { color: pol.heroDivider, width: 0.5 },
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_正文",
            type: "body",
            ...span(3, 10),
            y: 5.92,
            h: 0.55,
            fontFace: FONT_MINOR,
            fontSize: 12,
            charSpacing: 0.6,
            color: pol.heroMuted,
            align: "center",
            valign: "top",
            margin: 0,
          },
          text: "汇报团队 · 2026",
        },
      },
      ...darkDisclaimerObj(),
    ],
  });

  // ==========================================================================
  // L15_上下分割封面 — Top Hero Band + Bottom Light Meta Strip
  // ==========================================================================
  pres.defineSlideMaster({
    title: LAYOUTS.L15,
    background: { color: C.background1 },
    objects: [
      {
        rect: {
          objectName: "DECO_底色_封面顶带",
          ...span(1, 12),
          y: 0.6,
          h: 3.85,
          fill: { color: pol.heroBg },
        },
      },
      {
        rect: {
          objectName: "DECO_封面短块",
          x: colX(1),
          y: 4.45,
          w: 0.9,
          h: 0.06,
          fill: { color: C.accent2 },
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_眉标",
            type: "body",
            ...span(1, 8),
            y: 0.92,
            h: 0.32,
            fontFace: FONT_MINOR,
            fontSize: 12,
            bold: true,
            charSpacing: 1.8,
            color: pol.heroMuted,
            align: "left",
            valign: "top",
            margin: [0, 24, 0, 28],
          },
          text: coverBrow,
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_标题",
            type: "title",
            ...span(1, 11),
            y: 1.55,
            h: 2.55,
            fontFace: FONT_MAJOR,
            fontSize: 48,
            bold: true,
            color: pol.heroInk,
            align: "left",
            valign: "bottom",
            lineSpacingMultiple: 1.08,
            margin: [0, 24, 0, 28],
          },
          text: "上下分割封面大标题",
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_导语",
            type: "body",
            ...span(1, 7),
            y: 4.78,
            h: 1.45,
            fontFace: FONT_MAJOR,
            fontSize: 20,
            color: C.text1,
            align: "left",
            valign: "top",
            lineSpacingMultiple: 1.4,
            margin: 0,
          },
          text: "副标题与汇报核心主张",
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_正文",
            type: "body",
            ...span(9, 12),
            y: 4.78,
            h: 1.45,
            fontFace: FONT_MINOR,
            fontSize: 13,
            color: C.accent3,
            align: "right",
            valign: "bottom",
            lineSpacingMultiple: 1.45,
            margin: 0,
          },
          text: "汇报人 · 日期 · 2026",
        },
      },
    ],
  });

  // ==========================================================================
  // L16_横向卡片目录 — Horizontal 3/4-Column Editorial TOC Cards
  // ==========================================================================
  const l16Count = clampedTocRows === 4 ? 4 : 3;
  const l16ColPairs = l16Count === 4 ? [[1, 3], [4, 6], [7, 9], [10, 12]] : [[1, 4], [5, 8], [9, 12]];
  const l16Objs = [
    ...lightChromeObjects(),
    contentTitlePh(10),
    {
      placeholder: {
        options: {
          name: "PH_导语",
          type: "body",
          ...span(1, 10),
          y: 2.28,
          h: 0.44,
          fontFace: FONT_MINOR,
          fontSize: 16,
          color: C.accent3,
          align: "left",
          valign: "top",
          margin: 0,
        },
        text: "汇报结构与核心议题一览",
      },
    },
  ];
  l16ColPairs.forEach(([c1, c2], idx) => {
    const n = idx + 1;
    l16Objs.push(
      {
        rect: {
          objectName: `DECO_底色_横目_${n}`,
          ...span(c1, c2),
          y: 2.95,
          h: 3.55,
          fill: { color: C.background2 },
        },
      },
      {
        rect: {
          objectName: `DECO_短块_横目_${n}`,
          x: colX(c1),
          y: 2.95,
          w: 0.6,
          h: 0.06,
          fill: { color: idx === 0 ? C.accent2 : C.text2 },
        },
      },
      {
        placeholder: {
          options: {
            name: `PH_目录序号_${n}`,
            type: "body",
            ...span(c1, c2),
            y: 3.22,
            h: 0.82,
            fontFace: FONT_MAJOR,
            fontSize: 44,
            bold: true,
            color: idx === 0 ? C.accent2 : C.text2,
            align: "left",
            valign: "top",
            margin: [0, 0, 0, 10],
          },
          text: `0${n}`,
        },
      },
      {
        placeholder: {
          options: {
            name: `PH_目录条目_${n}`,
            type: "body",
            ...span(c1, c2),
            y: 4.18,
            h: 1.5,
            fontFace: FONT_MAJOR,
            fontSize: 20,
            bold: true,
            color: C.text1,
            align: "left",
            valign: "top",
            lineSpacingMultiple: 1.35,
            margin: [0, 10, 0, 10],
          },
          text: `第 ${n} 章核心议题`,
        },
      },
      {
        placeholder: {
          options: {
            name: `PH_目录页码_${n}`,
            type: "body",
            ...span(c1, c2),
            y: 5.95,
            h: 0.36,
            fontFace: FONT_MINOR,
            fontSize: 13,
            bold: true,
            color: C.accent3,
            align: "left",
            valign: "middle",
            margin: [0, 0, 0, 10],
          },
          text: `P0${n + 2}`,
        },
      }
    );
  });
  pres.defineSlideMaster({
    title: LAYOUTS.L16,
    background: { color: C.background1 },
    objects: l16Objs,
    slideNumber: lightSlideNum,
  });

  // ==========================================================================
  // L17_四等分KPI横排 — 4 Equal KPI Columns + Bottom Summary Strip
  // ==========================================================================
  const l17Objs = [
    ...lightChromeObjects(),
    contentTitlePh(10),
    {
      rect: {
        objectName: "DECO_底色_KPI总评",
        ...span(1, 12),
        y: 5.38,
        h: 1.12,
        fill: { color: C.background2 },
      },
    },
    {
      placeholder: {
        options: {
          name: "PH_导语",
          type: "body",
          ...span(1, 12),
          y: 5.56,
          h: 0.78,
          fontFace: FONT_MINOR,
          fontSize: 16,
          bold: true,
          color: C.text1,
          align: "left",
          valign: "middle",
          margin: [0, 12, 0, 12],
        },
        text: "核心指标总评与阶段性结论",
      },
    },
  ];
  [[1, 3], [4, 6], [7, 9], [10, 12]].forEach(([c1, c2], idx) => {
    const n = idx + 1;
    l17Objs.push(
      {
        line: {
          objectName: `DECO_横KPI线_${n}`,
          ...span(c1, c2),
          y: 2.4,
          h: 0,
          line: { color: idx === 0 ? C.accent2 : C.text1, width: 0.75 },
        },
      },
      {
        placeholder: {
          options: {
            name: `PH_KPI标签_${n}`,
            type: "body",
            ...span(c1, c2),
            y: 2.58,
            h: 0.4,
            fontFace: FONT_MINOR,
            fontSize: 14,
            bold: true,
            color: C.accent3,
            align: "left",
            valign: "top",
            margin: 0,
          },
          text: `核心指标 ${n}`,
        },
      },
      {
        placeholder: {
          options: {
            name: `PH_KPI数字_${n}`,
            type: "body",
            ...span(c1, c2),
            y: 3.12,
            h: 1.15,
            fontFace: FONT_MAJOR,
            fontSize: 44,
            bold: true,
            color: idx === 0 ? C.accent2 : C.text1,
            align: "left",
            valign: "middle",
            margin: 0,
          },
          text: "100%",
        },
      },
      {
        placeholder: {
          options: {
            name: `PH_KPI同比_${n}`,
            type: "body",
            ...span(c1, c2),
            y: 4.42,
            h: 0.42,
            fontFace: FONT_MINOR,
            fontSize: 14,
            bold: true,
            color: C.accent5,
            align: "left",
            valign: "top",
            margin: 0,
          },
          text: "▲+12.4%",
        },
      }
    );
  });
  pres.defineSlideMaster({
    title: LAYOUTS.L17,
    background: { color: C.background1 },
    objects: l17Objs,
    slideNumber: lightSlideNum,
  });

  // ==========================================================================
  // L18_右文左图解读 — Mirror of L05: Left Chart cols 1-7 | Right Insights cols 9-12
  // ==========================================================================
  pres.defineSlideMaster({
    title: LAYOUTS.L18,
    background: { color: C.background1 },
    objects: [
      ...lightChromeObjects(),
      contentTitlePh(10),
      {
        line: {
          objectName: "DECO_右解顶线",
          ...span(9, 12),
          y: 2.4,
          h: 0,
          line: { color: C.accent4, width: 0.5 },
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_KPI数字",
            type: "body",
            ...span(9, 12),
            y: 2.52,
            h: 0.92,
            fontFace: FONT_MAJOR,
            fontSize: 54,
            bold: true,
            color: C.text2,
            align: "left",
            valign: "top",
            lineSpacingMultiple: 1.0,
            margin: 0,
          },
          text: "100%",
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_KPI标签",
            type: "body",
            ...span(9, 12),
            y: 3.52,
            h: 0.36,
            fontFace: FONT_MINOR,
            fontSize: 16,
            bold: true,
            charSpacing: 0.3,
            color: C.text1,
            align: "left",
            valign: "top",
            margin: 0,
          },
          text: "核心指标说明",
        },
      },
      {
        line: {
          objectName: "DECO_右解中线",
          ...span(9, 12),
          y: 4.02,
          h: 0,
          line: { color: C.accent4, width: 0.5 },
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_正文",
            type: "body",
            ...span(9, 12),
            y: 4.18,
            h: 2.42,
            fontFace: FONT_MINOR,
            fontSize: 16,
            charSpacing: 0.3,
            color: C.text1,
            align: "left",
            valign: "top",
            lineSpacingMultiple: 1.5,
            margin: 0,
          },
          text: "核心解读要点",
        },
      },
    ],
    slideNumber: lightSlideNum,
  });

  // ==========================================================================
  // L19_三栏并列卡片 — 3 Equal Structured Columns (Pillars / Comparisons / Plans)
  // ==========================================================================
  const l19Objs = [...lightChromeObjects(), contentTitlePh(10)];
  [[1, 4], [5, 8], [9, 12]].forEach(([c1, c2], idx) => {
    const n = idx + 1;
    l19Objs.push(
      {
        rect: {
          objectName: `DECO_底色_三栏_${n}`,
          ...span(c1, c2),
          y: 2.4,
          h: 4.15,
          fill: { color: C.background2 },
        },
      },
      {
        rect: {
          objectName: `DECO_短块_三栏_${n}`,
          x: colX(c1),
          y: 2.4,
          w: 0.6,
          h: 0.06,
          fill: { color: idx === 0 ? C.accent2 : C.text2 },
        },
      },
      {
        placeholder: {
          options: {
            name: `PH_栏标_${n}`,
            type: "body",
            ...span(c1, c2),
            y: 2.64,
            h: 0.32,
            fontFace: FONT_MINOR,
            fontSize: 12,
            bold: true,
            charSpacing: 1.5,
            color: C.accent1,
            align: "left",
            valign: "top",
            margin: [0, 10, 0, 10],
          },
          text: `维度 0${n}`,
        },
      },
      {
        placeholder: {
          options: {
            name: `PH_栏题_${n}`,
            type: "body",
            ...span(c1, c2),
            y: 3.04,
            h: 0.72,
            fontFace: FONT_MAJOR,
            fontSize: 22,
            bold: true,
            color: C.text1,
            align: "left",
            valign: "top",
            lineSpacingMultiple: 1.2,
            margin: [0, 10, 0, 10],
          },
          text: `核心支柱 ${n}`,
        },
      },
      {
        placeholder: {
          options: {
            name: `PH_正文_${n}`,
            type: "body",
            ...span(c1, c2),
            y: 3.92,
            h: 2.42,
            fontFace: FONT_MINOR,
            fontSize: 15,
            color: C.text1,
            align: "left",
            valign: "top",
            lineSpacingMultiple: 1.48,
            margin: [0, 10, 0, 10],
          },
          text: "该维度的关键举措与量化支撑",
        },
      }
    );
  });
  pres.defineSlideMaster({
    title: LAYOUTS.L19,
    background: { color: C.background1 },
    objects: l19Objs,
    slideNumber: lightSlideNum,
  });

  // ==========================================================================
  // L20_图文并排展示 — Left Replaceable Pic Frame cols 1-6 | Right Copy cols 8-12
  // ==========================================================================
  pres.defineSlideMaster({
    title: LAYOUTS.L20,
    background: { color: C.background1 },
    objects: [
      ...lightChromeObjects(),
      contentTitlePh(10),
      {
        rect: {
          objectName: "DECO_框底_配图",
          ...span(1, 6),
          y: 2.4,
          h: 4.15,
          fill: { color: C.background2 },
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_配图_主",
            type: "pic",
            ...span(1, 6),
            y: 2.4,
            h: 4.15,
          },
          text: "点击替换为产品/场景/人物图片",
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_KPI数字",
            type: "body",
            ...span(8, 12),
            y: 2.42,
            h: 0.88,
            fontFace: FONT_MAJOR,
            fontSize: 44,
            bold: true,
            color: C.accent2,
            align: "left",
            valign: "top",
            margin: 0,
          },
          text: "01 / 亮点",
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_KPI标签",
            type: "body",
            ...span(8, 12),
            y: 3.38,
            h: 0.38,
            fontFace: FONT_MINOR,
            fontSize: 16,
            bold: true,
            color: C.text1,
            align: "left",
            valign: "top",
            margin: 0,
          },
          text: "核心亮点副标题",
        },
      },
      {
        line: {
          objectName: "DECO_图文细线",
          ...span(8, 12),
          y: 3.92,
          h: 0,
          line: { color: C.accent4, width: 0.5 },
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_正文",
            type: "body",
            ...span(8, 12),
            y: 4.12,
            h: 2.4,
            fontFace: FONT_MINOR,
            fontSize: 15,
            color: C.text1,
            align: "left",
            valign: "top",
            lineSpacingMultiple: 1.5,
            margin: 0,
          },
          text: "围绕左侧视觉画面的核心价值阐释",
        },
      },
    ],
    slideNumber: lightSlideNum,
  });

  // ==========================================================================
  // L21_极简金句冲击页 — High-Impact Statement / Turning Point Slide
  // ==========================================================================
  pres.defineSlideMaster({
    title: LAYOUTS.L21,
    background: { color: pol.heroBg },
    objects: [
      {
        placeholder: {
          options: {
            name: "PH_眉标",
            type: "body",
            ...span(2, 11),
            y: 1.05,
            h: 0.34,
            fontFace: FONT_MINOR,
            fontSize: 12,
            bold: true,
            charSpacing: 2.2,
            color: pol.heroMuted,
            align: "center",
            valign: "top",
            margin: 0,
          },
          text: "KEY STATEMENT",
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_标题",
            type: "title",
            ...span(2, 11),
            y: 2.05,
            h: 2.55,
            fontFace: FONT_MAJOR,
            fontSize: 42,
            bold: true,
            color: pol.heroInk,
            align: "center",
            valign: "middle",
            lineSpacingMultiple: 1.25,
            margin: 0,
          },
          text: "一句足以扭转决策的核心判断",
        },
      },
      {
        rect: {
          objectName: "DECO_金句短块",
          x: colX(6),
          y: 4.82,
          w: 0.6,
          h: 0.06,
          fill: { color: C.accent2 },
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_导语",
            type: "body",
            ...span(3, 10),
            y: 5.12,
            h: 0.95,
            fontFace: FONT_MINOR,
            fontSize: 18,
            color: pol.heroMuted,
            align: "center",
            valign: "top",
            lineSpacingMultiple: 1.45,
            margin: 0,
          },
          text: "支撑该判断的关键数据锚点或来源注释",
        },
      },
    ],
  });

  return { pres, C, theme: resolvedTheme, grammar: resolvedGrammar };
}

module.exports = {
  pptxgen,
  MARGIN_L,
  COL_W,
  GUTTER,
  STEP,
  colX,
  colEnd,
  span,
  LAYOUTS,
  PRESET_THEMES,
  getStyleById,
  FONT_MAJOR,
  FONT_MINOR,
  createGridPresentation,
  applyTheme,
  DIAGRAM_ATOMS,
  addSlideNotes,
  drawOrderFlow,
  drawLinkCausal,
  drawParentTree,
  drawMembershipGrid,
  drawContrastSplit,
  drawOverlapSynergy,
  drawWaterfallBridge,
  drawMatrix2x2,
  drawPyramidModel,
  drawGanttTimeline,
  drawNineBoxGrid,
  drawFunnelStages,
  drawCycleFlywheel,
  drawSwimlaneProcess,
  ICON_NAMES,
  addIcon,
  listIcons,
};
