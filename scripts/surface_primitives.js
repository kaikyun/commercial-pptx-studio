/**
 * Shared Polarity-Invariant Surface Grammar Primitives for commercial-pptx-studio.
 *
 * Used jointly by commercial masters (`master_grid_lib.js`, `compile_deck.js`) and
 * artistic masters (`art_master_lib.js`) so brutalist/Bauhaus/Memphis (`S09/S10/S11` <-> `A02/A03`),
 * Bento (`S05/S05-L/S06/S08`), and Tech HUD (`S07`) share one single primitive implementation
 * with 100% schemeClr binding and zero dual-track drift.
 */

const fs = require("fs");
const path = require("path");

const STYLES_JSON_PATH = path.resolve(__dirname, "..", "registry", "styles.json");
let _stylesCache = null;

function loadStylesRegistry() {
  if (!_stylesCache) {
    _stylesCache = JSON.parse(fs.readFileSync(STYLES_JSON_PATH, "utf8"));
  }
  return _stylesCache;
}

function getStyleById(styleId) {
  const reg = loadStylesRegistry();
  if (!styleId || !reg.styles[styleId]) {
    throw new Error(
      `Unknown style_id '${styleId}'. Available: ${Object.keys(reg.styles).join(", ")}`
    );
  }
  return reg.styles[styleId];
}

function isDarkHex(hex6) {
  if (!hex6 || typeof hex6 !== "string") return false;
  const h = hex6.replace(/^#/, "");
  if (h.length !== 6) return false;
  const r = parseInt(h.slice(0, 2), 16) / 255;
  const g = parseInt(h.slice(2, 4), 16) / 255;
  const b = parseInt(h.slice(4, 6), 16) / 255;
  const lum = 0.2126 * r + 0.7152 * g + 0.0722 * b;
  return lum < 0.25;
}

/**
 * Polarity-invariant semantic color slot resolver for Hero (Cover / Section / End) and Content slides.
 *
 * - On dark themes (lt1 is already dark, dk1 is bright off-white): Hero keeps bg=background1 (lt1)
 *   with bright ink=text1 (dk1) and muted=accent3, eliminating dark-on-dark inversion bugs.
 * - On light themes with coverTone === "light" (e.g. S05-L Apple Light Bento, S03 Zen, S12 Clinical):
 *   Hero stays cohesive light (bg=background1 lt1, card=background2 lt2, ink=text1 dk1, muted=accent3).
 * - On light themes with default coverTone === "hero" (e.g. Klein Blue, Consulting, Magazine):
 *   Hero uses brand-dark book-cover contrast (bg=text2 dk2, ink=background1 lt1, muted=accent4).
 */
function resolvePolaritySlots(C, themeOrPolarity, coverToneOverride) {
  const isDark =
    typeof themeOrPolarity === "string"
      ? themeOrPolarity === "dark"
      : themeOrPolarity && themeOrPolarity.polarity
      ? themeOrPolarity.polarity === "dark"
      : isDarkHex(themeOrPolarity && themeOrPolarity.colors && themeOrPolarity.colors.lt1);

  if (isDark) {
    return {
      isDark: true,
      coverTone: "dark",
      pageBg: C.background1,
      cardBg: C.background2,
      ink: C.text1,
      muted: C.accent3,
      hairline: C.accent4,
      heroBg: C.background1,
      heroCardBg: C.background2,
      heroSideCardBg: C.background2,
      heroInk: C.text1,
      heroMuted: C.accent3,
      heroDivider: C.accent4,
      brutalBorder: C.text1,
      brutalShadow: C.accent1,
    };
  }
  const coverTone =
    coverToneOverride ||
    (themeOrPolarity && typeof themeOrPolarity === "object" && themeOrPolarity.cover_tone) ||
    "hero";
  if (coverTone === "light") {
    return {
      isDark: false,
      coverTone: "light",
      pageBg: C.background1,
      cardBg: C.background2,
      ink: C.text1,
      muted: C.accent3,
      hairline: C.accent4,
      heroBg: C.background1,
      heroCardBg: C.background2,
      heroSideCardBg: C.background2,
      heroInk: C.text1,
      heroMuted: C.accent3,
      heroDivider: C.accent4,
      brutalBorder: C.text1,
      brutalShadow: C.text1,
    };
  }
  return {
    isDark: false,
    coverTone: "hero",
    pageBg: C.background1,
    cardBg: C.background2,
    ink: C.text1,
    muted: C.accent3,
    hairline: C.accent4,
    heroBg: C.text2,
    heroCardBg: C.text2,
    heroSideCardBg: C.accent1,
    heroInk: C.background1,
    heroMuted: C.accent4,
    heroDivider: C.accent4,
    brutalBorder: C.text1,
    brutalShadow: C.text1,
  };
}

// ============================================================================
// 1. Brutalist / Bauhaus / Memphis Primitives (2.5pt bold frame + 45deg hard shadow)
//    Shared by commercial S09/S10/S11 and artistic A02/A03.
// ============================================================================

/**
 * Master-definition objects for a brutalist hard-shadow card (2.5pt crisp border + solid offset shadow).
 * Shadow shape uses DECO_硬阴影_* name so polish_ooxml.py strips any accidental stroke.
 */
function brutalistHardShadowCardMasterObjs(
  C,
  {
    namePrefix = "BRUTAL_CARD",
    x,
    y,
    w,
    h,
    offsetX = 0.08,
    offsetY = 0.08,
    fillSlot = C.background2,
    borderSlot = C.text1,
    shadowSlot = C.text1,
    borderPt = 2.5,
  }
) {
  return [
    {
      rect: {
        objectName: `DECO_硬阴影_${namePrefix}`,
        x: Number((x + offsetX).toFixed(3)),
        y: Number((y + offsetY).toFixed(3)),
        w,
        h,
        fill: { color: shadowSlot },
      },
    },
    {
      rect: {
        objectName: `DECO_粗框_${namePrefix}`,
        x,
        y,
        w,
        h,
        fill: { color: fillSlot },
        line: { color: borderSlot, width: borderPt },
      },
    },
  ];
}

/**
 * Master-definition object for bold primary-color / Memphis geometric block (zero stroke).
 */
function brutalistColorBandMasterObj(
  C,
  { name = "DECO_构成主块", x, y, w, h, fillSlot = C.accent2 }
) {
  return {
    rect: {
      objectName: name,
      x,
      y,
      w,
      h,
      fill: { color: fillSlot },
    },
  };
}

/**
 * Slide-level brutalist hard-shadow card helper (for dynamic slide content / cards).
 */
function drawBrutalistCardOnSlide(
  slide,
  pres,
  {
    namePrefix = "BRUTAL",
    x,
    y,
    w,
    h,
    offsetX = 0.08,
    offsetY = 0.08,
    fillSlot,
    borderSlot,
    shadowSlot,
    borderPt = 2.5,
  }
) {
  const C = pres.SchemeColor;
  slide.addShape(pres.ShapeType.rect, {
    objectName: `DECO_硬阴影_${namePrefix}`,
    x: Number((x + offsetX).toFixed(3)),
    y: Number((y + offsetY).toFixed(3)),
    w,
    h,
    fill: { color: shadowSlot || C.text1 },
  });
  slide.addShape(pres.ShapeType.rect, {
    objectName: `DECO_粗框_${namePrefix}`,
    x,
    y,
    w,
    h,
    fill: { color: fillSlot || C.background2 },
    line: { color: borderSlot || C.text1, width: borderPt },
  });
}

// ============================================================================
// 2. Keynote Bento Primitives (Rounded cards, accent top bar, capsule badges, progress bars)
//    Shared by S05 / S05-L / S06 / S08.
// ============================================================================

/**
 * Master-definition object for a Bento rounded card (0.75pt hairline stroke, 100% schemeClr).
 */
function bentoCardMasterObj(
  C,
  {
    name = "DECO_BENTO_卡片",
    x,
    y,
    w,
    h,
    fillSlot = C.background2,
    borderSlot = C.accent4,
    borderPt = 0.75,
    rectRadius = 0.12,
  }
) {
  return {
    rect: {
      objectName: name,
      x,
      y,
      w,
      h,
      rectRadius,
      fill: { color: fillSlot },
      line: { color: borderSlot, width: borderPt },
    },
  };
}

/**
 * Master-definition object for a crisp accent indicator bar on top/left of a hero Bento card.
 */
function bentoAccentBarMasterObj(
  C,
  { name = "DECO_短块_BENTO", x, y, w, h, fillSlot = C.accent2 }
) {
  return {
    rect: {
      objectName: name,
      x,
      y,
      w,
      h,
      fill: { color: fillSlot },
    },
  };
}

/**
 * Slide-level Bento rounded card with optional subtle accent bar.
 */
function drawBentoCardOnSlide(
  slide,
  pres,
  {
    name = "DECO_BENTO_卡片",
    x,
    y,
    w,
    h,
    fillSlot,
    borderSlot,
    borderPt = 0.75,
    rectRadius = 0.12,
  }
) {
  const C = pres.SchemeColor;
  slide.addShape(pres.ShapeType.roundRect, {
    objectName: name,
    x,
    y,
    w,
    h,
    rectRadius,
    fill: { color: fillSlot || C.background2 },
    line: { color: borderSlot || C.accent4, width: borderPt },
  });
}

/**
 * Slide-level rounded capsule badge (for Bento KPI deltas, eyebrows, status chips).
 */
function drawCapsuleBadgeOnSlide(
  slide,
  pres,
  {
    name = "FIX_胶囊徽章",
    x,
    y,
    w,
    h = 0.3,
    text = "",
    fillSlot,
    textSlot,
    fontFace = "+mn-lt",
    fontSize = 12,
    bold = true,
  }
) {
  const C = pres.SchemeColor;
  slide.addText(text, {
    objectName: name,
    shape: pres.ShapeType.roundRect,
    rectRadius: 0.45,
    x,
    y,
    w,
    h,
    fill: { color: fillSlot || C.accent1 },
    color: textSlot || C.background1,
    fontFace,
    fontSize,
    bold,
    align: "center",
    valign: "middle",
    margin: 0,
  });
}

/**
 * Slide-level native vector progress bar (track + proportional fill, 100% schemeClr).
 */
function drawProgressBarOnSlide(
  slide,
  pres,
  {
    namePrefix = "BENTO_进度条",
    x,
    y,
    w,
    h = 0.1,
    ratio = 0.75,
    trackSlot,
    fillSlot,
  }
) {
  const C = pres.SchemeColor;
  const clamped = Math.max(0.04, Math.min(1.0, Number(ratio) || 0.5));
  slide.addShape(pres.ShapeType.roundRect, {
    objectName: `DECO_底色_${namePrefix}_轨`,
    x,
    y,
    w,
    h,
    rectRadius: 0.45,
    fill: { color: trackSlot || C.accent4 },
  });
  slide.addShape(pres.ShapeType.roundRect, {
    objectName: `DECO_短块_${namePrefix}_值`,
    x,
    y,
    w: Number((w * clamped).toFixed(3)),
    h,
    rectRadius: 0.45,
    fill: { color: fillSlot || C.accent1 },
  });
}

// ============================================================================
// 3. Tech HUD Primitives (Telemetry panel, 4-corner L-reticles, ruler ticks)
//    Used by S07 Industrial Cobalt HUD.
// ============================================================================

/**
 * Master-definition objects for 4-corner engineering viewfinder L-brackets.
 */
function hudCornerBracketsMasterObjs(
  C,
  {
    namePrefix = "HUD_角标",
    x,
    y,
    w,
    h,
    arm = 0.16,
    strokeSlot = C.accent1,
    widthPt = 1.5,
  }
) {
  const x2 = Number((x + w).toFixed(3));
  const y2 = Number((y + h).toFixed(3));
  const a = arm;
  return [
    // Top-left
    { line: { objectName: `DECO_${namePrefix}_TLH`, x, y, w: a, h: 0, line: { color: strokeSlot, width: widthPt } } },
    { line: { objectName: `DECO_${namePrefix}_TLV`, x, y, w: 0, h: a, line: { color: strokeSlot, width: widthPt } } },
    // Top-right
    { line: { objectName: `DECO_${namePrefix}_TRH`, x: Number((x2 - a).toFixed(3)), y, w: a, h: 0, line: { color: strokeSlot, width: widthPt } } },
    { line: { objectName: `DECO_${namePrefix}_TRV`, x: x2, y, w: 0, h: a, line: { color: strokeSlot, width: widthPt } } },
    // Bottom-left
    { line: { objectName: `DECO_${namePrefix}_BLH`, x, y: y2, w: a, h: 0, line: { color: strokeSlot, width: widthPt } } },
    { line: { objectName: `DECO_${namePrefix}_BLV`, x, y: Number((y2 - a).toFixed(3)), w: 0, h: a, line: { color: strokeSlot, width: widthPt } } },
    // Bottom-right
    { line: { objectName: `DECO_${namePrefix}_BRH`, x: Number((x2 - a).toFixed(3)), y: y2, w: a, h: 0, line: { color: strokeSlot, width: widthPt } } },
    { line: { objectName: `DECO_${namePrefix}_BRV`, x: x2, y: Number((y2 - a).toFixed(3)), w: 0, h: a, line: { color: strokeSlot, width: widthPt } } },
  ];
}

/**
 * Master-definition objects for a dark telemetry panel with subtle 0.75pt border + optional corner brackets.
 */
function hudPanelMasterObjs(
  C,
  {
    namePrefix = "HUD_面板",
    x,
    y,
    w,
    h,
    fillSlot = C.background2,
    borderSlot = C.accent4,
    bracketSlot = C.accent1,
    withBrackets = true,
  }
) {
  const objs = [
    {
      rect: {
        objectName: `DECO_${namePrefix}_底`,
        x,
        y,
        w,
        h,
        fill: { color: fillSlot },
        line: { color: borderSlot, width: 0.75 },
      },
    },
  ];
  if (withBrackets) {
    objs.push(...hudCornerBracketsMasterObjs(C, { namePrefix, x, y, w, h, strokeSlot: bracketSlot, widthPt: 1.0 }));
  }
  return objs;
}

/**
 * Master-definition objects for a fine telemetry ruler with periodic tick marks.
 */
function hudTelemetryRuleMasterObjs(
  C,
  { namePrefix = "HUD_标尺", x, y, w, ticks = 8, strokeSlot = C.accent4 }
) {
  const objs = [
    {
      line: {
        objectName: `DECO_${namePrefix}_基线`,
        x,
        y,
        w,
        h: 0,
        line: { color: strokeSlot, width: 0.5 },
      },
    },
  ];
  const step = w / ticks;
  for (let i = 0; i <= ticks; i++) {
    const tx = Number((x + i * step).toFixed(3));
    const th = i % 2 === 0 ? 0.09 : 0.05;
    objs.push({
      line: {
        objectName: `DECO_${namePrefix}_刻度_${i}`,
        x: tx,
        y: Number((y - th).toFixed(3)),
        w: 0,
        h: th,
        line: { color: strokeSlot, width: 0.5 },
      },
    });
  }
  return objs;
}

// ============================================================================
// 4. Typography Craft Primitives (Baseline Multi-Run KPI Lockup)
// ============================================================================

/**
 * Build a single-paragraph multi-run KPI lockup array where the hero figure (e.g. "2.86")
 * and its unit suffix (e.g. " 亿元") share one exact typographic baseline (zero vertical drift).
 *
 * @param {object} pres - PptxGenJS presentation instance (for SchemeColor)
 * @param {string|number} value - Primary numeric string (e.g. "2.86", "94.2", "4.00")
 * @param {string} unit - Unit suffix placed on the exact same baseline (e.g. "亿元", "%", "x")
 * @param {object} [opts]
 * @returns {Array<object>} PptxGenJS text-run array ready for slide.addText(..., { placeholder })
 */
function formatBaselineNumber(pres, value, unit, opts = {}) {
  const C = pres.SchemeColor;
  const {
    valueFont = "+mj-lt",
    unitFont = "+mn-lt",
    valueSize = 60,
    unitSize = 20,
    valueColor = C.text1,
    unitColor = C.accent3,
    unitSpace = true,
    sublabel = null,
    sublabelSize = 14,
    sublabelBold = false,
    sublabelColor = C.accent5,
  } = opts;

  const unitStr = unit ? (unitSpace && !/^[%℃°x×]/.test(String(unit)) ? ` ${unit}` : String(unit)) : "";
  const runs = [
    {
      text: String(value),
      options: {
        fontFace: valueFont,
        fontSize: Math.max(12, valueSize),
        bold: true,
        color: valueColor,
        ...(unitStr ? {} : sublabel ? { breakLine: true } : {}),
      },
    },
  ];
  if (unitStr) {
    runs.push({
      text: unitStr,
      options: {
        fontFace: unitFont,
        fontSize: Math.max(12, unitSize),
        bold: false,
        color: unitColor,
        ...(sublabel ? { breakLine: true } : {}),
      },
    });
  }
  if (sublabel) {
    runs.push({
      text: String(sublabel),
      options: {
        fontFace: unitFont,
        fontSize: Math.max(12, sublabelSize),
        bold: sublabelBold,
        color: sublabelColor,
      },
    });
  }
  return runs;
}

// ============================================================================
// 5. Soft Pastel / Cute Journal Primitives (S15 CreamMacaron / S16 SakuraSoda / S17 SunnyTangerine)
//    Pillowy rounded cards, stadium pill capsules, cute circular dots, journal washi-tape bars.
//    100% native OOXML schemeClr, zero raster bloat.
// ============================================================================

function pastelCardMasterObj(
  C,
  {
    name = "DECO_PASTEL_卡片",
    x,
    y,
    w,
    h,
    fillSlot = C.background2,
    borderSlot = C.accent4,
    borderPt = 1.0,
    rectRadius = 0.24,
  }
) {
  return {
    rect: {
      objectName: name,
      x,
      y,
      w,
      h,
      rectRadius,
      fill: { color: fillSlot },
      line: { color: borderSlot, width: borderPt },
    },
  };
}

function pastelPillAccentMasterObj(
  C,
  { name = "DECO_PILL_胶囊标", x, y, w = 0.42, h = 0.14, fillSlot = C.accent2 }
) {
  return {
    rect: {
      objectName: name,
      x,
      y,
      w,
      h,
      rectRadius: 0.5,
      fill: { color: fillSlot },
    },
  };
}

function pastelDotMasterObj(
  C,
  { name = "DECO_节点_粉彩点", x, y, size = 0.16, fillSlot = C.accent2 }
) {
  return {
    rect: {
      objectName: name,
      x,
      y,
      w: size,
      h: size,
      fill: { color: fillSlot },
    },
  };
}

function pastelTapeMasterObj(
  C,
  { name = "DECO_TAPE_胶带条", x, y, w = 1.24, h = 0.2, fillSlot = C.accent4 }
) {
  return {
    rect: {
      objectName: name,
      x,
      y,
      w,
      h,
      rectRadius: 0.08,
      fill: { color: fillSlot },
    },
  };
}

function drawPastelCardOnSlide(
  slide,
  pres,
  {
    name = "DECO_PASTEL_附加卡",
    x,
    y,
    w,
    h,
    fillSlot,
    borderSlot,
    borderPt = 1.0,
    rectRadius = 0.24,
  }
) {
  const C = pres.SchemeColor;
  slide.addShape(pres.ShapeType.roundRect, {
    objectName: name,
    x,
    y,
    w,
    h,
    rectRadius,
    fill: { color: fillSlot || C.background2 },
    line: { color: borderSlot || C.accent4, width: borderPt },
  });
}

module.exports = {
  STYLES_JSON_PATH,
  loadStylesRegistry,
  getStyleById,
  isDarkHex,
  resolvePolaritySlots,
  // Brutalist / Bauhaus / Memphis
  brutalistHardShadowCardMasterObjs,
  brutalistColorBandMasterObj,
  drawBrutalistCardOnSlide,
  // Keynote Bento
  bentoCardMasterObj,
  bentoAccentBarMasterObj,
  drawBentoCardOnSlide,
  drawCapsuleBadgeOnSlide,
  drawProgressBarOnSlide,
  // Soft Pastel / Cute Journal
  pastelCardMasterObj,
  pastelPillAccentMasterObj,
  pastelDotMasterObj,
  pastelTapeMasterObj,
  drawPastelCardOnSlide,
  // Tech HUD
  hudCornerBracketsMasterObjs,
  hudPanelMasterObjs,
  hudTelemetryRuleMasterObjs,
  // Typography Craft
  formatBaselineNumber,
};
