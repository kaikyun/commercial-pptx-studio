#!/usr/bin/env node
/**
 * Declarative Deck Compiler for commercial-pptx-studio.
 *
 * Compiles a concise declarative `deck_spec.json` (~180-250 lines) into a 100% native editable
 * 16:9 PowerPoint (.pptx) across ALL 30 styles and ALL 6 surface grammars (`swiss_editorial`,
 * `keynote_bento`, `brutalist_poster`, `tech_hud`, `soft_pastel`, `gallery_art`), eliminating per-deck hand-coded
 * 2,600-line master & builder scripts.
 *
 * Usage:
 *   node compile_deck.js <deck_spec.json> <out.pptx> \
 *     [--style S08] [--polish] [--transition none|fade|morph|push] [--animate none|fade_in] \
 *     [--theme-out theme.json] [--chart-specs-out chart_specs.json]
 */

const fs = require("fs");
const os = require("os");
const path = require("path");
const { execFileSync } = require("child_process");

const {
  span,
  LAYOUTS,
  FONT_MAJOR,
  FONT_MINOR,
  createGridPresentation,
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
  addIcon,
} = require("./master_grid_lib.js");
const {
  ART_LAYOUTS,
  createArtPresentation,
  addArtBackground,
  addArtImage,
} = require("./art_master_lib.js");
const {
  loadStylesRegistry,
  getStyleById,
  resolvePolaritySlots,
  drawBentoCardOnSlide,
  drawPastelCardOnSlide,
  drawCapsuleBadgeOnSlide,
  drawProgressBarOnSlide,
  drawBrutalistCardOnSlide,
  formatBaselineNumber,
} = require("./surface_primitives.js");

const DIAGRAM_HANDLERS = {
  order: drawOrderFlow,
  link: drawLinkCausal,
  parent: drawParentTree,
  membership: drawMembershipGrid,
  contrast: drawContrastSplit,
  overlap: drawOverlapSynergy,
  waterfall: drawWaterfallBridge,
  matrix_2x2: drawMatrix2x2,
  pyramid: drawPyramidModel,
  gantt: drawGanttTimeline,
  nine_box: drawNineBoxGrid,
  funnel: drawFunnelStages,
  cycle: drawCycleFlywheel,
  swimlane: drawSwimlaneProcess,
};

function resolveSchemeSlot(C, slotName, fallback) {
  if (!slotName) return fallback;
  const map = {
    lt1: C.background1,
    bg1: C.background1,
    background1: C.background1,
    lt2: C.background2,
    bg2: C.background2,
    background2: C.background2,
    dk1: C.text1,
    tx1: C.text1,
    text1: C.text1,
    dk2: C.text2,
    tx2: C.text2,
    text2: C.text2,
    accent1: C.accent1,
    accent2: C.accent2,
    accent3: C.accent3,
    accent4: C.accent4,
    accent5: C.accent5,
    accent6: C.accent6,
  };
  return map[slotName] || fallback;
}

function resolveColorHex(theme, slotOrHex, fallbackSlot = "accent1") {
  if (!slotOrHex) return theme.colors[fallbackSlot];
  if (/^[0-9A-Fa-f]{6}$/.test(slotOrHex)) return slotOrHex.toUpperCase();
  const alias = { bg1: "lt1", bg2: "lt2", tx1: "dk1", tx2: "dk2", background1: "lt1", background2: "lt2", text1: "dk1", text2: "dk2" };
  const key = alias[slotOrHex] || slotOrHex;
  return theme.colors[key] || theme.colors[fallbackSlot];
}

function resolvePosition(pos, defaultPos) {
  if (!pos) return { ...defaultPos };
  const out = { ...defaultPos, ...pos };
  if (Array.isArray(pos.cols) && pos.cols.length === 2) {
    const s = span(pos.cols[0], pos.cols[1]);
    out.x = s.x;
    out.w = s.w;
    delete out.cols;
  }
  return out;
}

const VARIANT_LAYOUT_MAP = {
  "L01:centered": "L14",
  "L01:split": "L15",
  "L02:horizontal": "L16",
  "L04:quad": "L17",
  "L05:mirror": "L18",
};

function resolveLayoutVariant(layoutId, variant) {
  if (!variant) return layoutId;
  return VARIANT_LAYOUT_MAP[`${layoutId}:${variant}`] || layoutId;
}

function defaultChartRect(layoutId, slotIndex, grammar) {
  const isSwiss = grammar === "swiss_editorial";
  if (layoutId === "L05") {
    if (isSwiss) return { ...span(5, 12), y: 2.38, h: 4.1 };
    if (grammar === "keynote_bento") return { x: 0.78, y: 2.22, w: 7.29, h: 4.22 };
    if (grammar === "tech_hud") return { x: 0.78, y: 3.5, w: 11.77, h: 2.98 };
    return { x: 5.26, y: 2.22, w: 7.29, h: 4.22 };
  }
  if (layoutId === "L18") {
    return isSwiss
      ? { ...span(1, 7), y: 2.4, h: 4.15 }
      : { x: 0.78, y: 2.22, w: 7.29, h: 4.22 };
  }
  if (layoutId === "L06") {
    if (slotIndex === 0) {
      return isSwiss
        ? { ...span(1, 6), y: 2.85, h: 3.0 }
        : { x: 0.78, y: 2.66, w: 5.54, h: 3.24 };
    }
    return isSwiss
      ? { ...span(7, 12), y: 2.85, h: 3.0 }
      : { x: 7.01, y: 2.66, w: 5.54, h: 3.24 };
  }
  if (layoutId === "L12") {
    return isSwiss
      ? { ...span(1, 12), y: 2.28, h: 2.75 }
      : { x: 0.78, y: 2.14, w: 11.77, h: 2.74 };
  }
  return { x: 0.78, y: 2.25, w: 11.77, h: 4.0 };
}

function defaultTableRect(grammar) {
  return grammar === "swiss_editorial"
    ? { ...span(5, 12), y: 2.4, h: 4.1 }
    : { x: 4.92, y: 2.24, w: 7.63, h: 4.18 };
}

function normalizePlaceholderValue(val, C, pres) {
  if (typeof val === "string") return val;
  if (val && typeof val === "object" && !Array.isArray(val) && val.baselineKpi) {
    const bk = val.baselineKpi;
    return formatBaselineNumber(pres, bk.value, bk.unit || "", {
      valueFont: bk.valueFont === "minor" ? FONT_MINOR : FONT_MAJOR,
      unitFont: bk.unitFont === "major" ? FONT_MAJOR : FONT_MINOR,
      valueSize: bk.valueSize || 56,
      unitSize: bk.unitSize || 20,
      valueColor: resolveSchemeSlot(C, bk.color, C.text1),
      unitColor: resolveSchemeSlot(C, bk.unitColor, C.accent3),
      unitSpace: bk.unitSpace !== undefined ? bk.unitSpace : true,
      sublabel: bk.sublabel || null,
      sublabelSize: bk.sublabelSize || 14,
      sublabelBold: Boolean(bk.sublabelBold),
      sublabelColor: resolveSchemeSlot(C, bk.sublabelColor, C.accent5),
    });
  }
  if (Array.isArray(val)) {
    if (val.length === 0) return "";
    if (typeof val[0] === "string") {
      return val.map((line, idx) => ({
        text: line,
        options: idx < val.length - 1 ? { breakLine: true } : {},
      }));
    }
    // Rich run array: resolve semantic color slots & font aliases
    return val.map((run) => {
      const ro = { ...(run.options || {}) };
      if (ro.color) ro.color = resolveSchemeSlot(C, ro.color, ro.color);
      if (ro.fontFace === "major") ro.fontFace = FONT_MAJOR;
      if (ro.fontFace === "minor") ro.fontFace = FONT_MINOR;
      return { text: String(run.text ?? ""), options: ro };
    });
  }
  return String(val ?? "");
}

function resolveMasterName(layoutId, isArt) {
  const reg = loadStylesRegistry();
  if (reg.layouts[layoutId]) {
    return reg.layouts[layoutId].master_name;
  }
  if (isArt && ART_LAYOUTS[layoutId]) {
    if (/^A0[1-8]$/.test(layoutId)) {
      console.error(`[WARN] layout_id '${layoutId}' is deprecated; use 'AL${layoutId.slice(1)}' to avoid colliding with style_id.`);
    }
    return ART_LAYOUTS[layoutId];
  }
  if (!isArt && LAYOUTS[layoutId]) {
    return LAYOUTS[layoutId];
  }
  return layoutId;
}

function renderChartOnSlide(slide, pres, theme, grammar, layoutId, chartSpec, slotIdx, chartCounter) {
  const C = pres.SchemeColor;
  const rect = resolvePosition(chartSpec.position, defaultChartRect(layoutId, slotIdx, grammar));
  const kind = chartSpec.type || "bar";
  const series = (chartSpec.series || []).map((s) => ({
    name: s.name,
    labels: s.labels,
    values: s.values,
    ...(Array.isArray(s.sizes) ? { sizes: s.sizes } : {}),
  }));

  const paletteSlots = chartSpec.colorSlots || ["accent1", "accent2", "accent4", "accent3"];
  const defaultPalette = paletteSlots.map((slot) =>
    resolveColorHex(theme, slot, "accent1")
  );
  const directLabel = Boolean(chartSpec.directLabel);
  const allNumericVals = series.flatMap((s) => (Array.isArray(s.values) ? s.values : [])).filter((v) => Number.isFinite(Number(v))).map(Number);
  const hasDecimals = allNumericVals.some((v) => Math.abs(v - Math.round(v)) > 1e-6);
  const autoNumFmt = hasDecimals ? "0.00" : "#,##0";
  const baseOpts = {
    x: rect.x,
    y: rect.y,
    w: rect.w,
    h: rect.h,
    chartColors: defaultPalette.slice(0, Math.max(1, kind === "doughnut" ? (series[0]?.values?.length || 4) : series.length)),
    showTitle: false,
    showLegend:
      chartSpec.showLegend !== undefined
        ? chartSpec.showLegend
        : directLabel && series.length <= 1 && kind !== "doughnut" && kind !== "combo" && kind !== "stacked_100"
        ? false
        : series.length > 1 || kind === "doughnut" || kind === "combo" || kind === "stacked_100",
    legendPos: chartSpec.legendPos || (kind === "doughnut" ? (chartSpec.centerKpi ? "b" : "r") : "t"),
    legendFontFace: FONT_MINOR,
    legendFontSize: 12,
    legendColor: theme.colors.accent3,
    catAxisLabelFontFace: FONT_MINOR,
    catAxisLabelFontSize: 12,
    catAxisLabelColor: theme.colors.accent3,
    valAxisLabelFontFace: FONT_MINOR,
    valAxisLabelFontSize: 12,
    valAxisLabelColor: theme.colors.accent3,
    valGridLine: { color: theme.colors.accent4, size: 0.5 },
    catGridLine: { style: "none" },
    showValue: chartSpec.showValue !== undefined ? chartSpec.showValue : (directLabel || kind !== "doughnut"),
    ...(kind !== "doughnut" && kind !== "stacked_100" ? { dataLabelFormatCode: chartSpec.dataLabelFormatCode || autoNumFmt } : {}),
    dataLabelFontFace: FONT_MINOR,
    dataLabelFontSize: 12,
    dataLabelFontBold: true,
    dataLabelColor: theme.colors.dk1,
    ...(chartSpec.options || {}),
  };

  let autoPolishSpec = null;

  if (kind === "bar") {
    slide.addChart(pres.ChartType.bar, series, {
      barDir: "col",
      barGrouping: "clustered",
      barGapWidthPct: 65,
      dataLabelPosition: "outEnd",
      ...baseOpts,
    });
    autoPolishSpec = {
      kind: "bar",
      series_colors: paletteSlots.slice(0, Math.max(1, series.length)),
    };
  } else if (kind === "hbar") {
    slide.addChart(pres.ChartType.bar, series, {
      barDir: "bar",
      barGrouping: "clustered",
      barGapWidthPct: 75,
      dataLabelPosition: "outEnd",
      ...baseOpts,
    });
    autoPolishSpec = {
      kind: "hbar",
      series_colors: paletteSlots.slice(0, Math.max(1, series.length)),
    };
  } else if (kind === "stacked_100") {
    const colorSlots = chartSpec.colorSlots || ["accent1", "accent2", "accent3", "accent4"];
    const stackedPalette = colorSlots.map((slot) => resolveColorHex(theme, slot, "accent1"));
    slide.addChart(pres.ChartType.bar, series, {
      ...baseOpts,
      barDir: "bar",
      barGrouping: "percentStacked",
      barGapWidthPct: 55,
      chartColors: stackedPalette.slice(0, Math.max(1, series.length)),
      valAxisHidden: true,
      valGridLine: { style: "none" },
      showPercent: false,
      showValue: true,
      dataLabelPosition: "ctr",
      dataLabelFormatCode: chartSpec.dataLabelFormatCode || '0"%"',
    });
    autoPolishSpec = {
      kind: "stacked_100",
      series_colors: colorSlots.slice(0, Math.max(1, series.length)),
    };
  } else if (kind === "combo") {
    const barSeries = (chartSpec.barSeries || []).map((s) => ({
      name: s.name,
      labels: s.labels,
      values: s.values,
    }));
    const lineSeries = (chartSpec.lineSeries || []).map((s) => ({
      name: s.name,
      labels: s.labels,
      values: s.values,
    }));
    if (!barSeries.length || !lineSeries.length) {
      throw new Error("Chart type 'combo' requires both non-empty 'barSeries' and 'lineSeries'.");
    }
    const barSlots = chartSpec.barColors || ["accent1", "accent3"];
    const lineSlots = chartSpec.lineColors || ["accent2", "accent5"];
    const barHex = barSlots.map((s) => resolveColorHex(theme, s, "accent1"));
    const lineHex = lineSlots.map((s) => resolveColorHex(theme, s, "accent2"));

    const comboTypes = [
      {
        type: pres.ChartType.bar,
        data: barSeries,
        options: {
          barDir: "col",
          barGrouping: "clustered",
          barGapWidthPct: 75,
          chartColors: barHex.slice(0, barSeries.length),
          showValue: chartSpec.showBarValue !== undefined ? chartSpec.showBarValue : true,
          dataLabelPosition: chartSpec.barLabelPosition || "outEnd",
          dataLabelFormatCode: chartSpec.barLabelFormatCode || chartSpec.primaryFormat || "#,##0",
          dataLabelColor: theme.colors.dk1,
        },
      },
      {
        type: pres.ChartType.line,
        data: lineSeries,
        options: {
          secondaryValAxis: true,
          secondaryCatAxis: true,
          lineSize: 2.25,
          lineDataSymbol: "circle",
          lineDataSymbolSize: 7,
          chartColors: lineHex.slice(0, lineSeries.length),
          showValue: chartSpec.showLineValue !== undefined ? chartSpec.showLineValue : true,
          dataLabelPosition: chartSpec.lineLabelPosition || "t",
          dataLabelFormatCode: chartSpec.lineLabelFormatCode || chartSpec.secondaryFormat || '0.0"%"',
          dataLabelColor: lineHex[0],
        },
      },
    ];

    const { chartColors: _omitColors, ...comboBase } = baseOpts;
    slide.addChart(comboTypes, {
      ...comboBase,
      catAxes: [
        { catAxisHidden: false },
        { catAxisHidden: true },
      ],
      valAxes: [
        {
          valAxisLabelFormatCode: chartSpec.primaryFormat || "#,##0",
          valAxisMinVal: chartSpec.primaryMin !== undefined ? chartSpec.primaryMin : 0,
          ...(chartSpec.primaryMax !== undefined ? { valAxisMaxVal: chartSpec.primaryMax } : {}),
          valGridLine: { color: theme.colors.accent4, size: 0.5 },
        },
        {
          valAxisLabelFormatCode: chartSpec.secondaryFormat || '0.0"%"',
          ...(chartSpec.secondaryMin !== undefined ? { valAxisMinVal: chartSpec.secondaryMin } : {}),
          ...(chartSpec.secondaryMax !== undefined ? { valAxisMaxVal: chartSpec.secondaryMax } : {}),
          valGridLine: { style: "none" },
          valAxisLabelColor: lineHex[0],
        },
      ],
    });
    autoPolishSpec = {
      kind: "combo",
      bar_colors: barSlots.slice(0, barSeries.length),
      line_colors: lineSlots.slice(0, lineSeries.length),
      secondary_axis_color: lineSlots[0],
    };
  } else if (kind === "line") {
    slide.addChart(pres.ChartType.line, series, {
      lineSize: 2.25,
      lineDataSymbol: "circle",
      lineDataSymbolSize: 6,
      dataLabelPosition: "t",
      ...baseOpts,
    });
  } else if (kind === "doughnut") {
    const sliceCount = Math.max(1, series[0]?.values?.length || 4);
    const doughnutSlots = (chartSpec.colorSlots || ["accent1", "accent2", "accent3", "accent4"]).slice(0, sliceCount);
    slide.addChart(pres.ChartType.doughnut, series, {
      holeSize: 70,
      showPercent: true,
      showValue: false,
      ...baseOpts,
    });
    autoPolishSpec = {
      kind: "doughnut",
      sector_colors: doughnutSlots,
    };
    if (chartSpec.centerKpi) {
      const ck = chartSpec.centerKpi;
      const holeH = 0.86;
      const cyRatio = baseOpts.legendPos === "b" ? 0.41 : 0.5;
      const cy = Number((rect.y + rect.h * cyRatio - holeH / 2).toFixed(3));
      const holeW = Math.min(1.8, rect.w * 0.34);
      const cxShift = ck.cxShift !== undefined ? ck.cxShift : (baseOpts.legendPos === "r" ? -rect.w * 0.14 : 0);
      const cx = Number((rect.x + rect.w / 2 - holeW / 2 + cxShift).toFixed(3));
      slide.addText(
        [
          {
            text: String(ck.value || ""),
            options: { fontFace: FONT_MAJOR, fontSize: ck.valueSize || 22, bold: true, color: C.text1, breakLine: true },
          },
          {
            text: String(ck.label || ""),
            options: { fontFace: FONT_MINOR, fontSize: 12, color: C.accent3 },
          },
        ],
        {
          objectName: "FIX_环形居中数",
          x: cx,
          y: cy,
          w: holeW,
          h: holeH,
          align: "center",
          valign: "middle",
          margin: 0,
        }
      );
    }
  } else if (kind === "radar") {
    const radarSlots = chartSpec.colorSlots || ["accent1", "accent2", "accent5", "accent3"];
    const radarColors = radarSlots.slice(0, Math.max(1, series.length)).map((s) => resolveColorHex(theme, s, "accent1"));
    slide.addChart(pres.ChartType.radar, series, {
      ...baseOpts,
      chartColors: radarColors,
      radarStyle: chartSpec.radarStyle || "marker",
      lineSize: 2.0,
      lineDataSymbol: "circle",
      lineDataSymbolSize: 6,
      showValue: chartSpec.showValue !== undefined ? chartSpec.showValue : false,
      showLegend: chartSpec.showLegend !== undefined ? chartSpec.showLegend : series.length > 1,
      legendPos: chartSpec.legendPos || "t",
    });
    autoPolishSpec = {
      kind: "radar",
      series_colors: radarSlots.slice(0, Math.max(1, series.length)),
      filled: (chartSpec.radarStyle || "marker") === "filled",
    };
  } else if (kind === "scatter") {
    if (!Array.isArray(chartSpec.xValues) || chartSpec.xValues.length === 0) {
      throw new Error("Chart type 'scatter' requires a non-empty numeric 'xValues' array.");
    }
    chartSpec.xValues.forEach((v, xi) => {
      if (v === null || v === "" || !Number.isFinite(Number(v))) {
        throw new Error(`Chart type 'scatter' has invalid xValues[${xi}]=${JSON.stringify(v)}; expected a finite number.`);
      }
    });
    if (!series.length) {
      throw new Error("Chart type 'scatter' requires at least one Y data series.");
    }
    series.forEach((s, si) => {
      if (!Array.isArray(s.values) || s.values.length !== chartSpec.xValues.length) {
        throw new Error(
          `Chart type 'scatter' series[${si}] ('${s.name || ""}') values length (${s.values?.length ?? 0}) must match xValues length (${chartSpec.xValues.length}).`
        );
      }
      s.values.forEach((v, vi) => {
        if (v === null || v === "" || !Number.isFinite(Number(v))) {
          throw new Error(`Chart type 'scatter' series[${si}] values[${vi}]=${JSON.stringify(v)} is not a finite number.`);
        }
      });
    });
    const scatterData = [{ name: chartSpec.xAxisName || "X-Axis", values: chartSpec.xValues }, ...series];
    const yCount = series.length;
    const scatterSlots = chartSpec.colorSlots || ["accent1", "accent2", "accent5", "accent3"];
    const scatterColors = scatterSlots.slice(0, yCount).map((s) => resolveColorHex(theme, s, "accent1"));
    slide.addChart(pres.ChartType.scatter, scatterData, {
      ...baseOpts,
      chartColors: scatterColors,
      lineSize: chartSpec.showLine ? 1.5 : 0,
      lineDataSymbol: "circle",
      lineDataSymbolSize: chartSpec.markerSize || 9,
      showValue: chartSpec.showValue !== undefined ? chartSpec.showValue : false,
      showLegend: chartSpec.showLegend !== undefined ? chartSpec.showLegend : yCount > 1,
      legendPos: chartSpec.legendPos || "t",
    });
    autoPolishSpec = {
      kind: "scatter",
      series_colors: scatterSlots.slice(0, yCount),
      show_line: Boolean(chartSpec.showLine),
      x_gridlines: Boolean(chartSpec.xGridLines),
    };
  } else if (kind === "bubble") {
    if (!Array.isArray(chartSpec.xValues) || chartSpec.xValues.length === 0) {
      throw new Error("Chart type 'bubble' requires a non-empty numeric 'xValues' array.");
    }
    chartSpec.xValues.forEach((v, xi) => {
      if (v === null || v === "" || !Number.isFinite(Number(v))) {
        throw new Error(`Chart type 'bubble' has invalid xValues[${xi}]=${JSON.stringify(v)}; expected a finite number.`);
      }
    });
    if (!series.length) {
      throw new Error("Chart type 'bubble' requires at least one bubble data series.");
    }
    series.forEach((s, si) => {
      if (!Array.isArray(s.values) || s.values.length !== chartSpec.xValues.length) {
        throw new Error(
          `Chart type 'bubble' series[${si}] ('${s.name || ""}') values length (${s.values?.length ?? 0}) must match xValues length (${chartSpec.xValues.length}).`
        );
      }
      s.values.forEach((v, vi) => {
        if (v === null || v === "" || !Number.isFinite(Number(v))) {
          throw new Error(`Chart type 'bubble' series[${si}] values[${vi}]=${JSON.stringify(v)} is not a finite number.`);
        }
      });
      if (!Array.isArray(s.sizes) || s.sizes.length !== chartSpec.xValues.length) {
        throw new Error(
          `Chart type 'bubble' series[${si}] ('${s.name || ""}') requires a 'sizes' array with length ${chartSpec.xValues.length} (got ${s.sizes?.length ?? "missing"}).`
        );
      }
      s.sizes.forEach((sv, svi) => {
        const num = Number(sv);
        if (sv === null || sv === "" || !Number.isFinite(num) || num <= 0) {
          throw new Error(
            `Chart type 'bubble' series[${si}] ('${s.name || ""}') sizes[${svi}]=${JSON.stringify(sv)} must be a finite positive number (> 0).`
          );
        }
      });
    });
    const bubbleData = [{ name: chartSpec.xAxisName || "X-Axis", values: chartSpec.xValues }, ...series];
    const yCount = series.length;
    const bubbleSlots = chartSpec.colorSlots || ["accent1", "accent2", "accent5", "accent3"];
    const bubbleColors = bubbleSlots.slice(0, yCount).map((s) => resolveColorHex(theme, s, "accent1"));
    slide.addChart(pres.ChartType.bubble, bubbleData, {
      ...baseOpts,
      chartColors: bubbleColors,
      showValue: chartSpec.showValue !== undefined ? chartSpec.showValue : false,
      showLegend: chartSpec.showLegend !== undefined ? chartSpec.showLegend : yCount > 1,
      legendPos: chartSpec.legendPos || "t",
    });
    autoPolishSpec = {
      kind: "bubble",
      series_colors: bubbleSlots.slice(0, yCount),
      x_gridlines: Boolean(chartSpec.xGridLines),
    };
  } else {
    throw new Error(`Unsupported chart type '${kind}' in compile_deck.js.`);
  }

  chartCounter.idx += 1;
  const mergedPolishSpec = autoPolishSpec || chartSpec.polishSpec
    ? { ...(autoPolishSpec || {}), ...(chartSpec.polishSpec || {}) }
    : null;
  if (mergedPolishSpec) {
    chartCounter.specs[`ppt/charts/chart${chartCounter.idx}.xml`] = mergedPolishSpec;
  }
}

function renderTableOnSlide(slide, pres, theme, grammar, tblSpec) {
  const C = pres.SchemeColor;
  const rect = resolvePosition(tblSpec.position, defaultTableRect(grammar));
  const headers = tblSpec.headers || [];
  const rows = tblSpec.rows || [];
  const totalRows = 1 + rows.length;
  const rowH = Math.max(0.6, tblSpec.rowH || Number(Math.min(0.72, rect.h / Math.max(1, totalRows)).toFixed(2)));

  const tblData = [];
  tblData.push(
    headers.map((h, ci) => ({
      text: String(h),
      options: {
        fontFace: FONT_MINOR,
        fontSize: 12,
        bold: true,
        color: resolveSchemeSlot(C, tblSpec.headerColor, C.accent3),
        fill: { color: C.background1 },
        align: ci === 0 ? "left" : tblSpec.align?.[ci] || "right",
        valign: "middle",
        border: [
          { type: "none" },
          { type: "none" },
          { type: "solid", color: C.text1, pt: 0.75 },
          { type: "none" },
        ],
      },
    }))
  );

  rows.forEach((r, ri) => {
    const isLast = ri === rows.length - 1;
    const isTotal = Boolean(tblSpec.highlightLastRow && isLast);
    tblData.push(
      r.map((cell, ci) => {
        const cellObj = typeof cell === "object" && cell !== null ? cell : { text: String(cell ?? "") };
        const txt = String(cellObj.text ?? "");
        let color = resolveSchemeSlot(C, cellObj.color, C.text1);
        if (!cellObj.color) {
          if (txt.includes("▲")) color = C.accent5;
          else if (txt.includes("▼")) color = C.accent6;
        }
        return {
          text: txt,
          options: {
            fontFace: FONT_MINOR,
            fontSize: tblSpec.bodyFontSize || 16,
            bold: isTotal || Boolean(cellObj.bold) || ci === 0,
            color,
            fill: { color: isTotal ? C.background2 : C.background1 },
            align: cellObj.align || (ci === 0 ? "left" : tblSpec.align?.[ci] || "right"),
            valign: "middle",
            border: [
              isTotal ? { type: "solid", color: C.text1, pt: 0.75 } : { type: "none" },
              { type: "none" },
              { type: "solid", color: isLast ? C.text1 : C.accent4, pt: isLast ? 0.75 : 0.5 },
              { type: "none" },
            ],
          },
        };
      })
    );
  });

  const colW =
    Array.isArray(tblSpec.colW) && tblSpec.colW.length === headers.length
      ? tblSpec.colW
      : headers.map(() => Number((rect.w / Math.max(1, headers.length)).toFixed(3)));

  slide.addTable(tblData, {
    x: rect.x,
    y: rect.y,
    w: rect.w,
    colW,
    rowH,
    margin: [4.3, 5.8, 4.3, 5.8], // pt -> 0.06in / 0.08in (verified by polish_ooxml.py)
  });
}

async function compileDeck(specPath, outPath, cliOpts = {}) {
  const spec = JSON.parse(fs.readFileSync(specPath, "utf8"));
  const styleId = cliOpts.styleOverride || spec.style_id;
  if (!styleId) {
    throw new Error("deck_spec.json must specify 'style_id' (e.g. 'S08', 'S02-A', 'S09', 'S07', 'A01').");
  }
  const baseStyle = getStyleById(styleId);
  const meta = spec.meta || {};
  const deckOpts = spec.options || {};
  const specFonts = spec.fonts || meta.fonts || {};
  const style = {
    ...baseStyle,
    headFontFace: specFonts.headFontFace || baseStyle.headFontFace,
    bodyFontFace: specFonts.bodyFontFace || baseStyle.bodyFontFace,
  };
  const isArt = style.deck_mode === "visual_art";

  const coverTone = cliOpts.coverToneOverride || meta.coverTone || deckOpts.coverTone || style.cover_tone;

  let pres, C, theme, grammar;
  if (isArt) {
    const res = createArtPresentation({
      title: meta.title || "艺术视觉模板_v1",
      subject: meta.subject || "",
      author: meta.author || "",
      footerText: meta.footerText || "艺术策展与品牌提案 · 2026",
      showDisclaimer: Boolean(meta.showDisclaimer),
      theme: style,
      renderEngine: style.render_engine,
    });
    ({ pres, C, theme } = res);
    grammar = style.grammar;
  } else {
    let inferredTocRows = 3;
    for (const sc of spec.slides || []) {
      const phs = sc.placeholders || {};
      for (const phName of Object.keys(phs)) {
        const m = /^PH_目录(?:序号|条目|页码)_(\d+)$/.exec(phName);
        if (m) {
          const idx = Number(m[1]);
          if (idx > inferredTocRows) inferredTocRows = idx;
        }
      }
    }
    const resolvedTocRows =
      meta.tocRows !== undefined ? Number(meta.tocRows) : Math.max(3, Math.min(5, inferredTocRows));
    const res = createGridPresentation({
      title: meta.title || "商业汇报模板_v1",
      subject: meta.subject || "",
      author: meta.author || "",
      company: meta.company || "",
      footerText: meta.footerText || "年度经营总结 · 2026",
      coverBrow: meta.coverBrow || "2026 / 年度经营报告",
      showDisclaimer: Boolean(meta.showDisclaimer),
      tocRows: resolvedTocRows,
      styleId: style.style_id,
      grammar: cliOpts.grammarOverride || spec.grammar || style.grammar,
      theme: style,
      coverTone,
    });
    ({ pres, C, theme, grammar } = res);
  }

  const pol = resolvePolaritySlots(C, theme, coverTone);
  const chartCounter = { idx: 0, specs: {} };

  for (let i = 0; i < (spec.slides || []).length; i++) {
    const sc = spec.slides[i];
    const rawLayoutId = sc.layout_id || sc.layout;
    if (!rawLayoutId) {
      throw new Error(`Slide #${i + 1} missing required 'layout_id'.`);
    }
    const layoutId = resolveLayoutVariant(rawLayoutId, sc.variant);
    const masterName = resolveMasterName(layoutId, isArt);
    const slide = pres.addSlide({ masterName });

    if (sc.artBackground) {
      addArtBackground(slide, sc.artBackground);
    }

    // Optional image slot (primarily for L20_图文并排展示)
    if (sc.image) {
      const imgCfg = typeof sc.image === "string" ? { path: sc.image } : sc.image;
      if (imgCfg && imgCfg.path) {
        const defRect =
          grammar === "swiss_editorial"
            ? { ...span(1, 6), y: 2.4, h: 4.15 }
            : { x: 0.72, y: 2.16, w: 6.14, h: 4.34 };
        addArtImage(slide, {
          path: imgCfg.path,
          x: imgCfg.x ?? defRect.x,
          y: imgCfg.y ?? defRect.y,
          w: imgCfg.w ?? defRect.w,
          h: imgCfg.h ?? defRect.h,
          objectName: imgCfg.name || "IMG_配图",
        });
      }
    }

    // Populate semantic PH_* placeholders
    const phs = sc.placeholders || {};
    for (const [phName, phVal] of Object.entries(phs)) {
      slide.addText(normalizePlaceholderValue(phVal, C, pres), { placeholder: phName });
    }

    // Native charts
    if (Array.isArray(sc.charts)) {
      sc.charts.forEach((chSpec, idx) => {
        renderChartOnSlide(slide, pres, theme, grammar, layoutId, chSpec, idx, chartCounter);
      });
    }

    // Native three-line tables
    if (Array.isArray(sc.tables)) {
      sc.tables.forEach((tblSpec) => {
        renderTableOnSlide(slide, pres, theme, grammar, tblSpec);
      });
    }

    // Native vector logic/consulting diagram atoms (L13)
    if (Array.isArray(sc.diagrams)) {
      sc.diagrams.forEach((diag) => {
        const fn = DIAGRAM_HANDLERS[diag.atom];
        if (!fn) {
          throw new Error(`Slide #${i + 1}: unknown diagram atom '${diag.atom}'. Allowed: ${Object.keys(DIAGRAM_HANDLERS).join(", ")}`);
        }
        fn(slide, pres, diag.data || {});
      });
    }

    // Native <a:custGeom> pure-fill Tabler vector icons
    if (Array.isArray(sc.icons)) {
      sc.icons.forEach((ic) => {
        addIcon(slide, pres, ic.name, {
          x: ic.x,
          y: ic.y,
          size: ic.size || 0.36,
          color: resolveSchemeSlot(C, ic.colorSlot, C.accent2),
          badgeBg: ic.badgeBg || ic.bgSlot ? resolveSchemeSlot(C, ic.badgeBg || ic.bgSlot, C.background2) : null,
          badgeShape: ic.badgeShape || "square",
        });
      });
    }

    // Optional surface extras (progress bars, capsule badges, art images)
    if (Array.isArray(sc.extras)) {
      sc.extras.forEach((ex, idx) => {
        if (ex.kind === "progress_bar") {
          drawProgressBarOnSlide(slide, pres, {
            namePrefix: ex.name || `BAR_${i + 1}_${idx + 1}`,
            x: ex.x,
            y: ex.y,
            w: ex.w,
            h: ex.h || 0.1,
            ratio: ex.ratio,
            trackSlot: resolveSchemeSlot(C, ex.trackSlot, C.accent4),
            fillSlot: resolveSchemeSlot(C, ex.fillSlot, C.accent1),
          });
        } else if (ex.kind === "capsule_badge") {
          drawCapsuleBadgeOnSlide(slide, pres, {
            name: ex.name || `FIX_胶囊_${i + 1}_${idx + 1}`,
            x: ex.x,
            y: ex.y,
            w: ex.w,
            h: ex.h || 0.3,
            text: ex.text || "",
            fillSlot: resolveSchemeSlot(C, ex.fillSlot, C.accent1),
            textSlot: resolveSchemeSlot(C, ex.textSlot, pol.isDark ? C.background1 : C.background1),
            fontSize: ex.fontSize || 12,
          });
        } else if (ex.kind === "bento_card") {
          drawBentoCardOnSlide(slide, pres, {
            name: ex.name || `DECO_BENTO_附加卡_${idx + 1}`,
            x: ex.x,
            y: ex.y,
            w: ex.w,
            h: ex.h,
            fillSlot: resolveSchemeSlot(C, ex.fillSlot, C.background2),
            borderSlot: resolveSchemeSlot(C, ex.borderSlot, C.accent4),
          });
        } else if (ex.kind === "pastel_card") {
          drawPastelCardOnSlide(slide, pres, {
            name: ex.name || `DECO_PASTEL_附加卡_${idx + 1}`,
            x: ex.x,
            y: ex.y,
            w: ex.w,
            h: ex.h,
            fillSlot: resolveSchemeSlot(C, ex.fillSlot, C.background2),
            borderSlot: resolveSchemeSlot(C, ex.borderSlot, C.accent4),
          });
        } else if (ex.kind === "brutalist_card") {
          drawBrutalistCardOnSlide(slide, pres, {
            namePrefix: ex.name || `附加框_${idx + 1}`,
            x: ex.x,
            y: ex.y,
            w: ex.w,
            h: ex.h,
            fillSlot: resolveSchemeSlot(C, ex.fillSlot, C.background2),
            borderSlot: resolveSchemeSlot(C, ex.borderSlot, pol.brutalBorder),
            shadowSlot: resolveSchemeSlot(C, ex.shadowSlot, pol.brutalShadow),
          });
        } else if (ex.kind === "art_image" && ex.path) {
          addArtImage(slide, {
            path: ex.path,
            x: ex.x,
            y: ex.y,
            w: ex.w,
            h: ex.h,
            objectName: ex.name || `ART_作品图_${idx + 1}`,
          });
        }
      });
    }

    // Optional Layer-2 textless cute illustration / mascot sticker overlay (100% movable/replaceable <p:pic>)
    const stickerInput = sc.sticker || sc.mascot;
    if (stickerInput) {
      const STICKER_SLOTS = {
        cover_right: { x: 9.26, y: 1.05, w: 3.0, h: 3.45 },
        top_right: { x: 11.42, y: 0.42, w: 1.32, h: 1.32 },
        section_right: { x: 10.15, y: 4.35, w: 2.25, h: 2.05 },
        closing_right: { x: 9.2, y: 1.2, w: 3.1, h: 3.4 },
      };
      const stickers = Array.isArray(stickerInput) ? stickerInput : [stickerInput];
      const specDir = path.dirname(path.resolve(specPath));
      const fluentDir = path.resolve(__dirname, "..", "assets", "fluent_stickers");
      stickers.forEach((rawSt, stIdx) => {
        if (!rawSt) return;
        const st = typeof rawSt === "string" ? { path: rawSt } : rawSt;
        const rawRef = st.fluent ? `fluent:${st.fluent}` : st.path;
        if (!rawRef) return;

        let resolvedImg;
        let fluentSlug = null;
        if (rawRef.startsWith("fluent:")) {
          fluentSlug = rawRef.slice("fluent:".length).trim();
          if (!/^[a-z0-9_]+$/.test(fluentSlug)) {
            throw new Error(`Slide #${i + 1} invalid fluent sticker slug: '${fluentSlug}'`);
          }
          resolvedImg = path.join(fluentDir, `${fluentSlug}.png`);
        } else {
          resolvedImg = path.isAbsolute(rawRef) ? rawRef : path.resolve(specDir, rawRef);
        }

        if (!fs.existsSync(resolvedImg)) {
          throw new Error(`Slide #${i + 1} sticker image not found: ${resolvedImg}`);
        }
        const defaultSlot =
          layoutId === "L01"
            ? "cover_right"
            : layoutId === "L03"
            ? "section_right"
            : layoutId === "L10"
            ? "closing_right"
            : "top_right";
        const box = STICKER_SLOTS[st.slot || defaultSlot] || STICKER_SLOTS.top_right;
        const x = st.x !== undefined ? st.x : box.x;
        const y = st.y !== undefined ? st.y : box.y;
        const w = st.w !== undefined ? st.w : box.w;
        const h = st.h !== undefined ? st.h : box.h;
        const defaultName = fluentSlug
          ? `IMG_可爱贴纸_FLUENT_${fluentSlug}`
          : stIdx === 0
          ? "IMG_可爱贴纸"
          : `IMG_可爱贴纸_${stIdx + 1}`;
        slide.addImage({
          path: resolvedImg,
          x,
          y,
          w,
          h,
          sizing: { type: st.sizing || "contain", w, h },
          objectName: st.name || defaultName,
          altText: st.altText || (fluentSlug ? `Fluent Emoji 3D 透明贴纸 (${fluentSlug})` : "无字可爱插画贴纸（可自由移动、缩放或替换）"),
        });
      });
    }

    const includeNotes = spec.includeNotes !== false && spec.include_notes !== false;
    if (sc.notes) {
      addSlideNotes(slide, sc.notes);
    } else if (includeNotes) {
      const extractPlain = (val) => {
        if (!val) return "";
        if (typeof val === "string") return val.trim();
        if (Array.isArray(val)) return val.map(extractPlain).filter(Boolean).join("").trim();
        if (typeof val === "object" && typeof val.text === "string") return val.text.trim();
        return "";
      };
      const phTitle = extractPlain(phs["PH_标题"] || phs["PH_主标题"] || phs["PH_章节标题"]);
      const slideLabel = (phTitle || sc.title || sc.secTitle || layoutId).replace(/\s+/g, " ").slice(0, 40);
      addSlideNotes(slide, {
        script: `围绕本页核心主题「${slideLabel}」展开 1–2 句结论式汇报说明（示例占位，请替换为实际讲稿）。`,
        editTip: "直接点击占位符修改文字；图表/表格可右键「编辑数据」更新数值；可在「设计 → 变体」一键换色换字。",
      });
    }
  }

  fs.mkdirSync(path.dirname(path.resolve(outPath)), { recursive: true });
  await pres.writeFile({ fileName: outPath });

  const themePayload = {
    name: style.name,
    headFontFace: style.headFontFace,
    bodyFontFace: style.bodyFontFace,
    colors: style.colors,
  };
  if (cliOpts.themeOut) {
    fs.writeFileSync(cliOpts.themeOut, JSON.stringify(themePayload, null, 2), "utf8");
  }
  if (cliOpts.chartSpecsOut) {
    fs.writeFileSync(cliOpts.chartSpecsOut, JSON.stringify(chartCounter.specs, null, 2), "utf8");
  }

  console.log(
    `Compiled ${spec.slides.length} slides -> ${outPath} (style=${style.style_id}/${style.name}, grammar=${grammar})`
  );

  if (cliOpts.polish) {
    const skillRoot = path.resolve(__dirname, "..");
    const venvPy = path.join(skillRoot, ".venv", "bin", "python");
    const pyBin = fs.existsSync(venvPy) ? venvPy : "python3";
    const polishScript = path.join(__dirname, "polish_ooxml.py");
    const tmpTheme = path.join(os.tmpdir(), `compile_theme_${process.pid}_${Date.now()}.json`);
    const tmpCharts = path.join(os.tmpdir(), `compile_charts_${process.pid}_${Date.now()}.json`);
    fs.writeFileSync(tmpTheme, JSON.stringify(themePayload), "utf8");
    const hasChartSpecs = Object.keys(chartCounter.specs).length > 0;
    if (hasChartSpecs) fs.writeFileSync(tmpCharts, JSON.stringify(chartCounter.specs), "utf8");
    try {
      const pArgs = [polishScript, outPath];
      if (hasChartSpecs) pArgs.push(tmpCharts);
      pArgs.push("--theme", tmpTheme);
      const enableBentoEffects =
        (grammar === "keynote_bento" || grammar === "soft_pastel") &&
        !cliOpts.noBentoEffects &&
        deckOpts.bentoEffects !== false;
      if (enableBentoEffects) pArgs.push("--bento-effects");
      const transition = cliOpts.transition || deckOpts.transition || "none";
      const animate = cliOpts.animate || deckOpts.animate || "none";
      const animateTrigger = cliOpts.animateTrigger || deckOpts.animateTrigger || "auto";
      const reg = loadStylesRegistry();
      const grammarMeta = (reg && reg.grammars && reg.grammars[grammar]) || {};
      const mPreset = grammarMeta.motion_preset || {};
      const motionPersonality =
        cliOpts.motionPersonality || deckOpts.motionPersonality || grammarMeta.motion_personality || "none";
      const resolvedTransition =
        transition === "auto" ? (mPreset.transition || "auto") : transition;
      if ((resolvedTransition && resolvedTransition !== "none") || (animate && animate !== "none")) {
        if (motionPersonality && motionPersonality !== "none") {
          pArgs.push("--motion-personality", motionPersonality);
        }
      }
      if (resolvedTransition && resolvedTransition !== "none") {
        pArgs.push("--transition", resolvedTransition);
        if (transition === "auto") {
          if (mPreset.transition_speed) pArgs.push("--transition-speed", String(mPreset.transition_speed));
          if (mPreset.transition_ms) pArgs.push("--transition-ms", String(mPreset.transition_ms));
        }
      }
      if (animate && animate !== "none") {
        pArgs.push("--animate", animate);
        if (animateTrigger && animateTrigger !== "auto") {
          pArgs.push("--animate-trigger", animateTrigger);
        }
        if (mPreset.animate_dur_ms) pArgs.push("--animate-dur-ms", String(mPreset.animate_dur_ms));
        if (mPreset.animate_stagger_ms) pArgs.push("--animate-stagger-ms", String(mPreset.animate_stagger_ms));
        if (mPreset.max_stagger_total_ms) pArgs.push("--animate-max-total-ms", String(mPreset.max_stagger_total_ms));
        if (cliOpts.animateIncludeCover || deckOpts.animateIncludeCover) {
          pArgs.push("--animate-include-cover");
        }
      }
      execFileSync(pyBin, pArgs, { stdio: "inherit" });
    } finally {
      if (fs.existsSync(tmpTheme)) fs.unlinkSync(tmpTheme);
      if (fs.existsSync(tmpCharts)) fs.unlinkSync(tmpCharts);
    }
  }
}

function parseArgs(argv) {
  const pos = [];
  const opts = { polish: false };
  for (let i = 0; i < argv.length; i++) {
    const a = argv[i];
    if (a === "--style") opts.styleOverride = argv[++i];
    else if (a === "--grammar") opts.grammarOverride = argv[++i];
    else if (a === "--cover-tone") opts.coverToneOverride = argv[++i];
    else if (a === "--out" || a === "-o") opts.outOverride = argv[++i];
    else if (a === "--polish") opts.polish = true;
    else if (a === "--no-bento-effects") opts.noBentoEffects = true;
    else if (a === "--transition") opts.transition = argv[++i];
    else if (a === "--animate") opts.animate = argv[++i];
    else if (a === "--animate-trigger") opts.animateTrigger = argv[++i];
    else if (a === "--motion-personality") opts.motionPersonality = argv[++i];
    else if (a === "--animate-include-cover") opts.animateIncludeCover = true;
    else if (a === "--theme-out") opts.themeOut = argv[++i];
    else if (a === "--chart-specs-out") opts.chartSpecsOut = argv[++i];
    else pos.push(a);
  }
  return { specPath: pos[0], outPath: opts.outOverride || pos[1], opts };
}

if (require.main === module) {
  const { specPath, outPath, opts } = parseArgs(process.argv.slice(2));
  if (!specPath || !outPath) {
    console.error(
      "Usage: node compile_deck.js <deck_spec.json> <out.pptx> [--style S08] [--polish] [--transition morph] [--animate fade_in]"
    );
    process.exit(2);
  }
  compileDeck(specPath, outPath, opts).catch((err) => {
    console.error(`Error: ${err.message}`);
    process.exit(1);
  });
}

module.exports = { compileDeck };
