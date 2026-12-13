/**
 * Multi-Grammar Commercial Slide Masters (L01-L13) for commercial-pptx-studio.
 *
 * Implements three visually distinct commercial architectures sharing the exact same
 * canonical layout names (L01_封面 .. L13_逻辑图解) and PH_* placeholder contract:
 *   1. `keynote_bento`    (S05, S05-L, S06, S08): Rounded lt2 Bento cards, 0.75pt strokes,
 *                         accent top strips, asymmetric KPI cards, zero Swiss hairline boxiness.
 *   2. `brutalist_poster` (S09, S10, S11): Shared 2.5pt bold frames + 45deg solid hard offset
 *                         shadows + bold primary/Memphis geometric accent blocks.
 *   3. `tech_hud`         (S07): Dark telemetry panels, 4-corner L-brackets, precision ruler ticks.
 *
 * All layouts are 100% schemeClr, 100% polarity-invariant (light & dark themes), and omit
 * unbound PH_图表/PH_表格 overlays per V12 native chart/table editability redlines.
 */

const {
  resolvePolaritySlots,
  bentoCardMasterObj,
  bentoAccentBarMasterObj,
  pastelCardMasterObj,
  pastelPillAccentMasterObj,
  pastelDotMasterObj,
  pastelTapeMasterObj,
  brutalistHardShadowCardMasterObjs,
  brutalistColorBandMasterObj,
  hudPanelMasterObjs,
  hudCornerBracketsMasterObjs,
  hudTelemetryRuleMasterObjs,
} = require("./surface_primitives.js");

const FONT_MAJOR = "+mj-lt";
const FONT_MINOR = "+mn-lt";

function defineGrammarMasters(pres, C, opts) {
  const {
    LAYOUTS,
    grammar,
    resolvedTheme,
    coverTone,
    footerText,
    coverBrow,
    showDisclaimer,
    disclaimerText,
    tocRows,
  } = opts;

  const pol = resolvePolaritySlots(C, resolvedTheme, coverTone);
  const isBento = grammar === "keynote_bento";
  const isPastel = grammar === "soft_pastel";
  const isBrutal = grammar === "brutalist_poster";
  const isHud = grammar === "tech_hud";

  // Helper: build a styled surface container matching the active grammar
  const card = (namePrefix, x, y, w, h, extra = {}) => {
    if (isBento) {
      return [
        bentoCardMasterObj(C, {
          name: `DECO_BENTO_${namePrefix}`,
          x,
          y,
          w,
          h,
          fillSlot: extra.fillSlot || pol.cardBg,
          borderSlot: extra.borderSlot || pol.hairline,
          borderPt: extra.borderPt || 0.75,
          rectRadius: extra.rectRadius || 0.12,
        }),
      ];
    }
    if (isPastel) {
      return [
        pastelCardMasterObj(C, {
          name: `DECO_PASTEL_${namePrefix}`,
          x,
          y,
          w,
          h,
          fillSlot: extra.fillSlot || pol.cardBg,
          borderSlot: extra.borderSlot || pol.hairline,
          borderPt: extra.borderPt || 1.0,
          rectRadius: extra.rectRadius || 0.24,
        }),
      ];
    }
    if (isBrutal) {
      return brutalistHardShadowCardMasterObjs(C, {
        namePrefix,
        x,
        y,
        w,
        h,
        offsetX: extra.offsetX || 0.08,
        offsetY: extra.offsetY || 0.08,
        fillSlot: extra.fillSlot || pol.cardBg,
        borderSlot: extra.borderSlot || pol.brutalBorder,
        shadowSlot: extra.shadowSlot || pol.brutalShadow,
        borderPt: 2.5,
      });
    }
    // tech_hud
    return hudPanelMasterObjs(C, {
      namePrefix,
      x,
      y,
      w,
      h,
      fillSlot: extra.fillSlot || pol.cardBg,
      borderSlot: extra.borderSlot || pol.hairline,
      bracketSlot: extra.bracketSlot || C.accent1,
      withBrackets: extra.withBrackets !== false,
    });
  };

  // Common slide chrome (header eyebrow + footer + slideNumber) tailored to grammar
  const contentChrome = () => {
    const objs = [];
    if (isBrutal) {
      objs.push(
        brutalistColorBandMasterObj(C, {
          name: "DECO_短块_页眉标",
          x: 0.58,
          y: 0.44,
          w: 0.14,
          h: 0.28,
          fillSlot: C.accent2,
        })
      );
    } else if (isHud) {
      objs.push(
        ...hudTelemetryRuleMasterObjs(C, {
          namePrefix: "页眉标尺",
          x: 0.58,
          y: 0.84,
          w: 12.17,
          ticks: 12,
          strokeSlot: pol.hairline,
        })
      );
    } else if (isBento) {
      objs.push(
        bentoAccentBarMasterObj(C, {
          name: "DECO_短块_页眉标",
          x: 0.58,
          y: 0.48,
          w: 0.24,
          h: 0.06,
          fillSlot: C.accent2,
        })
      );
    } else if (isPastel) {
      objs.push(
        pastelPillAccentMasterObj(C, {
          name: "DECO_PILL_页眉胶囊",
          x: 0.58,
          y: 0.46,
          w: 0.36,
          h: 0.14,
          fillSlot: C.accent2,
        }),
        pastelDotMasterObj(C, {
          name: "DECO_节点_页眉圆点",
          x: 1.0,
          y: 0.47,
          size: 0.12,
          fillSlot: C.accent1,
        })
      );
    }

    objs.push({
      placeholder: {
        options: {
          name: "PH_眉标",
          type: "body",
          x: isPastel ? 1.22 : isBento ? 0.92 : isBrutal ? 0.82 : 0.58,
          y: 0.42,
          w: 7.5,
          h: 0.3,
          fontFace: FONT_MINOR,
          fontSize: 12,
          bold: true,
          charSpacing: 1.5,
          color: isHud ? C.accent1 : pol.muted,
          align: "left",
          valign: "top",
          margin: 0,
        },
        text: "00 / 章节名",
      },
    });

    // Footer separator & label
    objs.push({
      line: {
        objectName: "DECO_页脚线",
        x: 0.58,
        y: 6.9,
        w: 12.17,
        h: 0,
        line: { color: isBrutal ? pol.brutalBorder : pol.hairline, width: isBrutal ? 1.5 : 0.5 },
      },
    });
    objs.push({
      text: {
        text: footerText,
        options: {
          objectName: "DECO_页脚文字",
          x: 0.58,
          y: 6.98,
          w: 6.4,
          h: 0.26,
          fontFace: FONT_MINOR,
          fontSize: 12,
          charSpacing: 0.3,
          color: pol.muted,
          align: "left",
          valign: "middle",
          margin: 0,
        },
      },
    });
    if (showDisclaimer) {
      objs.push({
        text: {
          text: disclaimerText,
          options: {
            objectName: "DECO_示例标注",
            x: 8.4,
            y: 6.98,
            w: 3.1,
            h: 0.26,
            fontFace: FONT_MINOR,
            fontSize: 12,
            color: pol.muted,
            align: "right",
            valign: "middle",
            margin: 0,
          },
        },
      });
    }
    return objs;
  };

  const slideNum = {
    x: 11.75,
    y: 6.98,
    w: 1.0,
    h: 0.26,
    fontFace: FONT_MINOR,
    fontSize: 12,
    bold: isBrutal || isHud,
    color: pol.ink,
    align: "right",
    valign: "middle",
  };

  const contentTitlePh = (w = 10.6) => ({
    placeholder: {
      options: {
        name: "PH_标题",
        type: "title",
        x: 0.58,
        y: 0.92,
        w,
        h: 0.92,
        fontFace: FONT_MAJOR,
        fontSize: 30,
        bold: true,
        color: pol.ink,
        align: "left",
        valign: "top",
        lineSpacingMultiple: 1.15,
        margin: 0,
      },
      text: "此处填写核心结论式主标题",
    },
  });

  // ==========================================================================
  // L01_封面 — Asymmetric Hero Cover adapted per grammar & polarity
  // ==========================================================================
  const l01Bg = isBrutal ? pol.pageBg : pol.heroBg;
  const l01Ink = isBrutal ? pol.ink : pol.heroInk;
  const l01Muted = isBrutal ? pol.muted : pol.heroMuted;
  const l01Objs = [];

  if (isBento) {
    l01Objs.push(
      ...card("封面主卡", 0.58, 0.56, 7.9, 6.18, {
        fillSlot: pol.heroCardBg,
        borderSlot: pol.hairline,
        rectRadius: 0.16,
      }),
      ...card("封面右卡", 8.76, 0.56, 4.0, 6.18, {
        fillSlot: pol.heroSideCardBg,
        borderSlot: pol.hairline,
        rectRadius: 0.16,
      }),
      bentoAccentBarMasterObj(C, {
        name: "DECO_短块_封面顶标",
        x: 1.02,
        y: 2.38,
        w: 0.72,
        h: 0.08,
        fillSlot: C.accent2,
      })
    );
    if (pol.coverTone === "light") {
      l01Objs.push({
        line: {
          objectName: "DECO_封面右卡分割线",
          x: 9.18,
          y: 4.92,
          w: 3.16,
          h: 0,
          line: { color: pol.hairline, width: 0.75 },
        },
      });
    }
  } else if (isPastel) {
    l01Objs.push(
      ...card("封面主卡", 0.58, 0.56, 7.9, 6.18, {
        fillSlot: pol.heroCardBg,
        borderSlot: pol.hairline,
        rectRadius: 0.26,
      }),
      ...card("封面右卡", 8.76, 0.56, 4.0, 6.18, {
        fillSlot: pol.pageBg,
        borderSlot: pol.hairline,
        rectRadius: 0.26,
      }),
      pastelTapeMasterObj(C, {
        name: "DECO_TAPE_封面胶带",
        x: 10.12,
        y: 0.46,
        w: 1.28,
        h: 0.2,
        fillSlot: C.accent4,
      }),
      pastelPillAccentMasterObj(C, {
        name: "DECO_PILL_封面胶囊",
        x: 1.02,
        y: 2.34,
        w: 0.72,
        h: 0.14,
        fillSlot: C.accent2,
      }),
      pastelDotMasterObj(C, {
        name: "DECO_节点_封面圆点",
        x: 1.84,
        y: 2.35,
        size: 0.12,
        fillSlot: C.accent1,
      }),
      {
        line: {
          objectName: "DECO_封面右卡分割线",
          x: 9.18,
          y: 4.92,
          w: 3.16,
          h: 0,
          line: { color: pol.hairline, width: 0.75 },
        },
      }
    );
  } else if (isBrutal) {
    l01Objs.push(
      brutalistColorBandMasterObj(C, {
        name: "DECO_构成主块_封面右带",
        x: 9.1,
        y: 0.52,
        w: 3.66,
        h: 4.0,
        fillSlot: C.accent2,
      }),
      ...card("封面主框", 0.58, 0.52, 8.18, 6.1, {
        fillSlot: pol.pageBg,
        offsetX: 0.1,
        offsetY: 0.1,
      }),
      ...card("封面信息卡", 9.1, 4.82, 3.66, 1.8, {
        fillSlot: pol.cardBg,
        offsetX: 0.1,
        offsetY: 0.1,
      })
    );
  } else {
    // tech_hud
    l01Objs.push(
      ...hudCornerBracketsMasterObjs(C, {
        namePrefix: "封面外框",
        x: 0.48,
        y: 0.48,
        w: 12.37,
        h: 6.26,
        arm: 0.28,
        strokeSlot: C.accent1,
        widthPt: 1.5,
      }),
      ...hudPanelMasterObjs(C, {
        namePrefix: "封面右面板",
        x: 9.0,
        y: 0.84,
        w: 3.55,
        h: 5.56,
        bracketSlot: C.accent1,
      }),
      bentoAccentBarMasterObj(C, {
        name: "DECO_短块_HUD顶标",
        x: 1.02,
        y: 2.38,
        w: 0.72,
        h: 0.08,
        fillSlot: C.accent2,
      }),
      ...hudTelemetryRuleMasterObjs(C, {
        namePrefix: "封面底尺",
        x: 0.88,
        y: 6.28,
        w: 7.75,
        ticks: 10,
        strokeSlot: C.accent4,
      })
    );
  }

  l01Objs.push(
    {
      placeholder: {
        options: {
          name: "PH_眉标",
          type: "body",
          x: 1.02,
          y: 0.96,
          w: 7.1,
          h: 0.34,
          fontFace: FONT_MINOR,
          fontSize: 12,
          bold: true,
          charSpacing: 1.8,
          color: isHud ? C.accent1 : isBrutal ? C.accent2 : l01Muted,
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
          x: 1.02,
          y: 2.68,
          w: 7.1,
          h: 2.0,
          fontFace: FONT_MAJOR,
          fontSize: 48,
          bold: true,
          color: l01Ink,
          align: "left",
          valign: "bottom",
          lineSpacingMultiple: 1.08,
          margin: 0,
        },
        text: "封面大标题",
      },
    },
    {
      placeholder: {
        options: {
          name: "PH_导语",
          type: "body",
          x: 1.02,
          y: 4.92,
          w: 7.0,
          h: 0.92,
          fontFace: FONT_MINOR,
          fontSize: 18,
          color: l01Muted,
          align: "left",
          valign: "top",
          lineSpacingMultiple: 1.4,
          margin: 0,
        },
        text: "副标题占位符",
      },
    },
    {
      placeholder: {
        options: {
          name: "PH_正文",
          type: "body",
          x: isBrutal ? 9.35 : 9.18,
          y: isBrutal ? 5.2 : 5.15,
          w: 3.16,
          h: 1.32,
          fontFace: FONT_MINOR,
          fontSize: 13,
          color: isBrutal ? pol.ink : l01Ink,
          align: "left",
          valign: "top",
          lineSpacingMultiple: 1.45,
          margin: 0,
        },
        text: "汇报元信息占位符",
      },
    }
  );
  pres.defineSlideMaster({
    title: LAYOUTS.L01,
    background: { color: l01Bg },
    objects: l01Objs,
  });

  // ==========================================================================
  // L02_目录 — Left intro card + Right stacked chapter cards (tocRows 2..5)
  // ==========================================================================
  const l02Objs = [
    ...contentChrome(),
    ...card("目录左卡", 0.58, 1.98, 4.12, 4.62),
    contentTitlePh(10.6),
    {
      placeholder: {
        options: {
          name: "PH_导语",
          type: "body",
          x: 0.86,
          y: 2.34,
          w: 3.56,
          h: 3.8,
          fontFace: FONT_MINOR,
          fontSize: 16,
          color: pol.muted,
          align: "left",
          valign: "top",
          lineSpacingMultiple: 1.5,
          margin: 0,
        },
        text: "汇报主线与结构导览",
      },
    },
  ];
  const rowGap = 0.2;
  const availH = 4.62;
  const rowH = Number(((availH - rowGap * (tocRows - 1)) / tocRows).toFixed(3));
  for (let i = 1; i <= tocRows; i++) {
    const ry = Number((1.98 + (i - 1) * (rowH + rowGap)).toFixed(3));
    l02Objs.push(
      ...card(`目录项_${i}`, 5.02, ry, 7.73, rowH),
      {
        placeholder: {
          options: {
            name: `PH_目录序号_${i}`,
            type: "body",
            x: 5.26,
            y: ry + 0.14,
            w: 0.9,
            h: rowH - 0.28,
            fontFace: FONT_MAJOR,
            fontSize: 28,
            bold: true,
            color: i === 1 ? C.accent2 : C.accent1,
            align: "left",
            valign: "middle",
            margin: 0,
          },
          text: `0${i}`,
        },
      },
      {
        placeholder: {
          options: {
            name: `PH_目录条目_${i}`,
            type: "body",
            x: 6.26,
            y: ry + 0.14,
            w: 5.1,
            h: rowH - 0.28,
            fontFace: FONT_MINOR,
            fontSize: 18,
            bold: true,
            color: pol.ink,
            align: "left",
            valign: "middle",
            margin: 0,
          },
          text: `第 ${i} 章核心议题`,
        },
      },
      {
        placeholder: {
          options: {
            name: `PH_目录页码_${i}`,
            type: "body",
            x: 11.48,
            y: ry + 0.14,
            w: 1.0,
            h: rowH - 0.28,
            fontFace: FONT_MINOR,
            fontSize: 14,
            bold: true,
            color: pol.muted,
            align: "right",
            valign: "middle",
            margin: 0,
          },
          text: `P0${i + 2}`,
        },
      }
    );
  }
  pres.defineSlideMaster({
    title: LAYOUTS.L02,
    background: { color: pol.pageBg },
    objects: l02Objs,
    slideNumber: slideNum,
  });

  // ==========================================================================
  // L03_章节过渡 — Monumental section number + framed title block
  // ==========================================================================
  const l03Objs = [
    ...contentChrome(),
    ...card("章节号卡", 0.58, 1.88, 4.42, 4.62),
    ...card("章节题卡", 5.32, 1.88, 7.43, 4.62, {
      fillSlot: isBrutal || isPastel ? pol.pageBg : pol.cardBg,
    }),
    ...(isPastel
      ? [
          pastelTapeMasterObj(C, {
            name: "DECO_TAPE_章节胶带",
            x: 2.18,
            y: 1.78,
            w: 1.2,
            h: 0.2,
            fillSlot: C.accent4,
          }),
        ]
      : []),
    {
      placeholder: {
        options: {
          name: "PH_KPI数字",
          type: "body",
          x: 0.86,
          y: 2.38,
          w: 3.86,
          h: 3.2,
          fontFace: FONT_MAJOR,
          fontSize: 132,
          bold: true,
          color: isBento || isHud ? C.accent1 : C.accent2,
          align: "left",
          valign: "middle",
          margin: 0,
        },
        text: "01",
      },
    },
    {
      placeholder: {
        options: {
          name: "PH_标题",
          type: "title",
          x: 5.72,
          y: 2.34,
          w: 6.65,
          h: 1.75,
          fontFace: FONT_MAJOR,
          fontSize: 44,
          bold: true,
          color: pol.ink,
          align: "left",
          valign: "top",
          lineSpacingMultiple: 1.12,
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
          x: 5.72,
          y: 4.35,
          w: 6.5,
          h: 1.45,
          fontFace: FONT_MINOR,
          fontSize: 18,
          color: pol.muted,
          align: "left",
          valign: "top",
          lineSpacingMultiple: 1.45,
          margin: 0,
        },
        text: "一句话章节核心结论",
      },
    },
  ];
  pres.defineSlideMaster({
    title: LAYOUTS.L03,
    background: { color: pol.pageBg },
    objects: l03Objs,
    slideNumber: slideNum,
  });

  // ==========================================================================
  // L04_核心KPI看板 — Asymmetric Left Hero KPI Card + Right 3 Sub-KPI Cards
  // ==========================================================================
  const l04Objs = [
    ...contentChrome(),
    contentTitlePh(10.6),
    ...card("主KPI卡", 0.58, 2.02, 6.22, 4.62),
    ...(isBento
      ? [
          bentoAccentBarMasterObj(C, {
            name: "DECO_短块_主KPI顶条",
            x: 0.92,
            y: 2.28,
            w: 0.8,
            h: 0.08,
            fillSlot: C.accent2,
          }),
        ]
      : isPastel
      ? [
          pastelPillAccentMasterObj(C, {
            name: "DECO_PILL_主KPI顶条",
            x: 0.92,
            y: 2.26,
            w: 0.64,
            h: 0.12,
            fillSlot: C.accent2,
          }),
          pastelDotMasterObj(C, {
            name: "DECO_节点_主KPI圆点",
            x: 1.66,
            y: 2.27,
            size: 0.1,
            fillSlot: C.accent1,
          }),
        ]
      : []),
    {
      placeholder: {
        options: {
          name: "PH_KPI标签",
          type: "body",
          x: 0.92,
          y: 2.52,
          w: 5.5,
          h: 0.34,
          fontFace: FONT_MINOR,
          fontSize: 15,
          bold: true,
          color: pol.muted,
          align: "left",
          valign: "top",
          margin: 0,
        },
        text: "核心北极星指标",
      },
    },
    {
      placeholder: {
        options: {
          name: "PH_KPI数字",
          type: "body",
          x: 0.92,
          y: 2.98,
          w: 5.54,
          h: 1.62,
          fontFace: FONT_MAJOR,
          fontSize: 80,
          bold: true,
          color: pol.ink,
          align: "left",
          valign: "middle",
          margin: 0,
        },
        text: "2.86亿",
      },
    },
    {
      placeholder: {
        options: {
          name: "PH_KPI同比",
          type: "body",
          x: 0.92,
          y: 4.66,
          w: 5.5,
          h: 0.38,
          fontFace: FONT_MINOR,
          fontSize: 15,
          bold: true,
          color: C.accent5,
          align: "left",
          valign: "middle",
          margin: 0,
        },
        text: "▲+18.4% YoY",
      },
    },
    {
      placeholder: {
        options: {
          name: "PH_导语",
          type: "body",
          x: 0.92,
          y: 5.22,
          w: 5.5,
          h: 1.15,
          fontFace: FONT_MINOR,
          fontSize: 15,
          color: pol.muted,
          align: "left",
          valign: "top",
          lineSpacingMultiple: 1.4,
          margin: 0,
        },
        text: "核心指标达成归因与质量定性结论",
      },
    },
  ];
  for (let i = 1; i <= 3; i++) {
    const cy = Number((2.02 + (i - 1) * 1.61).toFixed(3));
    const ch = 1.4;
    l04Objs.push(
      ...card(`副KPI卡_${i}`, 7.1, cy, 5.65, ch),
      {
        placeholder: {
          options: {
            name: `PH_KPI标签_${i}`,
            type: "body",
            x: 7.4,
            y: cy + 0.16,
            w: 3.1,
            h: 0.3,
            fontFace: FONT_MINOR,
            fontSize: 13,
            bold: true,
            color: pol.muted,
            align: "left",
            valign: "top",
            margin: 0,
          },
          text: `次级核心指标 ${i}`,
        },
      },
      {
        placeholder: {
          options: {
            name: `PH_KPI同比_${i}`,
            type: "body",
            x: 10.55,
            y: cy + 0.16,
            w: 1.92,
            h: 0.3,
            fontFace: FONT_MINOR,
            fontSize: 13,
            bold: true,
            color: C.accent5,
            align: "right",
            valign: "top",
            margin: 0,
          },
          text: "▲+12.0%",
        },
      },
      {
        placeholder: {
          options: {
            name: `PH_KPI数字_${i}`,
            type: "body",
            x: 7.4,
            y: cy + 0.5,
            w: 5.05,
            h: 0.78,
            fontFace: FONT_MAJOR,
            fontSize: 38,
            bold: true,
            color: pol.ink,
            align: "left",
            valign: "middle",
            margin: 0,
          },
          text: "106.7%",
        },
      }
    );
  }
  pres.defineSlideMaster({
    title: LAYOUTS.L04,
    background: { color: pol.pageBg },
    objects: l04Objs,
    slideNumber: slideNum,
  });

  // ==========================================================================
  // L05_单图解读 — Left KPI + Insights Card | Right Native Chart Card (NO PH_图表 overlay)
  // ==========================================================================
  pres.defineSlideMaster({
    title: LAYOUTS.L05,
    background: { color: pol.pageBg },
    objects: [
      ...contentChrome(),
      contentTitlePh(10.6),
      ...card("单图左卡", 0.58, 2.02, 4.18, 4.62),
      ...card("单图右卡", 5.06, 2.02, 7.69, 4.62, { fillSlot: isBrutal || isPastel ? pol.pageBg : pol.cardBg }),
      {
        placeholder: {
          options: {
            name: "PH_KPI数字",
            type: "body",
            x: 0.86,
            y: 2.26,
            w: 3.62,
            h: 0.88,
            fontFace: FONT_MAJOR,
            fontSize: 48,
            bold: true,
            color: C.accent2,
            align: "left",
            valign: "middle",
            margin: 0,
          },
          text: "106.7%",
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_KPI标签",
            type: "body",
            x: 0.86,
            y: 3.18,
            w: 3.62,
            h: 0.34,
            fontFace: FONT_MINOR,
            fontSize: 14,
            bold: true,
            color: pol.ink,
            align: "left",
            valign: "top",
            margin: 0,
          },
          text: "核心指标说明",
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_正文",
            type: "body",
            x: 0.86,
            y: 3.74,
            w: 3.62,
            h: 2.62,
            fontFace: FONT_MINOR,
            fontSize: 14,
            color: pol.muted,
            align: "left",
            valign: "top",
            lineSpacingMultiple: 1.45,
            margin: 0,
          },
          text: "图解关键洞察要点",
        },
      },
    ],
    slideNumber: slideNum,
  });

  // ==========================================================================
  // L06_双图对比 — Two Equal Framed Chart Cards (NO PH_图表_左/右 overlays)
  // ==========================================================================
  pres.defineSlideMaster({
    title: LAYOUTS.L06,
    background: { color: pol.pageBg },
    objects: [
      ...contentChrome(),
      contentTitlePh(10.6),
      ...card("双图左卡", 0.58, 2.02, 5.94, 4.62, { fillSlot: isBrutal || isPastel ? pol.pageBg : pol.cardBg }),
      ...card("双图右卡", 6.81, 2.02, 5.94, 4.62, { fillSlot: isBrutal || isPastel ? pol.pageBg : pol.cardBg }),
      {
        placeholder: {
          options: {
            name: "PH_KPI标签_左",
            type: "body",
            x: 0.84,
            y: 2.2,
            w: 5.42,
            h: 0.34,
            fontFace: FONT_MINOR,
            fontSize: 15,
            bold: true,
            color: pol.ink,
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
            name: "PH_正文_左",
            type: "body",
            x: 0.84,
            y: 6.08,
            w: 5.42,
            h: 0.42,
            fontFace: FONT_MINOR,
            fontSize: 13,
            color: pol.muted,
            align: "left",
            valign: "middle",
            margin: 0,
          },
          text: "左图一句话结论",
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_KPI标签_右",
            type: "body",
            x: 7.07,
            y: 2.2,
            w: 5.42,
            h: 0.34,
            fontFace: FONT_MINOR,
            fontSize: 15,
            bold: true,
            color: pol.ink,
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
            name: "PH_正文_右",
            type: "body",
            x: 7.07,
            y: 6.08,
            w: 5.42,
            h: 0.42,
            fontFace: FONT_MINOR,
            fontSize: 13,
            color: pol.muted,
            align: "left",
            valign: "middle",
            margin: 0,
          },
          text: "右图一句话结论",
        },
      },
    ],
    slideNumber: slideNum,
  });

  // ==========================================================================
  // L07_复盘归因矩阵 — 2x2 Framed Bento/Brutalist/HUD Quadrant Cards
  // ==========================================================================
  const l07Objs = [...contentChrome(), contentTitlePh(10.6)];
  const quads = [
    { q: "Q1", x: 0.58, y: 2.02 },
    { q: "Q2", x: 6.81, y: 2.02 },
    { q: "Q3", x: 0.58, y: 4.44 },
    { q: "Q4", x: 6.81, y: 4.44 },
  ];
  quads.forEach(({ q, x, y }) => {
    l07Objs.push(
      ...card(`矩阵_${q}`, x, y, 5.94, 2.2),
      {
        placeholder: {
          options: {
            name: `PH_KPI标签_${q}`,
            type: "body",
            x: x + 0.28,
            y: y + 0.2,
            w: 5.38,
            h: 0.38,
            fontFace: FONT_MINOR,
            fontSize: 16,
            bold: true,
            color: q === "Q1" ? C.accent2 : pol.ink,
            align: "left",
            valign: "top",
            margin: 0,
          },
          text: `${q} 维归因标签`,
        },
      },
      {
        placeholder: {
          options: {
            name: `PH_正文_${q}`,
            type: "body",
            x: x + 0.28,
            y: y + 0.68,
            w: 5.38,
            h: 1.34,
            fontFace: FONT_MINOR,
            fontSize: 14,
            color: pol.muted,
            align: "left",
            valign: "top",
            lineSpacingMultiple: 1.45,
            margin: 0,
          },
          text: "拆解说明与改进行动",
        },
      }
    );
  });
  pres.defineSlideMaster({
    title: LAYOUTS.L07,
    background: { color: pol.pageBg },
    objects: l07Objs,
    slideNumber: slideNum,
  });

  // ==========================================================================
  // L08_明年路线图 — 4 Quarterly Milestone Cards across 12 columns
  // ==========================================================================
  const l08Objs = [...contentChrome(), contentTitlePh(10.6)];
  for (let i = 1; i <= 4; i++) {
    const cx = Number((0.58 + (i - 1) * 3.11).toFixed(3));
    const cw = 2.86;
    l08Objs.push(
      ...card(`路线_${i}`, cx, 2.12, cw, 4.52),
      {
        placeholder: {
          options: {
            name: `PH_KPI标签_Q${i}`,
            type: "body",
            x: cx + 0.22,
            y: 2.34,
            w: cw - 0.44,
            h: 0.4,
            fontFace: FONT_MAJOR,
            fontSize: 22,
            bold: true,
            color: i === 4 ? C.accent2 : C.accent1,
            align: "left",
            valign: "top",
            margin: 0,
          },
          text: `Q${i}`,
        },
      },
      {
        placeholder: {
          options: {
            name: `PH_导语_Q${i}`,
            type: "body",
            x: cx + 0.22,
            y: 2.84,
            w: cw - 0.44,
            h: 0.48,
            fontFace: FONT_MINOR,
            fontSize: 15,
            bold: true,
            color: pol.ink,
            align: "left",
            valign: "top",
            margin: 0,
          },
          text: "阶段主题",
        },
      },
      {
        placeholder: {
          options: {
            name: `PH_正文_Q${i}`,
            type: "body",
            x: cx + 0.22,
            y: 3.44,
            w: cw - 0.44,
            h: 2.95,
            fontFace: FONT_MINOR,
            fontSize: 13,
            color: pol.muted,
            align: "left",
            valign: "top",
            lineSpacingMultiple: 1.48,
            margin: 0,
          },
          text: "关键里程碑与交付成果",
        },
      }
    );
  }
  pres.defineSlideMaster({
    title: LAYOUTS.L08,
    background: { color: pol.pageBg },
    objects: l08Objs,
    slideNumber: slideNum,
  });

  // ==========================================================================
  // L09_预算人手表格 — Left Summary Card | Right Native Table Frame (NO PH_表格 overlay)
  // ==========================================================================
  pres.defineSlideMaster({
    title: LAYOUTS.L09,
    background: { color: pol.pageBg },
    objects: [
      ...contentChrome(),
      contentTitlePh(10.6),
      ...card("表格左卡", 0.58, 2.02, 3.84, 4.62),
      ...card("表格右卡", 4.72, 2.02, 8.03, 4.62, { fillSlot: isBrutal || isPastel ? pol.pageBg : pol.cardBg }),
      {
        placeholder: {
          options: {
            name: "PH_KPI数字",
            type: "body",
            x: 0.84,
            y: 2.28,
            w: 3.32,
            h: 0.88,
            fontFace: FONT_MAJOR,
            fontSize: 44,
            bold: true,
            color: C.accent2,
            align: "left",
            valign: "middle",
            margin: 0,
          },
          text: "84万",
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_KPI标签",
            type: "body",
            x: 0.84,
            y: 3.22,
            w: 3.32,
            h: 0.36,
            fontFace: FONT_MINOR,
            fontSize: 15,
            bold: true,
            color: pol.ink,
            align: "left",
            valign: "top",
            margin: 0,
          },
          text: "预算/投入测算结论",
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_正文",
            type: "body",
            x: 0.84,
            y: 3.78,
            w: 3.32,
            h: 2.58,
            fontFace: FONT_MINOR,
            fontSize: 14,
            color: pol.muted,
            align: "left",
            valign: "top",
            lineSpacingMultiple: 1.48,
            margin: 0,
          },
          text: "投入产出与回报周期说明",
        },
      },
    ],
    slideNumber: slideNum,
  });

  // ==========================================================================
  // L10_封底 — Polarity-Invariant Closing Anchor
  // ==========================================================================
  const l10Objs = [];
  if (isBento) {
    l10Objs.push(
      ...card("封底主卡", 0.58, 0.56, 12.17, 6.18, {
        fillSlot: pol.heroCardBg,
        borderSlot: pol.hairline,
        rectRadius: 0.16,
      }),
      bentoAccentBarMasterObj(C, {
        name: "DECO_短块_封底标",
        x: 1.06,
        y: 4.58,
        w: 0.72,
        h: 0.08,
        fillSlot: C.accent2,
      })
    );
  } else if (isPastel) {
    l10Objs.push(
      ...card("封底主卡", 0.58, 0.56, 12.17, 6.18, {
        fillSlot: pol.heroCardBg,
        borderSlot: pol.hairline,
        rectRadius: 0.26,
      }),
      pastelPillAccentMasterObj(C, {
        name: "DECO_PILL_封底胶囊",
        x: 1.06,
        y: 4.56,
        w: 0.72,
        h: 0.14,
        fillSlot: C.accent2,
      }),
      pastelDotMasterObj(C, {
        name: "DECO_节点_封底圆点",
        x: 1.88,
        y: 4.57,
        size: 0.12,
        fillSlot: C.accent1,
      })
    );
  } else if (isBrutal) {
    l10Objs.push(
      ...card("封底主框", 0.58, 0.54, 12.17, 6.1, {
        fillSlot: pol.cardBg,
        offsetX: 0.1,
        offsetY: 0.1,
      }),
      brutalistColorBandMasterObj(C, {
        name: "DECO_构成主块_封底条",
        x: 1.06,
        y: 4.58,
        w: 1.2,
        h: 0.12,
        fillSlot: C.accent2,
      })
    );
  } else {
    l10Objs.push(
      ...hudCornerBracketsMasterObjs(C, {
        namePrefix: "封底外框",
        x: 0.52,
        y: 0.52,
        w: 12.29,
        h: 6.22,
        arm: 0.28,
        strokeSlot: C.accent1,
        widthPt: 1.5,
      })
    );
  }
  l10Objs.push(
    {
      placeholder: {
        options: {
          name: "PH_眉标",
          type: "body",
          x: 1.06,
          y: 0.98,
          w: 7.0,
          h: 0.34,
          fontFace: FONT_MINOR,
          fontSize: 12,
          bold: true,
          charSpacing: 1.8,
          color: isHud ? C.accent1 : l01Muted,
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
          x: 1.06,
          y: 2.68,
          w: 8.0,
          h: 1.72,
          fontFace: FONT_MAJOR,
          fontSize: 50,
          bold: true,
          color: l01Ink,
          align: "left",
          valign: "bottom",
          margin: 0,
        },
        text: "感谢聆听",
      },
    },
    {
      placeholder: {
        options: {
          name: "PH_导语",
          type: "body",
          x: 1.06,
          y: 4.86,
          w: 6.8,
          h: 0.92,
          fontFace: FONT_MINOR,
          fontSize: 18,
          color: l01Muted,
          align: "left",
          valign: "top",
          lineSpacingMultiple: 1.4,
          margin: 0,
        },
        text: "欢迎各位领导批评指正与交流讨论",
      },
    },
    {
      placeholder: {
        options: {
          name: "PH_正文",
          type: "body",
          x: 8.6,
          y: 5.18,
          w: 3.7,
          h: 1.15,
          fontFace: FONT_MINOR,
          fontSize: 13,
          color: l01Ink,
          align: "right",
          valign: "bottom",
          lineSpacingMultiple: 1.4,
          margin: 0,
        },
        text: "联系信息占位",
      },
    }
  );
  pres.defineSlideMaster({
    title: LAYOUTS.L10,
    background: { color: l01Bg },
    objects: l10Objs,
  });

  // ==========================================================================
  // L11_要点与引文 — Left Big Anchor Card + Right 5 Structured Points
  // ==========================================================================
  const l11Objs = [
    ...contentChrome(),
    contentTitlePh(10.6),
    ...card("要点左卡", 0.58, 2.02, 4.18, 4.62),
    ...card("要点右卡", 5.06, 2.02, 7.69, 4.62, { fillSlot: isBrutal || isPastel ? pol.pageBg : pol.cardBg }),
    {
      placeholder: {
        options: {
          name: "PH_KPI数字",
          type: "body",
          x: 0.86,
          y: 2.66,
          w: 3.62,
          h: 1.35,
          fontFace: FONT_MAJOR,
          fontSize: 64,
          bold: true,
          color: C.accent2,
          align: "left",
          valign: "middle",
          margin: 0,
        },
        text: "68%",
      },
    },
    {
      placeholder: {
        options: {
          name: "PH_KPI标签",
          type: "body",
          x: 0.86,
          y: 4.18,
          w: 3.62,
          h: 1.75,
          fontFace: FONT_MINOR,
          fontSize: 15,
          color: pol.muted,
          align: "left",
          valign: "top",
          lineSpacingMultiple: 1.45,
          margin: 0,
        },
        text: "关键锚点解读",
      },
    },
  ];
  for (let i = 1; i <= 5; i++) {
    const py = Number((2.24 + (i - 1) * 0.84).toFixed(3));
    l11Objs.push(
      {
        placeholder: {
          options: {
            name: `PH_要点指标_${i}`,
            type: "body",
            x: 5.34,
            y: py,
            w: 1.85,
            h: 0.68,
            fontFace: FONT_MINOR,
            fontSize: 14,
            bold: true,
            color: i === 1 ? C.accent2 : C.accent1,
            align: "left",
            valign: "middle",
            margin: 0,
          },
          text: `业务短标 ${i}`,
        },
      },
      {
        placeholder: {
          options: {
            name: `PH_要点正文_${i}`,
            type: "body",
            x: 7.3,
            y: py,
            w: 5.18,
            h: 0.68,
            fontFace: FONT_MINOR,
            fontSize: 14,
            color: pol.ink,
            align: "left",
            valign: "middle",
            margin: 0,
          },
          text: "结构化业务论证要点",
        },
      }
    );
  }
  pres.defineSlideMaster({
    title: LAYOUTS.L11,
    background: { color: pol.pageBg },
    objects: l11Objs,
    slideNumber: slideNum,
  });

  // ==========================================================================
  // L12_通栏趋势图 — Top Full-Width Chart Frame + Bottom 3 Insight Cards (NO PH_图表 overlay)
  // ==========================================================================
  const l12Objs = [
    ...contentChrome(),
    contentTitlePh(10.6),
    ...card("趋势图卡", 0.58, 1.98, 12.17, 3.06, { fillSlot: isBrutal || isPastel ? pol.pageBg : pol.cardBg }),
  ];
  for (let i = 1; i <= 3; i++) {
    const cx = Number((0.58 + (i - 1) * 4.14).toFixed(3));
    const cw = 3.88;
    l12Objs.push(
      ...card(`趋势卡_${i}`, cx, 5.22, cw, 1.42),
      {
        placeholder: {
          options: {
            name: `PH_要点标签_${i}`,
            type: "body",
            x: cx + 0.22,
            y: 5.36,
            w: cw - 0.44,
            h: 0.34,
            fontFace: FONT_MINOR,
            fontSize: 14,
            bold: true,
            color: i === 3 ? C.accent2 : pol.ink,
            align: "left",
            valign: "top",
            margin: 0,
          },
          text: `趋势阶段 ${i}`,
        },
      },
      {
        placeholder: {
          options: {
            name: `PH_正文_${i}`,
            type: "body",
            x: cx + 0.22,
            y: 5.74,
            w: cw - 0.44,
            h: 0.78,
            fontFace: FONT_MINOR,
            fontSize: 13,
            color: pol.muted,
            align: "left",
            valign: "top",
            lineSpacingMultiple: 1.35,
            margin: 0,
          },
          text: "阶段趋势洞察",
        },
      }
    );
  }
  pres.defineSlideMaster({
    title: LAYOUTS.L12,
    background: { color: pol.pageBg },
    objects: l12Objs,
    slideNumber: slideNum,
  });

  // ==========================================================================
  // L13_逻辑图解 — Framed Open Diagram Canvas + Bottom Takeaway Strip
  // ==========================================================================
  pres.defineSlideMaster({
    title: LAYOUTS.L13,
    background: { color: pol.pageBg },
    objects: [
      ...contentChrome(),
      contentTitlePh(10.6),
      ...card("图解画布", 0.58, 1.98, 12.17, 3.84, { fillSlot: isBrutal || isPastel ? pol.pageBg : pol.cardBg }),
      ...card("图解结论", 0.58, 5.98, 12.17, 0.68),
      {
        placeholder: {
          options: {
            name: "PH_导语",
            type: "body",
            x: 0.86,
            y: 6.08,
            w: 11.6,
            h: 0.48,
            fontFace: FONT_MINOR,
            fontSize: 14,
            bold: true,
            color: pol.ink,
            align: "left",
            valign: "middle",
            margin: 0,
          },
          text: "此处填写图解核心结论或下一步行动收口",
        },
      },
    ],
    slideNumber: slideNum,
  });
}

module.exports = { defineGrammarMasters };
