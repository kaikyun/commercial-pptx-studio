/**
 * Heterogeneous Multi-Grammar Commercial Slide Masters (L01-L21) for commercial-pptx-studio.
 *
 * Implements three genuinely distinct spatial architectures sharing the exact same
 * canonical layout names (L01_封面 .. L21_极简金句冲击页) and PH_* placeholder contract:
 *   1. `keynote_bento`    (S05, S05-L, S06, S08): Centered Keynote covers, horizontal Bento TOC,
 *                         top-wide + bottom-3 asymmetric KPI puzzle, left-chart/right-insight L05,
 *                         2x2 Bento milestone roadmap.
 *   2. `brutalist_poster` (S09, S10, S11): Top bold accent banner cover, asymmetric 2x2 collage KPI,
 *                         golden-ratio asymmetric L07 matrix, 2.5pt bold frames + 45deg hard shadows.
 *   3. `tech_hud`         (S07): Top-3 gauge + bottom-master console KPI, top-strip + bottom-monitor
 *                         L05, alternating above/below central timeline L08, 4-corner L-brackets.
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
  // L01_封面 — Truly Heterogeneous per Grammar
  // ==========================================================================
  const l01Bg = isBrutal ? pol.pageBg : pol.heroBg;
  const l01Ink = isBrutal ? pol.ink : pol.heroInk;
  const l01Muted = isBrutal ? pol.muted : pol.heroMuted;
  const l01Objs = [];

  if (isBento) {
    // Keynote Bento: Full-width centered hero stage card + bottom horizontal meta strip
    l01Objs.push(
      ...card("封面主舞台", 0.58, 0.54, 12.17, 4.72, {
        fillSlot: pol.heroCardBg,
        borderSlot: pol.hairline,
        rectRadius: 0.16,
      }),
      ...card("封面底条", 0.58, 5.48, 12.17, 1.24, {
        fillSlot: pol.heroSideCardBg,
        borderSlot: pol.hairline,
        rectRadius: 0.14,
      }),
      bentoAccentBarMasterObj(C, {
        name: "DECO_短块_封面中标",
        x: 6.26,
        y: 1.48,
        w: 0.82,
        h: 0.08,
        fillSlot: C.accent2,
      }),
      {
        placeholder: {
          options: {
            name: "PH_眉标",
            type: "body",
            x: 1.4,
            y: 0.96,
            w: 10.53,
            h: 0.34,
            fontFace: FONT_MINOR,
            fontSize: 12,
            bold: true,
            charSpacing: 2.2,
            color: l01Muted,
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
            x: 1.2,
            y: 1.82,
            w: 10.93,
            h: 2.15,
            fontFace: FONT_MAJOR,
            fontSize: 50,
            bold: true,
            color: l01Ink,
            align: "center",
            valign: "middle",
            lineSpacingMultiple: 1.12,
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
            x: 0.96,
            y: 5.74,
            w: 7.4,
            h: 0.72,
            fontFace: FONT_MINOR,
            fontSize: 16,
            color: l01Ink,
            align: "left",
            valign: "middle",
            lineSpacingMultiple: 1.35,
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
            x: 8.65,
            y: 5.74,
            w: 3.72,
            h: 0.72,
            fontFace: FONT_MINOR,
            fontSize: 13,
            color: l01Muted,
            align: "right",
            valign: "middle",
            lineSpacingMultiple: 1.35,
            margin: 0,
          },
          text: "汇报元信息占位符",
        },
      }
    );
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
      },
      {
        placeholder: {
          options: {
            name: "PH_眉标",
            type: "body",
            x: 1.02,
            y: 1.02,
            w: 7.0,
            h: 0.34,
            fontFace: FONT_MINOR,
            fontSize: 12,
            bold: true,
            charSpacing: 1.8,
            color: l01Muted,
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
            x: 9.18,
            y: 5.1,
            w: 3.16,
            h: 1.25,
            fontFace: FONT_MINOR,
            fontSize: 13,
            color: l01Ink,
            align: "left",
            valign: "bottom",
            lineSpacingMultiple: 1.45,
            margin: 0,
          },
          text: "汇报元信息占位符",
        },
      }
    );
  } else if (isBrutal) {
    // Brutalist Poster: Top bold color strip + Lower-left mega title box + Lower-right meta pillar
    l01Objs.push(
      brutalistColorBandMasterObj(C, {
        name: "DECO_构成主块_封面顶带",
        x: 0.58,
        y: 0.46,
        w: 12.17,
        h: 0.92,
        fillSlot: C.accent2,
      }),
      ...card("封面主框", 0.58, 1.64, 8.42, 4.98, {
        fillSlot: pol.pageBg,
        offsetX: 0.1,
        offsetY: 0.1,
      }),
      ...card("封面右柱", 9.28, 1.64, 3.47, 4.98, {
        fillSlot: pol.cardBg,
        offsetX: 0.1,
        offsetY: 0.1,
      }),
      {
        placeholder: {
          options: {
            name: "PH_眉标",
            type: "body",
            x: 0.92,
            y: 1.94,
            w: 7.6,
            h: 0.34,
            fontFace: FONT_MINOR,
            fontSize: 12,
            bold: true,
            charSpacing: 1.8,
            color: pol.ink,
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
            x: 0.92,
            y: 2.48,
            w: 7.7,
            h: 2.35,
            fontFace: FONT_MAJOR,
            fontSize: 48,
            bold: true,
            color: l01Ink,
            align: "left",
            valign: "middle",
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
            x: 0.92,
            y: 5.08,
            w: 7.6,
            h: 1.12,
            fontFace: FONT_MINOR,
            fontSize: 17,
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
            x: 9.56,
            y: 4.55,
            w: 2.92,
            h: 1.82,
            fontFace: FONT_MINOR,
            fontSize: 13,
            bold: true,
            color: pol.ink,
            align: "left",
            valign: "bottom",
            lineSpacingMultiple: 1.48,
            margin: 0,
          },
          text: "汇报元信息占位符",
        },
      }
    );
  } else {
    // Tech HUD: Full-bleed viewfinder brackets + telemetry rules + right status console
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
      }),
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
            color: C.accent1,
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
            x: 9.22,
            y: 4.95,
            w: 3.1,
            h: 1.25,
            fontFace: FONT_MINOR,
            fontSize: 13,
            color: l01Ink,
            align: "left",
            valign: "bottom",
            lineSpacingMultiple: 1.45,
            margin: 0,
          },
          text: "汇报元信息占位符",
        },
      }
    );
  }
  pres.defineSlideMaster({
    title: LAYOUTS.L01,
    background: { color: l01Bg },
    objects: l01Objs,
  });

  // ==========================================================================
  // L02_目录 — Bento: Horizontal Cards | Brutalist/HUD: Asymmetric Split List
  // ==========================================================================
  const l02Objs = [...contentChrome(), contentTitlePh(10.6)];
  if (isBento) {
    l02Objs.push(
      ...card("目录顶条", 0.58, 1.96, 12.17, 0.84),
      {
        placeholder: {
          options: {
            name: "PH_导语",
            type: "body",
            x: 0.86,
            y: 2.12,
            w: 11.6,
            h: 0.52,
            fontFace: FONT_MINOR,
            fontSize: 15,
            color: pol.muted,
            align: "left",
            valign: "middle",
            margin: 0,
          },
          text: "汇报主线与结构导览",
        },
      }
    );
    const cols = Math.max(2, Math.min(4, tocRows));
    const gap = 0.24;
    const cw = Number(((12.17 - gap * (cols - 1)) / cols).toFixed(3));
    for (let i = 1; i <= cols; i++) {
      const cx = Number((0.58 + (i - 1) * (cw + gap)).toFixed(3));
      l02Objs.push(
        ...card(`目录卡_${i}`, cx, 3.04, cw, 3.58),
        bentoAccentBarMasterObj(C, {
          name: `DECO_短块_目录_${i}`,
          x: cx + 0.26,
          y: 3.28,
          w: 0.54,
          h: 0.07,
          fillSlot: i === 1 ? C.accent2 : C.accent1,
        }),
        {
          placeholder: {
            options: {
              name: `PH_目录序号_${i}`,
              type: "body",
              x: cx + 0.26,
              y: 3.52,
              w: cw - 0.52,
              h: 0.86,
              fontFace: FONT_MAJOR,
              fontSize: 44,
              bold: true,
              color: i === 1 ? C.accent2 : C.accent1,
              align: "left",
              valign: "top",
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
              x: cx + 0.26,
              y: 4.5,
              w: cw - 0.52,
              h: 1.32,
              fontFace: FONT_MINOR,
              fontSize: 18,
              bold: true,
              color: pol.ink,
              align: "left",
              valign: "top",
              lineSpacingMultiple: 1.35,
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
              x: cx + 0.26,
              y: 6.02,
              w: cw - 0.52,
              h: 0.36,
              fontFace: FONT_MINOR,
              fontSize: 13,
              bold: true,
              color: pol.muted,
              align: "left",
              valign: "middle",
              margin: 0,
            },
            text: `P0${i + 2}`,
          },
        }
      );
    }
  } else {
    l02Objs.push(
      ...card("目录左卡", 0.58, 1.98, 4.12, 4.62),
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
      }
    );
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
  }
  pres.defineSlideMaster({
    title: LAYOUTS.L02,
    background: { color: pol.pageBg },
    objects: l02Objs,
    slideNumber: slideNum,
  });

  // ==========================================================================
  // L03_章节过渡 — Bento: Centered Hero | Brutalist: Split Poster | HUD: Ruler Band
  // ==========================================================================
  const l03Objs = [...contentChrome()];
  if (isBento) {
    l03Objs.push(
      ...card("章节居中舞台", 0.58, 1.56, 12.17, 5.06, { rectRadius: 0.16 }),
      {
        placeholder: {
          options: {
            name: "PH_KPI数字",
            type: "body",
            x: 1.2,
            y: 1.88,
            w: 10.93,
            h: 1.58,
            fontFace: FONT_MAJOR,
            fontSize: 108,
            bold: true,
            color: C.accent1,
            align: "center",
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
            x: 1.4,
            y: 3.62,
            w: 10.53,
            h: 1.15,
            fontFace: FONT_MAJOR,
            fontSize: 42,
            bold: true,
            color: pol.ink,
            align: "center",
            valign: "middle",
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
            x: 2.0,
            y: 4.96,
            w: 9.33,
            h: 1.15,
            fontFace: FONT_MINOR,
            fontSize: 18,
            color: pol.muted,
            align: "center",
            valign: "top",
            lineSpacingMultiple: 1.45,
            margin: 0,
          },
          text: "一句话章节核心结论",
        },
      }
    );
  } else if (isHud) {
    l03Objs.push(
      ...hudTelemetryRuleMasterObjs(C, {
        namePrefix: "章节中尺",
        x: 0.58,
        y: 4.25,
        w: 12.17,
        ticks: 16,
        strokeSlot: C.accent1,
      }),
      ...card("章节导语面板", 0.58, 4.62, 12.17, 1.85),
      {
        placeholder: {
          options: {
            name: "PH_KPI数字",
            type: "body",
            x: 0.58,
            y: 1.62,
            w: 3.4,
            h: 2.35,
            fontFace: FONT_MAJOR,
            fontSize: 132,
            bold: true,
            color: C.accent1,
            align: "left",
            valign: "bottom",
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
            x: 4.35,
            y: 2.02,
            w: 8.35,
            h: 1.85,
            fontFace: FONT_MAJOR,
            fontSize: 44,
            bold: true,
            color: pol.ink,
            align: "left",
            valign: "bottom",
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
            x: 0.96,
            y: 4.92,
            w: 11.4,
            h: 1.2,
            fontFace: FONT_MINOR,
            fontSize: 18,
            color: pol.muted,
            align: "left",
            valign: "middle",
            lineSpacingMultiple: 1.45,
            margin: 0,
          },
          text: "一句话章节核心结论",
        },
      }
    );
  } else {
    // Brutalist Poster
    l03Objs.push(
      ...card("章节号卡", 0.58, 1.72, 4.7, 4.84, { fillSlot: pol.cardBg }),
      ...card("章节题卡", 5.6, 1.72, 7.15, 4.84, { fillSlot: pol.pageBg }),
      brutalistColorBandMasterObj(C, {
        name: "DECO_构成主块_章节条",
        x: 5.6,
        y: 1.72,
        w: 7.15,
        h: 0.24,
        fillSlot: C.accent2,
      }),
      {
        placeholder: {
          options: {
            name: "PH_KPI数字",
            type: "body",
            x: 0.86,
            y: 2.28,
            w: 4.14,
            h: 3.4,
            fontFace: FONT_MAJOR,
            fontSize: 136,
            bold: true,
            color: C.accent2,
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
            x: 6.0,
            y: 2.38,
            w: 6.38,
            h: 1.8,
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
            x: 6.0,
            y: 4.46,
            w: 6.28,
            h: 1.65,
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
      }
    );
  }
  pres.defineSlideMaster({
    title: LAYOUTS.L03,
    background: { color: pol.pageBg },
    objects: l03Objs,
    slideNumber: slideNum,
  });

  // ==========================================================================
  // L04_核心KPI看板 — Truly Heterogeneous Topologies!
  //   Bento: Top Full-Width Hero Card + Bottom 3 Equal Sub-Cards
  //   Brutalist: Asymmetric 2x2 Collage (Top 7.2+4.7, Bottom 5.9+5.9)
  //   HUD: Top 3 Telemetry Gauges + Bottom Full-Width Master Console
  //   (Placeholder push order strictly matches DEFAULT_LAYOUT_PH_ORDER["L04_核心KPI看板"])
  // ==========================================================================
  const l04Objs = [...contentChrome(), contentTitlePh(10.6)];
  if (isBento) {
    l04Objs.push(
      ...card("主KPI顶卡", 0.58, 1.98, 12.17, 2.22),
      bentoAccentBarMasterObj(C, {
        name: "DECO_短块_主KPI顶条",
        x: 0.92,
        y: 2.22,
        w: 0.72,
        h: 0.07,
        fillSlot: C.accent2,
      }),
      ...card("副KPI底卡_1", 0.58, 4.44, 3.88, 2.2),
      ...card("副KPI底卡_2", 4.72, 4.44, 3.88, 2.2),
      ...card("副KPI底卡_3", 8.86, 4.44, 3.88, 2.2),
      {
        placeholder: {
          options: {
            name: "PH_KPI标签",
            type: "body",
            x: 0.92,
            y: 2.42,
            w: 4.8,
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
            y: 2.76,
            w: 5.4,
            h: 1.22,
            fontFace: FONT_MAJOR,
            fontSize: 72,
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
            x: 6.65,
            y: 2.38,
            w: 5.7,
            h: 0.38,
            fontFace: FONT_MINOR,
            fontSize: 16,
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
            x: 6.65,
            y: 2.86,
            w: 5.7,
            h: 1.1,
            fontFace: FONT_MINOR,
            fontSize: 15,
            color: pol.muted,
            align: "left",
            valign: "top",
            lineSpacingMultiple: 1.42,
            margin: 0,
          },
          text: "核心指标达成归因与质量定性结论",
        },
      }
    );
    for (let i = 1; i <= 3; i++) {
      const cx = Number((0.58 + (i - 1) * 4.14).toFixed(3));
      const cw = 3.88;
      l04Objs.push(
        {
          placeholder: {
            options: {
              name: `PH_KPI标签_${i}`,
              type: "body",
              x: cx + 0.26,
              y: 4.68,
              w: cw - 0.52,
              h: 0.34,
              fontFace: FONT_MINOR,
              fontSize: 14,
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
              x: cx + 0.26,
              y: 6.08,
              w: cw - 0.52,
              h: 0.36,
              fontFace: FONT_MINOR,
              fontSize: 14,
              bold: true,
              color: C.accent5,
              align: "left",
              valign: "middle",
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
              x: cx + 0.26,
              y: 5.1,
              w: cw - 0.52,
              h: 0.88,
              fontFace: FONT_MAJOR,
              fontSize: 42,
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
  } else if (isHud) {
    // HUD: Top 3 Telemetry Gauges + Bottom Master Console
    for (let i = 1; i <= 3; i++) {
      const cx = Number((0.58 + (i - 1) * 4.14).toFixed(3));
      l04Objs.push(...card(`遥测仪表_${i}`, cx, 1.98, 3.88, 2.18));
    }
    l04Objs.push(
      ...card("主控遥测台", 0.58, 4.42, 12.17, 2.22),
      {
        placeholder: {
          options: {
            name: "PH_KPI标签",
            type: "body",
            x: 0.9,
            y: 4.66,
            w: 4.8,
            h: 0.34,
            fontFace: FONT_MINOR,
            fontSize: 14,
            bold: true,
            color: C.accent1,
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
            x: 0.9,
            y: 5.04,
            w: 5.4,
            h: 1.32,
            fontFace: FONT_MAJOR,
            fontSize: 72,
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
            x: 6.6,
            y: 4.72,
            w: 5.75,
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
            x: 6.6,
            y: 5.2,
            w: 5.75,
            h: 1.18,
            fontFace: FONT_MINOR,
            fontSize: 15,
            color: pol.muted,
            align: "left",
            valign: "top",
            lineSpacingMultiple: 1.42,
            margin: 0,
          },
          text: "核心指标达成归因与质量定性结论",
        },
      }
    );
    for (let i = 1; i <= 3; i++) {
      const cx = Number((0.58 + (i - 1) * 4.14).toFixed(3));
      const cw = 3.88;
      l04Objs.push(
        {
          placeholder: {
            options: {
              name: `PH_KPI标签_${i}`,
              type: "body",
              x: cx + 0.24,
              y: 2.2,
              w: cw - 0.48,
              h: 0.34,
              fontFace: FONT_MINOR,
              fontSize: 13,
              bold: true,
              color: C.accent1,
              align: "left",
              valign: "top",
              margin: 0,
            },
            text: `遥测指标 ${i}`,
          },
        },
        {
          placeholder: {
            options: {
              name: `PH_KPI同比_${i}`,
              type: "body",
              x: cx + 0.24,
              y: 3.62,
              w: cw - 0.48,
              h: 0.34,
              fontFace: FONT_MINOR,
              fontSize: 13,
              bold: true,
              color: C.accent5,
              align: "left",
              valign: "middle",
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
              x: cx + 0.24,
              y: 2.64,
              w: cw - 0.48,
              h: 0.88,
              fontFace: FONT_MAJOR,
              fontSize: 42,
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
  } else {
    // Brutalist Poster: Asymmetric 2x2 Collage (Top: 7.20 + 4.68, Bottom: 5.94 + 5.94)
    l04Objs.push(
      ...card("主KPI拼贴", 0.58, 1.98, 7.2, 2.82),
      ...card("副KPI卡_1", 8.06, 1.98, 4.69, 2.82, { fillSlot: pol.pageBg }),
      ...card("副KPI卡_2", 0.58, 5.04, 5.94, 1.58, { fillSlot: pol.pageBg }),
      ...card("副KPI卡_3", 6.81, 5.04, 5.94, 1.58),
      {
        placeholder: {
          options: {
            name: "PH_KPI标签",
            type: "body",
            x: 0.86,
            y: 2.2,
            w: 4.5,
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
            x: 0.86,
            y: 2.6,
            w: 6.64,
            h: 1.24,
            fontFace: FONT_MAJOR,
            fontSize: 72,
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
            x: 5.4,
            y: 2.2,
            w: 2.1,
            h: 0.34,
            fontFace: FONT_MINOR,
            fontSize: 15,
            bold: true,
            color: C.accent5,
            align: "right",
            valign: "top",
            margin: 0,
          },
          text: "▲+18.4%",
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_导语",
            type: "body",
            x: 0.86,
            y: 3.92,
            w: 6.64,
            h: 0.72,
            fontFace: FONT_MINOR,
            fontSize: 14,
            color: pol.muted,
            align: "left",
            valign: "top",
            lineSpacingMultiple: 1.35,
            margin: 0,
          },
          text: "核心指标达成归因与质量定性结论",
        },
      },
      // Sub 1 (top right)
      {
        placeholder: {
          options: {
            name: "PH_KPI标签_1",
            type: "body",
            x: 8.34,
            y: 2.24,
            w: 4.12,
            h: 0.36,
            fontFace: FONT_MINOR,
            fontSize: 14,
            bold: true,
            color: pol.muted,
            align: "left",
            valign: "top",
            margin: 0,
          },
          text: "次级指标 1",
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_KPI同比_1",
            type: "body",
            x: 8.34,
            y: 4.12,
            w: 4.12,
            h: 0.36,
            fontFace: FONT_MINOR,
            fontSize: 14,
            bold: true,
            color: C.accent5,
            align: "left",
            valign: "middle",
            margin: 0,
          },
          text: "▲+12.0%",
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_KPI数字_1",
            type: "body",
            x: 8.34,
            y: 2.86,
            w: 4.12,
            h: 1.05,
            fontFace: FONT_MAJOR,
            fontSize: 52,
            bold: true,
            color: C.accent2,
            align: "left",
            valign: "middle",
            margin: 0,
          },
          text: "106.7%",
        },
      }
    );
    [
      { i: 2, x: 0.58 },
      { i: 3, x: 6.81 },
    ].forEach(({ i, x }) => {
      l04Objs.push(
        {
          placeholder: {
            options: {
              name: `PH_KPI标签_${i}`,
              type: "body",
              x: x + 0.28,
              y: 5.22,
              w: 3.3,
              h: 0.32,
              fontFace: FONT_MINOR,
              fontSize: 13,
              bold: true,
              color: pol.muted,
              align: "left",
              valign: "top",
              margin: 0,
            },
            text: `次级指标 ${i}`,
          },
        },
        {
          placeholder: {
            options: {
              name: `PH_KPI同比_${i}`,
              type: "body",
              x: x + 3.68,
              y: 5.22,
              w: 1.98,
              h: 0.32,
              fontFace: FONT_MINOR,
              fontSize: 13,
              bold: true,
              color: C.accent5,
              align: "right",
              valign: "top",
              margin: 0,
            },
            text: "▲+9.5%",
          },
        },
        {
          placeholder: {
            options: {
              name: `PH_KPI数字_${i}`,
              type: "body",
              x: x + 0.28,
              y: 5.62,
              w: 5.38,
              h: 0.82,
              fontFace: FONT_MAJOR,
              fontSize: 38,
              bold: true,
              color: pol.ink,
              align: "left",
              valign: "middle",
              margin: 0,
            },
            text: "94.2%",
          },
        }
      );
    });
  }
  pres.defineSlideMaster({
    title: LAYOUTS.L04,
    background: { color: pol.pageBg },
    objects: l04Objs,
    slideNumber: slideNum,
  });

  // ==========================================================================
  // L05_单图解读 — Bento: Left Chart + Right Insights | HUD: Top KPI Strip + Bottom Monitor | Brutalist: Left Card + Right Chart
  // ==========================================================================
  let l05Objs;
  if (isBento) {
    l05Objs = [
      ...contentChrome(),
      contentTitlePh(10.6),
      ...card("单图左图卡", 0.58, 2.02, 7.69, 4.62),
      ...card("单图右文卡", 8.56, 2.02, 4.19, 4.62),
      {
        placeholder: {
          options: {
            name: "PH_KPI数字",
            type: "body",
            x: 8.84,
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
            x: 8.84,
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
            x: 8.84,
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
    ];
  } else if (isHud) {
    l05Objs = [
      ...contentChrome(),
      contentTitlePh(10.6),
      ...card("单图顶遥测", 0.58, 1.98, 12.17, 1.16),
      ...card("单图底监控", 0.58, 3.34, 12.17, 3.3),
      {
        placeholder: {
          options: {
            name: "PH_KPI数字",
            type: "body",
            x: 0.86,
            y: 2.1,
            w: 2.8,
            h: 0.9,
            fontFace: FONT_MAJOR,
            fontSize: 42,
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
            x: 3.82,
            y: 2.12,
            w: 2.6,
            h: 0.86,
            fontFace: FONT_MINOR,
            fontSize: 14,
            bold: true,
            color: pol.ink,
            align: "left",
            valign: "middle",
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
            x: 6.58,
            y: 2.1,
            w: 5.9,
            h: 0.92,
            fontFace: FONT_MINOR,
            fontSize: 13,
            color: pol.muted,
            align: "left",
            valign: "middle",
            lineSpacingMultiple: 1.32,
            margin: 0,
          },
          text: "关键遥测趋势解读要点",
        },
      },
    ];
  } else {
    l05Objs = [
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
    ];
  }
  pres.defineSlideMaster({
    title: LAYOUTS.L05,
    background: { color: pol.pageBg },
    objects: l05Objs,
    slideNumber: slideNum,
  });

  // ==========================================================================
  // L06_双图对比 — Two Equal Framed Chart Cards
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
  // L07_复盘归因矩阵 — Brutalist: Asymmetric Golden-Ratio Split | Bento/HUD: 2x2
  // ==========================================================================
  const l07Objs = [...contentChrome(), contentTitlePh(10.6)];
  const quads = isBrutal
    ? [
        { q: "Q1", x: 0.58, y: 2.02, w: 6.9, h: 2.2 },
        { q: "Q2", x: 7.77, y: 2.02, w: 4.98, h: 2.2 },
        { q: "Q3", x: 0.58, y: 4.44, w: 4.98, h: 2.2 },
        { q: "Q4", x: 5.85, y: 4.44, w: 6.9, h: 2.2 },
      ]
    : [
        { q: "Q1", x: 0.58, y: 2.02, w: 5.94, h: 2.2 },
        { q: "Q2", x: 6.81, y: 2.02, w: 5.94, h: 2.2 },
        { q: "Q3", x: 0.58, y: 4.44, w: 5.94, h: 2.2 },
        { q: "Q4", x: 6.81, y: 4.44, w: 5.94, h: 2.2 },
      ];
  quads.forEach(({ q, x, y, w, h }) => {
    l07Objs.push(
      ...card(`矩阵_${q}`, x, y, w, h, { fillSlot: isBrutal && (q === "Q2" || q === "Q3") ? pol.pageBg : pol.cardBg }),
      {
        placeholder: {
          options: {
            name: `PH_KPI标签_${q}`,
            type: "body",
            x: x + 0.28,
            y: y + 0.2,
            w: w - 0.56,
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
            w: w - 0.56,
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
  // L08_明年路线图 — Bento: 2x2 Milestone Cards | HUD: Staggered Axis | Brutalist: 4 Columns
  // ==========================================================================
  const l08Objs = [...contentChrome(), contentTitlePh(10.6)];
  if (isBento) {
    const gridPos = [
      { i: 1, x: 0.58, y: 2.02 },
      { i: 2, x: 6.81, y: 2.02 },
      { i: 3, x: 0.58, y: 4.44 },
      { i: 4, x: 6.81, y: 4.44 },
    ];
    gridPos.forEach(({ i, x, y }) => {
      l08Objs.push(
        ...card(`路线_${i}`, x, y, 5.94, 2.2),
        {
          placeholder: {
            options: {
              name: `PH_KPI标签_Q${i}`,
              type: "body",
              x: x + 0.28,
              y: y + 0.2,
              w: 1.0,
              h: 0.42,
              fontFace: FONT_MAJOR,
              fontSize: 22,
              bold: true,
              color: i === 4 ? C.accent2 : C.accent1,
              align: "left",
              valign: "middle",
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
              x: x + 1.32,
              y: y + 0.2,
              w: 4.32,
              h: 0.42,
              fontFace: FONT_MINOR,
              fontSize: 16,
              bold: true,
              color: pol.ink,
              align: "left",
              valign: "middle",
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
              x: x + 0.28,
              y: y + 0.74,
              w: 5.38,
              h: 1.28,
              fontFace: FONT_MINOR,
              fontSize: 14,
              color: pol.muted,
              align: "left",
              valign: "top",
              lineSpacingMultiple: 1.45,
              margin: 0,
            },
            text: "关键里程碑与交付成果",
          },
        }
      );
    });
  } else if (isHud) {
    l08Objs.push(
      ...hudTelemetryRuleMasterObjs(C, {
        namePrefix: "路线中轴",
        x: 0.58,
        y: 4.32,
        w: 12.17,
        ticks: 16,
        strokeSlot: C.accent1,
      })
    );
    const hudNodes = [
      { i: 1, x: 0.58, y: 1.98 },
      { i: 2, x: 3.68, y: 4.56 },
      { i: 3, x: 6.78, y: 1.98 },
      { i: 4, x: 9.88, y: 4.56 },
    ];
    hudNodes.forEach(({ i, x, y }) => {
      const cw = 2.87;
      l08Objs.push(
        ...card(`路线_${i}`, x, y, cw, 2.08),
        {
          placeholder: {
            options: {
              name: `PH_KPI标签_Q${i}`,
              type: "body",
              x: x + 0.2,
              y: y + 0.14,
              w: cw - 0.4,
              h: 0.34,
              fontFace: FONT_MAJOR,
              fontSize: 18,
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
              x: x + 0.2,
              y: y + 0.52,
              w: cw - 0.4,
              h: 0.38,
              fontFace: FONT_MINOR,
              fontSize: 14,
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
              x: x + 0.2,
              y: y + 0.96,
              w: cw - 0.4,
              h: 0.98,
              fontFace: FONT_MINOR,
              fontSize: 12,
              color: pol.muted,
              align: "left",
              valign: "top",
              lineSpacingMultiple: 1.35,
              margin: 0,
            },
            text: "关键里程碑与交付成果",
          },
        }
      );
    });
  } else {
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
  }
  pres.defineSlideMaster({
    title: LAYOUTS.L08,
    background: { color: pol.pageBg },
    objects: l08Objs,
    slideNumber: slideNum,
  });

  // ==========================================================================
  // L09_预算人手表格 — Left Summary Card | Right Native Table Frame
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
        x: 6.26,
        y: 4.54,
        w: 0.82,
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
      ...card("封底主框", 0.58, 0.54, 8.65, 6.1, {
        fillSlot: pol.cardBg,
        offsetX: 0.1,
        offsetY: 0.1,
      }),
      ...card("封底右柱", 9.52, 0.54, 3.23, 6.1, {
        fillSlot: pol.pageBg,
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
          x: isBento ? 1.4 : 1.06,
          y: 0.98,
          w: isBento ? 10.53 : 7.0,
          h: 0.34,
          fontFace: FONT_MINOR,
          fontSize: 12,
          bold: true,
          charSpacing: 1.8,
          color: isHud ? C.accent1 : l01Muted,
          align: isBento ? "center" : "left",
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
          x: isBento ? 1.4 : 1.06,
          y: 2.55,
          w: isBento ? 10.53 : 7.8,
          h: 1.72,
          fontFace: FONT_MAJOR,
          fontSize: 50,
          bold: true,
          color: l01Ink,
          align: isBento ? "center" : "left",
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
          x: isBento ? 2.0 : 1.06,
          y: 4.86,
          w: isBento ? 9.33 : 6.8,
          h: 0.82,
          fontFace: FONT_MINOR,
          fontSize: 18,
          color: l01Muted,
          align: isBento ? "center" : "left",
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
          x: isBento ? 2.6 : isBrutal ? 9.78 : 8.6,
          y: isBento ? 5.82 : 5.18,
          w: isBento ? 8.13 : isBrutal ? 2.7 : 3.7,
          h: isBento ? 0.65 : 1.15,
          fontFace: FONT_MINOR,
          fontSize: 13,
          color: isBrutal ? pol.ink : l01Ink,
          align: isBento ? "center" : isBrutal ? "left" : "right",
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
  // L12_通栏趋势图 — Top Full-Width Chart Frame + Bottom 3 Insight Cards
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

  // ==========================================================================
  // L14_居中宣言封面 — Minimalist Centered Statement Cover
  // ==========================================================================
  pres.defineSlideMaster({
    title: LAYOUTS.L14,
    background: { color: pol.heroBg },
    objects: [
      ...(isHud
        ? hudCornerBracketsMasterObjs(C, {
            namePrefix: "居中封框",
            x: 0.52,
            y: 0.52,
            w: 12.29,
            h: 6.22,
            arm: 0.28,
            strokeSlot: C.accent1,
            widthPt: 1.5,
          })
        : []),
      {
        placeholder: {
          options: {
            name: "PH_眉标",
            type: "body",
            x: 1.6,
            y: 1.05,
            w: 10.13,
            h: 0.34,
            fontFace: FONT_MINOR,
            fontSize: 12,
            bold: true,
            charSpacing: 2.2,
            color: isHud ? C.accent1 : pol.heroMuted,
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
            x: 1.1,
            y: 2.0,
            w: 11.13,
            h: 2.2,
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
      bentoAccentBarMasterObj(C, {
        name: "DECO_短块_居中封标",
        x: 6.26,
        y: 4.46,
        w: 0.82,
        h: 0.08,
        fillSlot: C.accent2,
      }),
      {
        placeholder: {
          options: {
            name: "PH_导语",
            type: "body",
            x: 1.8,
            y: 4.78,
            w: 9.73,
            h: 0.82,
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
        placeholder: {
          options: {
            name: "PH_正文",
            type: "body",
            x: 2.0,
            y: 5.92,
            w: 9.33,
            h: 0.56,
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
    ],
  });

  // ==========================================================================
  // L15_上下分割封面 — Top Split Hero Block + Bottom Meta Card
  // ==========================================================================
  pres.defineSlideMaster({
    title: LAYOUTS.L15,
    background: { color: pol.pageBg },
    objects: [
      ...card("分割封顶块", 0.58, 0.54, 12.17, 4.06, {
        fillSlot: pol.heroBg,
        borderSlot: isBrutal ? pol.brutalBorder : C.accent4,
        rectRadius: 0.16,
      }),
      ...card("分割封底块", 0.58, 4.86, 12.17, 1.84, {
        fillSlot: pol.cardBg,
        rectRadius: 0.14,
      }),
      {
        placeholder: {
          options: {
            name: "PH_眉标",
            type: "body",
            x: 1.0,
            y: 0.9,
            w: 8.4,
            h: 0.34,
            fontFace: FONT_MINOR,
            fontSize: 12,
            bold: true,
            charSpacing: 1.8,
            color: pol.heroMuted,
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
            x: 1.0,
            y: 1.54,
            w: 11.2,
            h: 2.65,
            fontFace: FONT_MAJOR,
            fontSize: 48,
            bold: true,
            color: pol.heroInk,
            align: "left",
            valign: "bottom",
            lineSpacingMultiple: 1.08,
            margin: 0,
          },
          text: "上下分割封面大标题",
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_导语",
            type: "body",
            x: 1.0,
            y: 5.18,
            w: 7.4,
            h: 1.2,
            fontFace: FONT_MINOR,
            fontSize: 18,
            bold: true,
            color: pol.ink,
            align: "left",
            valign: "middle",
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
            x: 8.68,
            y: 5.18,
            w: 3.68,
            h: 1.2,
            fontFace: FONT_MINOR,
            fontSize: 13,
            color: pol.muted,
            align: "right",
            valign: "middle",
            lineSpacingMultiple: 1.45,
            margin: 0,
          },
          text: "汇报人 · 日期 · 2026",
        },
      },
    ],
  });

  // ==========================================================================
  // L16_横向卡片目录 — Horizontal 3/4-Column Chapter Cards
  // ==========================================================================
  const l16Cols = tocRows === 4 ? 4 : 3;
  const l16Gap = 0.24;
  const l16W = Number(((12.17 - l16Gap * (l16Cols - 1)) / l16Cols).toFixed(3));
  const l16Objs = [
    ...contentChrome(),
    contentTitlePh(10.6),
    {
      placeholder: {
        options: {
          name: "PH_导语",
          type: "body",
          x: 0.58,
          y: 2.02,
          w: 11.5,
          h: 0.44,
          fontFace: FONT_MINOR,
          fontSize: 15,
          color: pol.muted,
          align: "left",
          valign: "top",
          margin: 0,
        },
        text: "汇报结构与核心议题一览",
      },
    },
  ];
  for (let i = 1; i <= l16Cols; i++) {
    const cx = Number((0.58 + (i - 1) * (l16W + l16Gap)).toFixed(3));
    l16Objs.push(
      ...card(`横目卡_${i}`, cx, 2.66, l16W, 3.96),
      {
        placeholder: {
          options: {
            name: `PH_目录序号_${i}`,
            type: "body",
            x: cx + 0.26,
            y: 2.94,
            w: l16W - 0.52,
            h: 0.9,
            fontFace: FONT_MAJOR,
            fontSize: 44,
            bold: true,
            color: i === 1 ? C.accent2 : C.accent1,
            align: "left",
            valign: "top",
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
            x: cx + 0.26,
            y: 4.02,
            w: l16W - 0.52,
            h: 1.65,
            fontFace: FONT_MINOR,
            fontSize: 18,
            bold: true,
            color: pol.ink,
            align: "left",
            valign: "top",
            lineSpacingMultiple: 1.38,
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
            x: cx + 0.26,
            y: 5.96,
            w: l16W - 0.52,
            h: 0.36,
            fontFace: FONT_MINOR,
            fontSize: 13,
            bold: true,
            color: pol.muted,
            align: "left",
            valign: "middle",
            margin: 0,
          },
          text: `P0${i + 2}`,
        },
      }
    );
  }
  pres.defineSlideMaster({
    title: LAYOUTS.L16,
    background: { color: pol.pageBg },
    objects: l16Objs,
    slideNumber: slideNum,
  });

  // ==========================================================================
  // L17_四等分KPI横排 — 4 Equal Horizontal KPI Cards + Bottom Summary Card
  // ==========================================================================
  const l17Objs = [
    ...contentChrome(),
    contentTitlePh(10.6),
    ...card("四KPI总评", 0.58, 5.4, 12.17, 1.24),
    {
      placeholder: {
        options: {
          name: "PH_导语",
          type: "body",
          x: 0.88,
          y: 5.58,
          w: 11.55,
          h: 0.88,
          fontFace: FONT_MINOR,
          fontSize: 15,
          bold: true,
          color: pol.ink,
          align: "left",
          valign: "middle",
          margin: 0,
        },
        text: "核心指标总评与阶段性结论",
      },
    },
  ];
  for (let i = 1; i <= 4; i++) {
    const cx = Number((0.58 + (i - 1) * 3.11).toFixed(3));
    const cw = 2.86;
    l17Objs.push(
      ...card(`横KPI_${i}`, cx, 2.02, cw, 3.14),
      {
        placeholder: {
          options: {
            name: `PH_KPI标签_${i}`,
            type: "body",
            x: cx + 0.22,
            y: 2.26,
            w: cw - 0.44,
            h: 0.44,
            fontFace: FONT_MINOR,
            fontSize: 14,
            bold: true,
            color: pol.muted,
            align: "left",
            valign: "top",
            margin: 0,
          },
          text: `核心指标 ${i}`,
        },
      },
      {
        placeholder: {
          options: {
            name: `PH_KPI数字_${i}`,
            type: "body",
            x: cx + 0.22,
            y: 2.94,
            w: cw - 0.44,
            h: 1.15,
            fontFace: FONT_MAJOR,
            fontSize: 42,
            bold: true,
            color: i === 1 ? C.accent2 : pol.ink,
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
            name: `PH_KPI同比_${i}`,
            type: "body",
            x: cx + 0.22,
            y: 4.34,
            w: cw - 0.44,
            h: 0.44,
            fontFace: FONT_MINOR,
            fontSize: 14,
            bold: true,
            color: C.accent5,
            align: "left",
            valign: "middle",
            margin: 0,
          },
          text: "▲+12.4%",
        },
      }
    );
  }
  pres.defineSlideMaster({
    title: LAYOUTS.L17,
    background: { color: pol.pageBg },
    objects: l17Objs,
    slideNumber: slideNum,
  });

  // ==========================================================================
  // L18_右文左图解读 — Left Native Chart Card | Right KPI + Insights Card
  // ==========================================================================
  pres.defineSlideMaster({
    title: LAYOUTS.L18,
    background: { color: pol.pageBg },
    objects: [
      ...contentChrome(),
      contentTitlePh(10.6),
      ...card("右文左图_图卡", 0.58, 2.02, 7.69, 4.62, { fillSlot: isBrutal ? pol.pageBg : pol.cardBg }),
      ...card("右文左图_文卡", 8.56, 2.02, 4.19, 4.62),
      {
        placeholder: {
          options: {
            name: "PH_KPI数字",
            type: "body",
            x: 8.84,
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
            x: 8.84,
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
            x: 8.84,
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
  // L19_三栏并列卡片 — 3 Equal Structured Pillar Cards
  // ==========================================================================
  const l19Objs = [...contentChrome(), contentTitlePh(10.6)];
  for (let i = 1; i <= 3; i++) {
    const cx = Number((0.58 + (i - 1) * 4.14).toFixed(3));
    const cw = 3.88;
    l19Objs.push(
      ...card(`三栏卡_${i}`, cx, 2.02, cw, 4.62),
      {
        placeholder: {
          options: {
            name: `PH_栏标_${i}`,
            type: "body",
            x: cx + 0.26,
            y: 2.28,
            w: cw - 0.52,
            h: 0.34,
            fontFace: FONT_MINOR,
            fontSize: 12,
            bold: true,
            charSpacing: 1.5,
            color: C.accent1,
            align: "left",
            valign: "top",
            margin: 0,
          },
          text: `维度 0${i}`,
        },
      },
      {
        placeholder: {
          options: {
            name: `PH_栏题_${i}`,
            type: "body",
            x: cx + 0.26,
            y: 2.7,
            w: cw - 0.52,
            h: 0.78,
            fontFace: FONT_MAJOR,
            fontSize: 22,
            bold: true,
            color: pol.ink,
            align: "left",
            valign: "top",
            lineSpacingMultiple: 1.2,
            margin: 0,
          },
          text: `核心支柱 ${i}`,
        },
      },
      {
        placeholder: {
          options: {
            name: `PH_正文_${i}`,
            type: "body",
            x: cx + 0.26,
            y: 3.66,
            w: cw - 0.52,
            h: 2.72,
            fontFace: FONT_MINOR,
            fontSize: 14,
            color: pol.muted,
            align: "left",
            valign: "top",
            lineSpacingMultiple: 1.48,
            margin: 0,
          },
          text: "该维度的关键举措与量化支撑",
        },
      }
    );
  }
  pres.defineSlideMaster({
    title: LAYOUTS.L19,
    background: { color: pol.pageBg },
    objects: l19Objs,
    slideNumber: slideNum,
  });

  // ==========================================================================
  // L20_图文并排展示 — Left Replaceable Pic Frame | Right Structured Copy Card
  // ==========================================================================
  pres.defineSlideMaster({
    title: LAYOUTS.L20,
    background: { color: pol.pageBg },
    objects: [
      ...contentChrome(),
      contentTitlePh(10.6),
      ...card("图文左框", 0.58, 2.02, 6.42, 4.62),
      {
        placeholder: {
          options: {
            name: "PH_配图_主",
            type: "pic",
            x: 0.72,
            y: 2.16,
            w: 6.14,
            h: 4.34,
          },
          text: "点击替换为产品/场景/人物图片",
        },
      },
      ...card("图文右卡", 7.3, 2.02, 5.45, 4.62, { fillSlot: isBrutal ? pol.pageBg : pol.cardBg }),
      {
        placeholder: {
          options: {
            name: "PH_KPI数字",
            type: "body",
            x: 7.58,
            y: 2.28,
            w: 4.88,
            h: 0.88,
            fontFace: FONT_MAJOR,
            fontSize: 44,
            bold: true,
            color: C.accent2,
            align: "left",
            valign: "middle",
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
            x: 7.58,
            y: 3.24,
            w: 4.88,
            h: 0.38,
            fontFace: FONT_MINOR,
            fontSize: 16,
            bold: true,
            color: pol.ink,
            align: "left",
            valign: "top",
            margin: 0,
          },
          text: "核心亮点副标题",
        },
      },
      {
        placeholder: {
          options: {
            name: "PH_正文",
            type: "body",
            x: 7.58,
            y: 3.82,
            w: 4.88,
            h: 2.54,
            fontFace: FONT_MINOR,
            fontSize: 15,
            color: pol.muted,
            align: "left",
            valign: "top",
            lineSpacingMultiple: 1.5,
            margin: 0,
          },
          text: "围绕左侧视觉画面的核心价值阐释",
        },
      },
    ],
    slideNumber: slideNum,
  });

  // ==========================================================================
  // L21_极简金句冲击页 — High-Impact Statement / Turning Point Slide
  // ==========================================================================
  pres.defineSlideMaster({
    title: LAYOUTS.L21,
    background: { color: pol.heroBg },
    objects: [
      ...(isHud
        ? hudCornerBracketsMasterObjs(C, {
            namePrefix: "金句外框",
            x: 0.56,
            y: 0.56,
            w: 12.21,
            h: 6.18,
            arm: 0.24,
            strokeSlot: C.accent1,
            widthPt: 1.5,
          })
        : []),
      {
        placeholder: {
          options: {
            name: "PH_眉标",
            type: "body",
            x: 1.6,
            y: 1.05,
            w: 10.13,
            h: 0.34,
            fontFace: FONT_MINOR,
            fontSize: 12,
            bold: true,
            charSpacing: 2.2,
            color: isHud ? C.accent1 : pol.heroMuted,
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
            x: 1.2,
            y: 2.0,
            w: 10.93,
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
      bentoAccentBarMasterObj(C, {
        name: "DECO_短块_金句标",
        x: 6.26,
        y: 4.82,
        w: 0.82,
        h: 0.08,
        fillSlot: C.accent2,
      }),
      {
        placeholder: {
          options: {
            name: "PH_导语",
            type: "body",
            x: 2.0,
            y: 5.14,
            w: 9.33,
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
}

module.exports = { defineGrammarMasters };
