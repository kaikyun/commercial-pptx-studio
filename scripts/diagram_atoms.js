/**
 * Six Logical Relationship Atom Components & Speaker Notes Helper for commercial-pptx-studio.
 *
 * Replaces rigid SmartArt with 100% native editable DrawingML shapes & connectors bound to
 * OOXML SchemeColor slots (+mj-lt / +mn-lt theme fonts, >=12pt, WCAG AA contrast, 12-column safe zone).
 *
 * Relationship Atoms (6 General + 3 Consulting Frameworks):
 *   1. order      -> drawOrderFlow()       (3-5 sequential stages / workflow / milestone progression)
 *   2. link       -> drawLinkCausal()      (inputs / drivers -> central engine/hub -> outcomes)
 *   3. parent     -> drawParentTree()      (top goal -> 2-4 strategic pillars -> execution items)
 *   4. membership -> drawMembershipGrid()  (2-4 categorized containers with editable member cards)
 *   5. contrast   -> drawContrastSplit()   (left current/A vs right target/B with center delta axis)
 *   6. overlap    -> drawOverlapSynergy()  (2-3 translucent theme-tinted circles + synergy core callout)
 *   7. waterfall  -> drawWaterfallBridge() (financial / KPI bridge decomposing total -> +/- deltas -> end total)
 *   8. matrix_2x2 -> drawMatrix2x2()       (consulting 2x2 strategic quadrant matrix with axes & priority items)
 *   9. pyramid    -> drawPyramidModel()    (3-4 tier hierarchical pyramid with aligned right-side breakdown)
 *
 * All generated shapes are prefixed `DIAG_<atom>_...` so verify_deck.py validates bounds, contrast,
 * font size (>=12pt), and zero srgbClr cleanly without confusing them with master placeholders.
 */

const { addIcon } = require("./icon_registry.js");

const FONT_MAJOR = "+mj-lt";
const FONT_MINOR = "+mn-lt";

const DIAGRAM_ATOMS = [
  "order",
  "link",
  "parent",
  "membership",
  "contrast",
  "overlap",
  "waterfall",
  "matrix_2x2",
  "pyramid",
  "gantt",
  "nine_box",
  "funnel",
  "cycle",
  "swimlane",
];

function _r(n) {
  return Number(n.toFixed(3));
}

function _line(slide, pres, name, x1, y1, x2, y2, color, width = 0.75, extra = {}) {
  const minX = Math.min(x1, x2);
  const minY = Math.min(y1, y2);
  const w = Math.abs(x2 - x1);
  const h = Math.abs(y2 - y1);
  const flipV = (x2 >= x1 && y2 < y1) || (x2 < x1 && y2 >= y1);
  slide.addShape(pres.ShapeType.line, {
    objectName: name,
    x: _r(minX),
    y: _r(minY),
    w: _r(w),
    h: _r(h),
    flipV,
    line: { color, width, ...extra },
  });
}

/**
 * Add structured, native PowerPoint Speaker Notes (presentation script + buyer editing tips).
 *
 * @param {object} slide - PptxGenJS slide instance
 * @param {string|object} spec - Plain text OR { script, editTip, dataTip, extra }
 */
function addSlideNotes(slide, spec) {
  if (!slide || typeof slide.addNotes !== "function") return;
  if (typeof spec === "string") {
    const clean = spec.trim();
    if (clean) slide.addNotes(clean);
    return;
  }
  const { script = "", editTip = "", dataTip = "", extra = "" } = spec || {};
  const blocks = [];
  if (script.trim()) {
    blocks.push(`【汇报话术示例】\n${script.trim()}`);
  }
  const tips = [];
  if (editTip.trim()) tips.push(editTip.trim());
  if (dataTip.trim()) tips.push(`数据/图表替换：${dataTip.trim()}`);
  if (tips.length) {
    blocks.push(`【买家修改提示】\n${tips.join("\n")}`);
  }
  if (extra.trim()) {
    blocks.push(extra.trim());
  }
  if (blocks.length) {
    slide.addNotes(blocks.join("\n\n"));
  }
}

/**
 * 1. ORDER ATOM — Sequential Workflow / Stage Progression (3–5 steps)
 *
 * @param {object} slide
 * @param {object} pres
 * @param {object} opts
 * @param {Array<{tag?:string, title:string, desc:string, metric?:string, icon?:string, highlight?:boolean}>} opts.steps
 * @param {number} [opts.x=0.667]
 * @param {number} [opts.y=2.30]
 * @param {number} [opts.w=12.0]
 * @param {number} [opts.h=3.20]
 */
function drawOrderFlow(slide, pres, opts = {}) {
  const C = pres.SchemeColor;
  const S = pres.ShapeType;
  const {
    steps = [],
    x = 0.667,
    y = 2.30,
    w = 12.0,
    h = 3.20,
  } = opts;

  const list = steps.slice(0, 5);
  const n = list.length;
  if (!n) return;

  const gap = n >= 5 ? 0.24 : 0.34;
  const cardW = (w - gap * (n - 1)) / n;

  list.forEach((st, i) => {
    const cx = x + i * (cardW + gap);
    const isHi = Boolean(st.highlight);
    const bgCol = isHi ? C.accent1 : C.background2;
    const titleCol = isHi ? C.background1 : C.text1;
    const descCol = isHi ? C.background1 : C.accent3;
    const tagCol = isHi ? C.background1 : C.accent3;
    const barCol = isHi ? C.accent2 : C.accent1;

    // Card container
    slide.addShape(S.rect, {
      objectName: `DIAG_order_card_${i + 1}`,
      x: _r(cx),
      y: _r(y),
      w: _r(cardW),
      h: _r(h),
      fill: { color: bgCol },
      line: { color: C.accent4, width: 0.75 },
    });

    // Top structural bar
    slide.addShape(S.rect, {
      objectName: `DIAG_order_bar_${i + 1}`,
      x: _r(cx),
      y: _r(y),
      w: _r(cardW),
      h: 0.08,
      fill: { color: barCol },
      line: { type: "none" },
    });

    const padX = 0.22;
    const innerW = cardW - padX * 2;
    let curY = y + 0.24;

    if (st.icon) {
      addIcon(slide, pres, st.icon, {
        x: _r(cx + padX),
        y: _r(curY),
        size: 0.36,
        color: isHi ? C.background1 : C.accent1,
        accentColor: C.accent2,
        badgeBg: isHi ? null : C.background1,
        surfaceBg: isHi ? C.accent1 : C.background1,
      });
    }

    const tagText = st.tag || `阶段 ${i + 1}`;
    slide.addText(tagText, {
      objectName: `DIAG_order_tag_${i + 1}`,
      x: _r(cx + padX + (st.icon ? 0.46 : 0)),
      y: _r(curY + (st.icon ? 0.05 : 0)),
      w: _r(innerW - (st.icon ? 0.46 : 0)),
      h: 0.28,
      fontFace: FONT_MINOR,
      fontSize: 12,
      bold: true,
      color: tagCol,
      margin: 0,
      valign: "middle",
    });

    curY += st.icon ? 0.50 : 0.36;

    slide.addText(st.title || "", {
      objectName: `DIAG_order_title_${i + 1}`,
      x: _r(cx + padX),
      y: _r(curY),
      w: _r(innerW),
      h: 0.56,
      fontFace: FONT_MAJOR,
      fontSize: 16,
      bold: true,
      color: titleCol,
      margin: 0,
      valign: "top",
    });

    curY += 0.62;

    slide.addText(st.desc || "", {
      objectName: `DIAG_order_desc_${i + 1}`,
      x: _r(cx + padX),
      y: _r(curY),
      w: _r(innerW),
      h: _r(Math.max(0.8, y + h - curY - (st.metric ? 0.68 : 0.22))),
      fontFace: FONT_MINOR,
      fontSize: 13,
      color: descCol,
      lineSpacingMultiple: 1.35,
      margin: 0,
      valign: "top",
    });

    if (st.metric) {
      _line(slide, pres, `DIAG_order_sep_${i + 1}`, cx + padX, y + h - 0.60, cx + cardW - padX, y + h - 0.60, isHi ? C.background2 : C.accent4, 0.5);
      slide.addText(st.metric, {
        objectName: `DIAG_order_metric_${i + 1}`,
        x: _r(cx + padX),
        y: _r(y + h - 0.52),
        w: _r(innerW),
        h: 0.36,
        fontFace: FONT_MINOR,
        fontSize: 13,
        bold: true,
        color: titleCol,
        margin: 0,
        valign: "middle",
      });
    }

    // Directional connector arrow between steps
    if (i < n - 1) {
      const midY = y + h * 0.5;
      const ax1 = cx + cardW + 0.04;
      const ax2 = cx + cardW + gap - 0.04;
      _line(slide, pres, `DIAG_order_arrow_${i + 1}`, ax1, midY, ax2, midY, C.accent1, 1.5, {
        endArrowType: "triangle",
      });
    }
  });
}

/**
 * 2. LINK ATOM — Causal / Driver -> Central Hub -> Outcome Flow
 *
 * @param {object} slide
 * @param {object} pres
 * @param {object} opts
 * @param {Array<{title:string, desc?:string, icon?:string}>} opts.sources - 2..4 left drivers
 * @param {{tag?:string, title:string, desc?:string, icon?:string}} opts.hub - center engine/mechanism
 * @param {Array<{title:string, desc?:string, metric?:string, icon?:string}>} opts.outcomes - 2..4 right outcomes
 */
function drawLinkCausal(slide, pres, opts = {}) {
  const C = pres.SchemeColor;
  const S = pres.ShapeType;
  const {
    sources = [],
    hub = { tag: "核心机制", title: "业务引擎", desc: "连接驱动因子与产出结果" },
    outcomes = [],
    x = 0.667,
    y = 2.28,
    w = 12.0,
    h = 3.30,
  } = opts;

  const leftList = sources.slice(0, 4);
  const rightList = outcomes.slice(0, 4);

  const sideW = 3.55;
  const hubW = 3.20;
  const connGap = (w - sideW * 2 - hubW) / 2; // ~0.85in each side
  const leftX = x;
  const hubX = x + sideW + connGap;
  const rightX = hubX + hubW + connGap;
  const centerY = y + h / 2;

  // Draw left driver cards
  const renderColumn = (items, colX, sideKey) => {
    const cnt = Math.max(1, items.length);
    const vGap = 0.20;
    const cardH = (h - vGap * (cnt - 1)) / cnt;
    items.forEach((it, idx) => {
      const cy = y + idx * (cardH + vGap);
      const isRight = sideKey === "out";
      slide.addShape(S.rect, {
        objectName: `DIAG_link_${sideKey}_card_${idx + 1}`,
        x: _r(colX),
        y: _r(cy),
        w: _r(sideW),
        h: _r(cardH),
        fill: { color: C.background2 },
        line: { color: C.accent4, width: 0.75 },
      });
      // Vertical indicator strip
      slide.addShape(S.rect, {
        objectName: `DIAG_link_${sideKey}_bar_${idx + 1}`,
        x: _r(isRight ? colX + sideW - 0.08 : colX),
        y: _r(cy),
        w: 0.08,
        h: _r(cardH),
        fill: { color: isRight ? C.accent2 : C.accent1 },
        line: { type: "none" },
      });

      const padL = isRight ? 0.18 : 0.22;
      let textX = colX + padL;
      let textW = sideW - 0.42;
      if (it.icon) {
        addIcon(slide, pres, it.icon, {
          x: _r(textX),
          y: _r(cy + (cardH - 0.34) / 2),
          size: 0.34,
          color: C.accent1,
          accentColor: C.accent2,
        });
        textX += 0.44;
        textW -= 0.44;
      }

      const runs = [
        {
          text: it.title || "",
          options: { fontFace: FONT_MINOR, fontSize: 14, bold: true, color: C.text1, breakLine: Boolean(it.desc) },
        },
      ];
      if (it.desc) {
        runs.push({
          text: it.desc,
          options: { fontFace: FONT_MINOR, fontSize: 12, color: C.accent3 },
        });
      }
      slide.addText(runs, {
        objectName: `DIAG_link_${sideKey}_txt_${idx + 1}`,
        x: _r(textX),
        y: _r(cy + 0.08),
        w: _r(textW),
        h: _r(cardH - 0.16),
        valign: "middle",
        margin: 0,
        lineSpacingMultiple: 1.25,
      });

      // Connector line to/from hub
      const nodeMidY = cy + cardH / 2;
      if (!isRight) {
        _line(slide, pres, `DIAG_link_conn_in_${idx + 1}`, colX + sideW + 0.04, nodeMidY, hubX - 0.04, centerY, C.accent1, 1.0, {
          endArrowType: "triangle",
        });
      } else {
        _line(slide, pres, `DIAG_link_conn_out_${idx + 1}`, hubX + hubW + 0.04, centerY, colX - 0.04, nodeMidY, C.accent2, 1.0, {
          endArrowType: "triangle",
        });
      }
    });
  };

  renderColumn(leftList, leftX, "src");

  // Center Hub Card
  const hubH = Math.min(h, 2.50);
  const hubY = y + (h - hubH) / 2;
  slide.addShape(S.rect, {
    objectName: "DIAG_link_hub_bg",
    x: _r(hubX),
    y: _r(hubY),
    w: _r(hubW),
    h: _r(hubH),
    fill: { color: C.accent1 },
    line: { type: "none" },
  });
  slide.addShape(S.rect, {
    objectName: "DIAG_link_hub_accent",
    x: _r(hubX),
    y: _r(hubY),
    w: _r(hubW),
    h: 0.09,
    fill: { color: C.accent2 },
    line: { type: "none" },
  });

  if (hub.icon) {
    addIcon(slide, pres, hub.icon, {
      x: _r(hubX + (hubW - 0.42) / 2),
      y: _r(hubY + 0.24),
      size: 0.42,
      color: C.background1,
      accentColor: C.accent2,
      surfaceBg: C.accent1,
    });
  }

  const hubRuns = [];
  if (hub.tag) {
    hubRuns.push({
      text: hub.tag,
      options: { fontFace: FONT_MINOR, fontSize: 12, bold: true, color: C.background2, breakLine: true },
    });
  }
  hubRuns.push({
    text: hub.title || "",
    options: { fontFace: FONT_MAJOR, fontSize: 18, bold: true, color: C.background1, breakLine: Boolean(hub.desc) },
  });
  if (hub.desc) {
    hubRuns.push({
      text: hub.desc,
      options: { fontFace: FONT_MINOR, fontSize: 13, color: C.background1 },
    });
  }

  slide.addText(hubRuns, {
    objectName: "DIAG_link_hub_txt",
    x: _r(hubX + 0.24),
    y: _r(hubY + (hub.icon ? 0.72 : 0.26)),
    w: _r(hubW - 0.48),
    h: _r(hubH - (hub.icon ? 0.88 : 0.44)),
    align: "center",
    valign: "middle",
    margin: 0,
    lineSpacingMultiple: 1.35,
  });

  renderColumn(rightList, rightX, "out");
}

/**
 * 3. PARENT ATOM — Hierarchical Tree Decomposition (Root -> 2..4 Branches -> Leaves)
 *
 * @param {object} slide
 * @param {object} pres
 * @param {object} opts
 * @param {{tag?:string, title:string}} opts.root
 * @param {Array<{title:string, icon?:string, children:string[]}>} opts.branches - 2..4 branches
 */
function drawParentTree(slide, pres, opts = {}) {
  const C = pres.SchemeColor;
  const S = pres.ShapeType;
  const {
    root = { tag: "北极星总目标", title: "年度核心战略目标" },
    branches = [],
    x = 0.667,
    y = 2.25,
    w = 12.0,
    h = 3.40,
  } = opts;

  const list = branches.slice(0, 4);
  const n = list.length;
  if (!n) return;

  // Root node centered on top
  const rootW = Math.min(w - 1.2, 6.40);
  const rootH = 0.72;
  const rootX = x + (w - rootW) / 2;
  const rootY = y;

  slide.addShape(S.rect, {
    objectName: "DIAG_parent_root_bg",
    x: _r(rootX),
    y: _r(rootY),
    w: _r(rootW),
    h: _r(rootH),
    fill: { color: C.accent1 },
    line: { type: "none" },
  });
  slide.addText(
    [
      ...(root.tag ? [{ text: `${root.tag}  `, options: { fontFace: FONT_MINOR, fontSize: 12, bold: true, color: C.background2 } }] : []),
      { text: root.title || "", options: { fontFace: FONT_MAJOR, fontSize: 16, bold: true, color: C.background1 } },
    ],
    {
      objectName: "DIAG_parent_root_txt",
      x: _r(rootX + 0.16),
      y: _r(rootY + 0.06),
      w: _r(rootW - 0.32),
      h: _r(rootH - 0.12),
      align: "center",
      valign: "middle",
      margin: 0,
    }
  );

  // Orthogonal connector bus
  const busY = rootY + rootH + 0.24;
  const branchY = busY + 0.24;
  const branchH = 0.56;
  const leafTopY = branchY + branchH + 0.16;
  const leafAreaH = Math.max(1.2, y + h - leafTopY);

  const gap = 0.28;
  const colW = (w - gap * (n - 1)) / n;
  const centers = list.map((_, i) => x + i * (colW + gap) + colW / 2);

  // Trunk down from root to bus
  _line(slide, pres, "DIAG_parent_trunk", x + w / 2, rootY + rootH, x + w / 2, busY, C.accent1, 1.0);
  // Horizontal bus
  if (n > 1) {
    _line(slide, pres, "DIAG_parent_bus", centers[0], busY, centers[n - 1], busY, C.accent1, 1.0);
  }

  list.forEach((br, i) => {
    const bx = x + i * (colW + gap);
    const cx = centers[i];
    // Vertical drop to branch
    _line(slide, pres, `DIAG_parent_drop_${i + 1}`, cx, busY, cx, branchY, C.accent1, 1.0);

    // Branch header card
    slide.addShape(S.rect, {
      objectName: `DIAG_parent_branch_bg_${i + 1}`,
      x: _r(bx),
      y: _r(branchY),
      w: _r(colW),
      h: _r(branchH),
      fill: { color: C.background2 },
      line: { color: C.accent1, width: 0.75 },
    });
    slide.addShape(S.rect, {
      objectName: `DIAG_parent_branch_bar_${i + 1}`,
      x: _r(bx),
      y: _r(branchY),
      w: 0.08,
      h: _r(branchH),
      fill: { color: i === 0 ? C.accent2 : C.accent1 },
      line: { type: "none" },
    });

    let tOff = 0.18;
    if (br.icon) {
      addIcon(slide, pres, br.icon, {
        x: _r(bx + 0.16),
        y: _r(branchY + (branchH - 0.30) / 2),
        size: 0.30,
        color: C.accent1,
        accentColor: C.accent2,
      });
      tOff = 0.54;
    }
    slide.addText(br.title || "", {
      objectName: `DIAG_parent_branch_txt_${i + 1}`,
      x: _r(bx + tOff),
      y: _r(branchY + 0.04),
      w: _r(colW - tOff - 0.12),
      h: _r(branchH - 0.08),
      fontFace: FONT_MINOR,
      fontSize: 14,
      bold: true,
      color: C.text1,
      valign: "middle",
      margin: 0,
    });

    // Leaf items
    const leaves = (br.children || []).slice(0, 3);
    const lGap = 0.12;
    const leafH = leaves.length ? (leafAreaH - lGap * (leaves.length - 1)) / leaves.length : leafAreaH;
    leaves.forEach((lf, j) => {
      const ly = leafTopY + j * (leafH + lGap);
      slide.addShape(S.rect, {
        objectName: `DIAG_parent_leaf_bg_${i + 1}_${j + 1}`,
        x: _r(bx),
        y: _r(ly),
        w: _r(colW),
        h: _r(leafH),
        fill: { color: C.background1 },
        line: { color: C.accent4, width: 0.75 },
      });
      slide.addText(lf, {
        objectName: `DIAG_parent_leaf_txt_${i + 1}_${j + 1}`,
        x: _r(bx + 0.16),
        y: _r(ly + 0.04),
        w: _r(colW - 0.32),
        h: _r(leafH - 0.08),
        fontFace: FONT_MINOR,
        fontSize: 12,
        color: C.text1,
        valign: "middle",
        margin: 0,
        lineSpacingMultiple: 1.2,
      });
    });
  });
}

/**
 * 4. MEMBERSHIP ATOM — Categorized Groups & Member Cards (2–4 groups)
 *
 * @param {object} slide
 * @param {object} pres
 * @param {object} opts
 * @param {Array<{name:string, badge?:string, icon?:string, items:string[], highlight?:boolean}>} opts.groups
 */
function drawMembershipGrid(slide, pres, opts = {}) {
  const C = pres.SchemeColor;
  const S = pres.ShapeType;
  const {
    groups = [],
    x = 0.667,
    y = 2.28,
    w = 12.0,
    h = 3.32,
  } = opts;

  const list = groups.slice(0, 4);
  const n = list.length;
  if (!n) return;

  const gap = 0.26;
  const grpW = (w - gap * (n - 1)) / n;

  list.forEach((grp, i) => {
    const gx = x + i * (grpW + gap);
    const isHi = Boolean(grp.highlight);

    // Outer membership container
    slide.addShape(S.rect, {
      objectName: `DIAG_member_group_bg_${i + 1}`,
      x: _r(gx),
      y: _r(y),
      w: _r(grpW),
      h: _r(h),
      fill: { color: C.background2 },
      line: { color: isHi ? C.accent1 : C.accent4, width: 0.75 },
    });

    // Header band
    const hdrH = 0.58;
    slide.addShape(S.rect, {
      objectName: `DIAG_member_hdr_bg_${i + 1}`,
      x: _r(gx),
      y: _r(y),
      w: _r(grpW),
      h: _r(hdrH),
      fill: { color: isHi ? C.accent1 : C.text2 },
      line: { type: "none" },
    });

    let titleX = gx + 0.18;
    if (grp.icon) {
      addIcon(slide, pres, grp.icon, {
        x: _r(gx + 0.16),
        y: _r(y + 0.14),
        size: 0.30,
        color: C.background1,
        accentColor: C.accent2,
        surfaceBg: isHi ? C.accent1 : C.text2,
      });
      titleX += 0.38;
    }

    const titleText = grp.badge ? `${grp.name} · ${grp.badge}` : grp.name || "";
    slide.addText(titleText, {
      objectName: `DIAG_member_hdr_txt_${i + 1}`,
      x: _r(titleX),
      y: _r(y + 0.06),
      w: _r(gx + grpW - titleX - 0.14),
      h: _r(hdrH - 0.12),
      fontFace: FONT_MINOR,
      fontSize: 14,
      bold: true,
      color: C.background1,
      valign: "middle",
      margin: 0,
    });

    // Member items inside container
    const members = (grp.items || []).slice(0, 4);
    const pad = 0.16;
    const innerTop = y + hdrH + pad;
    const innerH = h - hdrH - pad * 2;
    const mGap = 0.12;
    const mH = members.length ? (innerH - mGap * (members.length - 1)) / members.length : innerH;

    members.forEach((m, j) => {
      const my = innerTop + j * (mH + mGap);
      slide.addShape(S.rect, {
        objectName: `DIAG_member_item_bg_${i + 1}_${j + 1}`,
        x: _r(gx + pad),
        y: _r(my),
        w: _r(grpW - pad * 2),
        h: _r(mH),
        fill: { color: C.background1 },
        line: { color: C.accent4, width: 0.5 },
      });
      slide.addText(m, {
        objectName: `DIAG_member_item_txt_${i + 1}_${j + 1}`,
        x: _r(gx + pad + 0.14),
        y: _r(my + 0.04),
        w: _r(grpW - pad * 2 - 0.28),
        h: _r(mH - 0.08),
        fontFace: FONT_MINOR,
        fontSize: 13,
        color: C.text1,
        valign: "middle",
        margin: 0,
      });
    });
  });
}

/**
 * 5. CONTRAST ATOM — Symmetric Dual-Panel Comparison (Before vs After / Plan A vs Plan B)
 *
 * @param {object} slide
 * @param {object} pres
 * @param {object} opts
 * @param {{tag?:string, title:string, items:Array<{label:string, value:string}>}} opts.left
 * @param {{tag?:string, title:string, items:Array<{label:string, value:string}>}} opts.right
 * @param {string} [opts.dividerLabel="VS"]
 */
function drawContrastSplit(slide, pres, opts = {}) {
  const C = pres.SchemeColor;
  const S = pres.ShapeType;
  const {
    left = { tag: "现状 / 传统模式", title: "原有方案", items: [] },
    right = { tag: "升级 / 目标模式", title: "新架构方案", items: [] },
    dividerLabel = "VS",
    x = 0.667,
    y = 2.28,
    w = 12.0,
    h = 3.32,
  } = opts;

  const centerGap = 0.72;
  const panelW = (w - centerGap) / 2;
  const leftX = x;
  const rightX = x + panelW + centerGap;

  const renderPanel = (side, px, isTarget) => {
    const key = isTarget ? "right" : "left";
    slide.addShape(S.rect, {
      objectName: `DIAG_contrast_${key}_bg`,
      x: _r(px),
      y: _r(y),
      w: _r(panelW),
      h: _r(h),
      fill: { color: isTarget ? C.background2 : C.background1 },
      line: { color: isTarget ? C.accent1 : C.accent4, width: 0.75 },
    });
    slide.addShape(S.rect, {
      objectName: `DIAG_contrast_${key}_bar`,
      x: _r(px),
      y: _r(y),
      w: _r(panelW),
      h: 0.09,
      fill: { color: isTarget ? C.accent2 : C.accent3 },
      line: { type: "none" },
    });

    slide.addText(
      [
        ...(side.tag ? [{ text: `${side.tag}  `, options: { fontFace: FONT_MINOR, fontSize: 12, bold: true, color: C.accent3 } }] : []),
        { text: side.title || "", options: { fontFace: FONT_MAJOR, fontSize: 17, bold: true, color: C.text1 } },
      ],
      {
        objectName: `DIAG_contrast_${key}_hdr`,
        x: _r(px + 0.24),
        y: _r(y + 0.20),
        w: _r(panelW - 0.48),
        h: 0.44,
        valign: "middle",
        margin: 0,
      }
    );

    _line(slide, pres, `DIAG_contrast_${key}_sep`, px + 0.24, y + 0.72, px + panelW - 0.24, y + 0.72, C.accent4, 0.5);

    const rows = (side.items || []).slice(0, 4);
    const listTop = y + 0.86;
    const listH = h - 1.04;
    const rowH = rows.length ? listH / rows.length : listH;

    rows.forEach((rw, idx) => {
      const ry = listTop + idx * rowH;
      if (idx > 0) {
        _line(slide, pres, `DIAG_contrast_${key}_rsep_${idx}`, px + 0.24, ry, px + panelW - 0.24, ry, C.accent4, 0.5);
      }
      slide.addText(rw.label || "", {
        objectName: `DIAG_contrast_${key}_lbl_${idx + 1}`,
        x: _r(px + 0.24),
        y: _r(ry + 0.06),
        w: 1.50,
        h: _r(rowH - 0.12),
        fontFace: FONT_MINOR,
        fontSize: 13,
        bold: true,
        color: isTarget ? C.accent1 : C.accent3,
        valign: "middle",
        margin: 0,
      });
      slide.addText(rw.value || "", {
        objectName: `DIAG_contrast_${key}_val_${idx + 1}`,
        x: _r(px + 1.82),
        y: _r(ry + 0.06),
        w: _r(panelW - 2.06),
        h: _r(rowH - 0.12),
        fontFace: FONT_MINOR,
        fontSize: 13,
        bold: isTarget,
        color: C.text1,
        valign: "middle",
        margin: 0,
      });
    });
  };

  renderPanel(left, leftX, false);
  renderPanel(right, rightX, true);

  // Center divider badge
  const cx = x + panelW + centerGap / 2;
  const badgeSz = 0.54;
  _line(slide, pres, "DIAG_contrast_axis", cx, y + 0.15, cx, y + h - 0.15, C.accent4, 0.75);
  slide.addShape(S.ellipse, {
    objectName: "DIAG_contrast_badge_bg",
    x: _r(cx - badgeSz / 2),
    y: _r(y + (h - badgeSz) / 2),
    w: badgeSz,
    h: badgeSz,
    fill: { color: C.accent1 },
    line: { type: "none" },
  });
  slide.addText(dividerLabel, {
    objectName: "DIAG_contrast_badge_txt",
    x: _r(cx - badgeSz / 2),
    y: _r(y + (h - badgeSz) / 2),
    w: badgeSz,
    h: badgeSz,
    fontFace: FONT_MINOR,
    fontSize: 12,
    bold: true,
    color: C.background1,
    align: "center",
    valign: "middle",
    margin: 0,
  });
}

/**
 * 6. OVERLAP ATOM — Synergy / Venn Intersection Model (2 or 3 overlapping domains + right-side callouts)
 *
 * @param {object} slide
 * @param {object} pres
 * @param {object} opts
 * @param {Array<{title:string, desc:string}>} opts.domains - 2 or 3 overlapping circles
 * @param {{title:string, desc?:string}} opts.center - core synergy intersection
 */
function drawOverlapSynergy(slide, pres, opts = {}) {
  const C = pres.SchemeColor;
  const S = pres.ShapeType;
  const {
    domains = [],
    center = { title: "增长飞轮", desc: "三力合一形成复利护城河" },
    x = 0.667,
    y = 2.25,
    w = 12.0,
    h = 3.40,
  } = opts;

  const list = domains.slice(0, 3);
  if (list.length < 2) return;

  // Left visual canvas (cols 1..6 ~5.88in) + Right structured breakdown (cols 7..12 ~5.88in)
  const diagW = 5.60;
  const infoX = x + diagW + 0.48;
  const infoW = w - diagW - 0.48;
  const centerX = x + diagW / 2;
  const centerY = y + h / 2;

  const tints = [C.accent1, C.accent2, C.accent5];

  if (list.length === 2) {
    const r = 1.48;
    const dx = 0.92;
    const coords = [
      { cx: centerX - dx, cy: centerY, lblX: centerX - dx - 1.05, lblY: centerY - 0.30 },
      { cx: centerX + dx, cy: centerY, lblX: centerX + dx - 0.05, lblY: centerY - 0.30 },
    ];
    coords.forEach((pt, idx) => {
      slide.addShape(S.ellipse, {
        objectName: `DIAG_overlap_circle_${idx + 1}`,
        x: _r(pt.cx - r),
        y: _r(pt.cy - r),
        w: _r(r * 2),
        h: _r(r * 2),
        fill: { color: tints[idx], transparency: 78 },
        line: { color: tints[idx], width: 1.5 },
      });
      slide.addText(list[idx].title, {
        objectName: `DIAG_overlap_clbl_${idx + 1}`,
        x: _r(pt.lblX),
        y: _r(pt.lblY),
        w: 1.15,
        h: 0.60,
        fontFace: FONT_MINOR,
        fontSize: 13,
        bold: true,
        color: C.text1,
        align: "center",
        valign: "middle",
        margin: 0,
      });
    });
  } else {
    const r = 1.18;
    const coords = [
      { cx: centerX, cy: centerY - 0.56, lblX: centerX - 0.80, lblY: centerY - 1.42 },
      { cx: centerX - 0.78, cy: centerY + 0.46, lblX: centerX - 1.72, lblY: centerY + 0.40 },
      { cx: centerX + 0.78, cy: centerY + 0.46, lblX: centerX + 0.62, lblY: centerY + 0.40 },
    ];
    coords.forEach((pt, idx) => {
      slide.addShape(S.ellipse, {
        objectName: `DIAG_overlap_circle_${idx + 1}`,
        x: _r(pt.cx - r),
        y: _r(pt.cy - r),
        w: _r(r * 2),
        h: _r(r * 2),
        fill: { color: tints[idx], transparency: 80 },
        line: { color: tints[idx], width: 1.5 },
      });
      slide.addText(list[idx].title, {
        objectName: `DIAG_overlap_clbl_${idx + 1}`,
        x: _r(pt.lblX),
        y: _r(pt.lblY),
        w: 1.50,
        h: 0.42,
        fontFace: FONT_MINOR,
        fontSize: 13,
        bold: true,
        color: C.text1,
        align: "center",
        valign: "middle",
        margin: 0,
      });
    });
  }

  // Center core pill
  const coreW = 1.38;
  const coreH = 0.54;
  slide.addShape(S.rect, {
    objectName: "DIAG_overlap_core_bg",
    x: _r(centerX - coreW / 2),
    y: _r(centerY - coreH / 2 + (list.length === 3 ? 0.10 : 0)),
    w: coreW,
    h: coreH,
    fill: { color: C.accent1 },
    line: { type: "none" },
  });
  slide.addText(center.title || "核心交集", {
    objectName: "DIAG_overlap_core_txt",
    x: _r(centerX - coreW / 2 + 0.06),
    y: _r(centerY - coreH / 2 + (list.length === 3 ? 0.10 : 0)),
    w: _r(coreW - 0.12),
    h: coreH,
    fontFace: FONT_MINOR,
    fontSize: 12,
    bold: true,
    color: C.background1,
    align: "center",
    valign: "middle",
    margin: 0,
  });

  // Right-hand structured legend & synergy takeaway cards
  const cards = [
    ...list.map((d, idx) => ({ title: d.title, desc: d.desc, bar: tints[idx], isCore: false })),
    { title: `交集价值 · ${center.title || ""}`, desc: center.desc || "", bar: C.accent2, isCore: true },
  ];
  const cGap = 0.14;
  const cH = (h - cGap * (cards.length - 1)) / cards.length;
  cards.forEach((cd, idx) => {
    const cy = y + idx * (cH + cGap);
    slide.addShape(S.rect, {
      objectName: `DIAG_overlap_info_bg_${idx + 1}`,
      x: _r(infoX),
      y: _r(cy),
      w: _r(infoW),
      h: _r(cH),
      fill: { color: cd.isCore ? C.accent1 : C.background2 },
      line: { color: cd.isCore ? C.accent1 : C.accent4, width: 0.5 },
    });
    slide.addShape(S.rect, {
      objectName: `DIAG_overlap_info_bar_${idx + 1}`,
      x: _r(infoX),
      y: _r(cy),
      w: 0.08,
      h: _r(cH),
      fill: { color: cd.bar },
      line: { type: "none" },
    });
    slide.addText(
      [
        {
          text: `${cd.title}  `,
          options: { fontFace: FONT_MINOR, fontSize: 13, bold: true, color: cd.isCore ? C.background1 : C.text1 },
        },
        {
          text: cd.desc || "",
          options: { fontFace: FONT_MINOR, fontSize: 12, color: cd.isCore ? C.background2 : C.accent3 },
        },
      ],
      {
        objectName: `DIAG_overlap_info_txt_${idx + 1}`,
        x: _r(infoX + 0.22),
        y: _r(cy + 0.05),
        w: _r(infoW - 0.36),
        h: _r(cH - 0.10),
        valign: "middle",
        margin: 0,
        lineSpacingMultiple: 1.25,
      }
    );
  });
}

/**
 * 7. WATERFALL ATOM — Consulting Bridge / Financial Variance Waterfall (4–8 bars)
 *
 * @param {object} slide
 * @param {object} pres
 * @param {object} opts
 * @param {Array<{label:string, value:number, type:"total"|"pos"|"neg", display?:string, highlight?:boolean}>} opts.bars
 * @param {string} [opts.unit=""] - Optional unit suffix shown in auto-formatted labels (e.g. "万")
 */
function drawWaterfallBridge(slide, pres, opts = {}) {
  const C = pres.SchemeColor;
  const S = pres.ShapeType;
  const {
    bars = [],
    unit = "",
    x = 0.667,
    y = 2.28,
    w = 12.0,
    h = 3.32,
  } = opts;

  const list = bars.slice(0, 8);
  const n = list.length;
  if (!n) return;

  // Compute start/end cumulative coordinates
  let running = 0;
  const computed = list.map((b, idx) => {
    const t = b.type || (idx === 0 || idx === n - 1 ? "total" : b.value >= 0 ? "pos" : "neg");
    let low, high, endVal;
    if (t === "total") {
      low = Math.min(0, b.value);
      high = Math.max(0, b.value);
      endVal = b.value;
      running = b.value;
    } else {
      const nextVal = running + b.value;
      low = Math.min(running, nextVal);
      high = Math.max(running, nextVal);
      endVal = nextVal;
      running = nextVal;
    }
    return { ...b, type: t, low, high, endVal };
  });

  const minVal = Math.min(0, ...computed.map((c) => c.low));
  const maxVal = Math.max(1, ...computed.map((c) => c.high));
  const valSpan = (maxVal - minVal) * 1.12 || 1;

  const plotTop = y + 0.44; // room for top value labels
  const plotBot = y + h - 0.62; // room for baseline + category labels
  const plotH = Math.max(1.4, plotBot - plotTop);

  const valToY = (v) => plotBot - ((v - minVal) / valSpan) * plotH;
  const zeroY = valToY(0);

  // Subtle horizontal reference lines (top/mid) + solid baseline
  _line(slide, pres, "DIAG_waterfall_grid_top", x, plotTop, x + w, plotTop, C.accent4, 0.5);
  _line(slide, pres, "DIAG_waterfall_grid_mid", x, (plotTop + zeroY) / 2, x + w, (plotTop + zeroY) / 2, C.accent4, 0.5);
  _line(slide, pres, "DIAG_waterfall_axis", x, zeroY, x + w, zeroY, C.text1, 0.75);

  const slotW = w / n;
  const barW = Math.min(1.18, slotW * 0.56);

  computed.forEach((item, i) => {
    const cx = x + i * slotW + (slotW - barW) / 2;
    const yTop = valToY(item.high);
    const yBot = valToY(item.low);
    const bh = Math.max(0.08, yBot - yTop);

    let fillCol = C.accent1;
    if (item.highlight) fillCol = C.accent2;
    else if (item.type === "pos") fillCol = C.accent5;
    else if (item.type === "neg") fillCol = C.accent6;

    slide.addShape(S.rect, {
      objectName: `DIAG_waterfall_bar_${i + 1}`,
      x: _r(cx),
      y: _r(yTop),
      w: _r(barW),
      h: _r(bh),
      fill: { color: fillCol },
      line: { type: "none" },
    });

    // Connector line to next bar at current running level
    if (i < n - 1) {
      const connY = valToY(item.endVal);
      const nextLeft = x + (i + 1) * slotW + (slotW - barW) / 2;
      _line(slide, pres, `DIAG_waterfall_conn_${i + 1}`, cx + barW, connY, nextLeft, connY, C.accent4, 0.5, {
        dashType: "dash",
      });
    }

    // Formatted data label above bar (deltas include ▲+ / ▼− for V20 compliance)
    let lbl = item.display;
    if (!lbl) {
      if (item.type === "total") {
        lbl = `${item.value}${unit}`;
      } else if (item.value >= 0) {
        lbl = `▲+${item.value}${unit}`;
      } else {
        lbl = `▼−${Math.abs(item.value)}${unit}`;
      }
    }

    slide.addText(lbl, {
      objectName: `DIAG_waterfall_val_${i + 1}`,
      x: _r(cx - 0.22),
      y: _r(Math.max(y, yTop - 0.34)),
      w: _r(barW + 0.44),
      h: 0.30,
      fontFace: FONT_MINOR,
      fontSize: 12,
      bold: true,
      color: item.type === "pos" ? C.accent5 : item.type === "neg" ? C.accent6 : C.text1,
      align: "center",
      valign: "bottom",
      margin: 0,
    });

    // Category label below axis
    slide.addText(item.label || "", {
      objectName: `DIAG_waterfall_cat_${i + 1}`,
      x: _r(x + i * slotW + 0.04),
      y: _r(zeroY + 0.10),
      w: _r(slotW - 0.08),
      h: 0.46,
      fontFace: FONT_MINOR,
      fontSize: 12,
      bold: item.type === "total",
      color: item.type === "total" ? C.text1 : C.accent3,
      align: "center",
      valign: "top",
      margin: 0,
    });
  });
}

/**
 * 8. MATRIX 2x2 ATOM — Consulting Strategic Quadrant Matrix (Impact x Effort / SWOT / Risk)
 *
 * @param {object} slide
 * @param {object} pres
 * @param {object} opts
 * @param {string} [opts.yAxis="业务影响力"]
 * @param {string} [opts.xAxis="实施难度 / 投入度"]
 * @param {Array<{title:string, tag?:string, items:string[], highlight?:boolean, icon?:string}>} opts.quadrants - [TL, TR, BL, BR]
 */
function drawMatrix2x2(slide, pres, opts = {}) {
  const C = pres.SchemeColor;
  const S = pres.ShapeType;
  const {
    yAxis = "战略影响力",
    xAxis = "投入成本与实施复杂度",
    quadrants = [],
    x = 0.667,
    y = 2.26,
    w = 12.0,
    h = 3.36,
  } = opts;

  const qs = quadrants.slice(0, 4);
  if (qs.length < 4) return;

  const axisPadL = 0.54;
  const axisPadB = 0.42;
  const gridX = x + axisPadL;
  const gridY = y;
  const gridW = w - axisPadL;
  const gridH = h - axisPadB;

  const gap = 0.16;
  const qW = (gridW - gap) / 2;
  const qH = (gridH - gap) / 2;

  // Axes with arrows
  _line(slide, pres, "DIAG_matrix_yaxis", gridX - 0.10, gridY + gridH + 0.04, gridX - 0.10, gridY, C.text1, 0.75, {
    endArrowType: "triangle",
  });
  _line(slide, pres, "DIAG_matrix_xaxis", gridX - 0.10, gridY + gridH + 0.04, gridX + gridW, gridY + gridH + 0.04, C.text1, 0.75, {
    endArrowType: "triangle",
  });

  // Y-axis vertical label (stacked cleanly in left gutter, >=12pt)
  slide.addText(yAxis, {
    objectName: "DIAG_matrix_ylbl",
    x: _r(x),
    y: _r(gridY + 0.10),
    w: 0.40,
    h: _r(gridH - 0.20),
    fontFace: FONT_MINOR,
    fontSize: 12,
    bold: true,
    color: C.accent3,
    align: "center",
    valign: "middle",
    margin: 0,
  });

  // X-axis label centered below horizontal axis
  slide.addText(`${xAxis}  →`, {
    objectName: "DIAG_matrix_xlbl",
    x: _r(gridX),
    y: _r(gridY + gridH + 0.10),
    w: _r(gridW),
    h: 0.28,
    fontFace: FONT_MINOR,
    fontSize: 12,
    bold: true,
    color: C.accent3,
    align: "right",
    valign: "middle",
    margin: 0,
  });

  const positions = [
    { col: 0, row: 0 }, // TL
    { col: 1, row: 0 }, // TR
    { col: 0, row: 1 }, // BL
    { col: 1, row: 1 }, // BR
  ];

  qs.forEach((q, idx) => {
    const pos = positions[idx];
    const qx = gridX + pos.col * (qW + gap);
    const qy = gridY + pos.row * (qH + gap);
    const isHi = Boolean(q.highlight);

    slide.addShape(S.rect, {
      objectName: `DIAG_matrix_q_bg_${idx + 1}`,
      x: _r(qx),
      y: _r(qy),
      w: _r(qW),
      h: _r(qH),
      fill: { color: isHi ? C.background2 : C.background1 },
      line: { color: isHi ? C.accent1 : C.accent4, width: 0.75 },
    });
    slide.addShape(S.rect, {
      objectName: `DIAG_matrix_q_bar_${idx + 1}`,
      x: _r(qx),
      y: _r(qy),
      w: 0.08,
      h: _r(qH),
      fill: { color: isHi ? C.accent2 : C.accent1 },
      line: { type: "none" },
    });

    let titleX = qx + 0.20;
    if (q.icon) {
      addIcon(slide, pres, q.icon, {
        x: _r(qx + 0.18),
        y: _r(qy + 0.14),
        size: 0.28,
        color: C.accent1,
        accentColor: C.accent2,
        surfaceBg: isHi ? C.background2 : C.background1,
      });
      titleX += 0.34;
    }

    const hdrRuns = [
      { text: q.title || "", options: { fontFace: FONT_MINOR, fontSize: 14, bold: true, color: C.text1 } },
    ];
    if (q.tag) {
      hdrRuns.push({
        text: `  ·  ${q.tag}`,
        options: { fontFace: FONT_MINOR, fontSize: 12, bold: true, color: C.accent3 },
      });
    }
    slide.addText(hdrRuns, {
      objectName: `DIAG_matrix_q_hdr_${idx + 1}`,
      x: _r(titleX),
      y: _r(qy + 0.12),
      w: _r(qx + qW - titleX - 0.14),
      h: 0.32,
      valign: "middle",
      margin: 0,
    });

    const items = (q.items || []).slice(0, 3);
    const bodyText = items.map((it) => `▪ ${it}`).join("\n");
    slide.addText(bodyText, {
      objectName: `DIAG_matrix_q_body_${idx + 1}`,
      x: _r(qx + 0.22),
      y: _r(qy + 0.48),
      w: _r(qW - 0.36),
      h: _r(qH - 0.56),
      fontFace: FONT_MINOR,
      fontSize: 12,
      color: C.text1,
      lineSpacingMultiple: 1.28,
      valign: "top",
      margin: 0,
    });
  });
}

/**
 * 9. PYRAMID ATOM — 3–4 Tier Strategic Pyramid with Aligned Right-Side Breakdown
 *
 * @param {object} slide
 * @param {object} pres
 * @param {object} opts
 * @param {Array<{title:string, desc:string, metric?:string}>} opts.tiers - Ordered top (apex) -> bottom (base), 3..4 items
 */
function drawPyramidModel(slide, pres, opts = {}) {
  const C = pres.SchemeColor;
  const S = pres.ShapeType;
  const {
    tiers = [],
    x = 0.667,
    y = 2.26,
    w = 12.0,
    h = 3.36,
  } = opts;

  const list = tiers.slice(0, 4);
  const n = list.length;
  if (n < 2) return;

  const pyrAreaW = 5.10;
  const leaderGap = 0.42;
  const infoX = x + pyrAreaW + leaderGap;
  const infoW = w - pyrAreaW - leaderGap;
  const pyrCenterX = x + pyrAreaW / 2;

  const vGap = 0.12;
  const tierH = (h - vGap * (n - 1)) / n;

  // Tonal ramp from apex to base
  const fillRamp = [C.accent2, C.accent1, C.text2, C.background2];
  const txtRamp = [C.background1, C.background1, C.background1, C.text1];

  list.forEach((tier, i) => {
    const ty = y + i * (tierH + vGap);
    const frac = (i + 1) / n;
    const tw = Math.max(1.65, pyrAreaW * (0.30 + 0.70 * frac));
    const tx = pyrCenterX - tw / 2;

    const fillCol = fillRamp[Math.min(i, fillRamp.length - 1)];
    const txtCol = txtRamp[Math.min(i, txtRamp.length - 1)];

    slide.addShape(S.trapezoid || S.rect, {
      objectName: `DIAG_pyramid_tier_bg_${i + 1}`,
      x: _r(tx),
      y: _r(ty),
      w: _r(tw),
      h: _r(tierH),
      fill: { color: fillCol },
      line: i === n - 1 ? { color: C.accent4, width: 0.75 } : { type: "none" },
    });

    slide.addText(tier.title || "", {
      objectName: `DIAG_pyramid_tier_txt_${i + 1}`,
      x: _r(tx + 0.14),
      y: _r(ty + 0.04),
      w: _r(tw - 0.28),
      h: _r(tierH - 0.08),
      fontFace: FONT_MINOR,
      fontSize: 13,
      bold: true,
      color: txtCol,
      align: "center",
      valign: "middle",
      margin: 0,
    });

    // Horizontal leader line connecting trapezoid right edge to detail card
    const midY = ty + tierH / 2;
    const edgeRightX = tx + tw - (i === 0 ? 0.08 : 0.10);
    _line(slide, pres, `DIAG_pyramid_leader_${i + 1}`, edgeRightX, midY, infoX - 0.04, midY, C.accent4, 0.75);

    // Right-hand structured detail card
    slide.addShape(S.rect, {
      objectName: `DIAG_pyramid_card_bg_${i + 1}`,
      x: _r(infoX),
      y: _r(ty),
      w: _r(infoW),
      h: _r(tierH),
      fill: { color: i === 0 ? C.background2 : C.background1 },
      line: { color: i === 0 ? C.accent1 : C.accent4, width: 0.75 },
    });
    slide.addShape(S.rect, {
      objectName: `DIAG_pyramid_card_bar_${i + 1}`,
      x: _r(infoX),
      y: _r(ty),
      w: 0.08,
      h: _r(tierH),
      fill: { color: i === 0 ? C.accent2 : C.accent1 },
      line: { type: "none" },
    });

    // Two-tier hierarchy inside detail card: Line 1 = Title + Metric (right), Line 2 = Description (avoids orphan wraps)
    const hasMetric = Boolean(tier.metric);
    slide.addText(tier.title || "", {
      objectName: `DIAG_pyramid_card_title_${i + 1}`,
      x: _r(infoX + 0.22),
      y: _r(ty + 0.08),
      w: _r(hasMetric ? infoW - 2.10 : infoW - 0.34),
      h: 0.28,
      fontFace: FONT_MINOR,
      fontSize: 13,
      bold: true,
      color: C.text1,
      valign: "middle",
      margin: 0,
    });
    if (hasMetric) {
      slide.addText(tier.metric, {
        objectName: `DIAG_pyramid_card_metric_${i + 1}`,
        x: _r(infoX + infoW - 1.82),
        y: _r(ty + 0.08),
        w: 1.66,
        h: 0.28,
        fontFace: FONT_MINOR,
        fontSize: 12,
        bold: true,
        color: C.accent1,
        align: "right",
        valign: "middle",
        margin: 0,
      });
    }
    slide.addText(tier.desc || "", {
      objectName: `DIAG_pyramid_card_desc_${i + 1}`,
      x: _r(infoX + 0.22),
      y: _r(ty + 0.38),
      w: _r(infoW - 0.34),
      h: _r(Math.max(0.28, tierH - 0.44)),
      fontFace: FONT_MINOR,
      fontSize: 12,
      color: C.accent3,
      valign: "middle",
      margin: 0,
    });
  });
}

/**
 * 10. GANTT ATOM — PMO / Roadmap Native Editable Gantt Timeline
 *     (Left task lane + top period grid + semantic status bars + milestone diamonds + optional Today dashed line)
 *
 * @param {object} slide
 * @param {object} pres
 * @param {object} opts
 * @param {string[]} opts.periods - e.g. ["1月","2月",...,"6月"] or ["Q1","Q2","Q3","Q4"] (2..12)
 * @param {Array<{name:string, phase?:string, start:number, end:number, status?:string, owner?:string, milestone?:boolean}>} opts.tasks - 2..7 rows
 * @param {number} [opts.todayAt] - Optional 0..periods.length vertical dashed marker
 * @param {string} [opts.todayLabel="当前"]
 */
function drawGanttTimeline(slide, pres, opts = {}) {
  const C = pres.SchemeColor;
  const S = pres.ShapeType;
  const {
    periods = ["Q1", "Q2", "Q3", "Q4"],
    tasks = [],
    todayAt = null,
    todayLabel = "当前",
    x = 0.667,
    y = 2.18,
    w = 12.0,
    h = 3.52,
  } = opts;

  const rawPeriods = Array.isArray(periods) ? periods : [];
  const rawTasks = Array.isArray(tasks) ? tasks : [];
  if (rawPeriods.length < 2) {
    throw new Error(`Gantt diagram requires at least 2 periods (got ${rawPeriods.length}).`);
  }
  if (rawPeriods.length > 12) {
    throw new Error(
      `Gantt diagram supports at most 12 periods per slide (got ${rawPeriods.length}); please group periods or split into multiple slides.`
    );
  }
  if (rawTasks.length === 0) {
    throw new Error("Gantt diagram requires at least 1 task.");
  }
  if (rawTasks.length > 7) {
    throw new Error(
      `Gantt diagram supports at most 7 tasks per slide (got ${rawTasks.length}); please split tasks across multiple slides.`
    );
  }
  const pList = rawPeriods;
  const tList = rawTasks;

  const hasToday = todayAt !== null && todayAt !== undefined && todayAt !== "" && Number.isFinite(Number(todayAt));

  const labelW = 3.25;
  const gridX = x + labelW;
  const gridW = w - labelW;
  const colW = gridW / pList.length;

  const legendH = 0.28;
  const hdrH = 0.36;
  const todayFootH = hasToday ? 0.28 : 0.0;
  const tableY = y + legendH;
  const bodyY = tableY + hdrH;
  const bodyH = h - legendH - hdrH - todayFootH;
  const rowH = bodyH / tList.length;

  const STATUS_COLOR = {
    done: C.accent5,
    active: C.accent2,
    risk: C.accent6,
    planned: C.accent1,
  };
  const STATUS_LABEL = {
    done: "已完成",
    active: "进行中",
    risk: "风险/延期",
    planned: "计划中",
  };

  // Pre-validate tasks and collect used statuses for the dedicated top legend row
  const usedStatuses = new Set();
  const parsedTasks = tList.map((t, ri) => {
    const rawStart = Number(t.start);
    if (t.start === undefined || t.start === null || t.start === "" || !Number.isFinite(rawStart)) {
      throw new Error(
        `Gantt task #${ri + 1} ('${t.name || ""}') has invalid start=${JSON.stringify(t.start)}; expected a finite number.`
      );
    }
    const rawEnd =
      t.milestone && (t.end === undefined || t.end === null || t.end === "")
        ? rawStart
        : Number(t.end);
    if (
      (!t.milestone && (t.end === undefined || t.end === null || t.end === "")) ||
      !Number.isFinite(rawEnd)
    ) {
      throw new Error(
        `Gantt task #${ri + 1} ('${t.name || ""}') has invalid end=${JSON.stringify(t.end)}; expected a finite number.`
      );
    }
    if (!t.milestone && rawEnd < rawStart) {
      throw new Error(
        `Gantt task #${ri + 1} ('${t.name || ""}') has end (${rawEnd}) < start (${rawStart}); invalid negative duration cannot be silently converted to a milestone.`
      );
    }
    const st = STATUS_COLOR[t.status] ? t.status : "planned";
    usedStatuses.add(st);
    const sVal = Math.max(0, Math.min(pList.length, rawStart));
    const eVal = Math.max(sVal, Math.min(pList.length, rawEnd));
    const isMilestone = Boolean(t.milestone) || rawStart === rawEnd;
    return { t, ri, st, sVal, eVal, isMilestone };
  });

  // Dedicated top status legend row (completely separated from bottom today marker)
  let lx = x + 0.06;
  const ly = y + 0.02;
  ["done", "active", "planned", "risk"].forEach((st) => {
    if (!usedStatuses.has(st)) return;
    slide.addShape(S.rect, {
      objectName: `DIAG_gantt_leg_dot_${st}`,
      x: _r(lx),
      y: _r(ly + 0.04),
      w: 0.14,
      h: 0.14,
      fill: { color: STATUS_COLOR[st] },
      line: { type: "none" },
    });
    slide.addText(STATUS_LABEL[st], {
      objectName: `DIAG_gantt_leg_lbl_${st}`,
      x: _r(lx + 0.20),
      y: _r(ly - 0.01),
      w: 0.92,
      h: 0.24,
      fontFace: FONT_MINOR,
      fontSize: 12,
      color: C.accent3,
      valign: "middle",
      margin: 0,
    });
    lx += 1.18;
  });

  // Top header background
  slide.addShape(S.rect, {
    objectName: "DIAG_gantt_hdr_bg",
    x: _r(x),
    y: _r(tableY),
    w: _r(w),
    h: _r(hdrH),
    fill: { color: C.background2 },
    line: { type: "none" },
  });
  _line(slide, pres, "DIAG_gantt_hdr_btm", x, tableY + hdrH, x + w, tableY + hdrH, C.text1, 0.75);

  slide.addText("关键任务与里程碑", {
    objectName: "DIAG_gantt_hdr_task",
    x: _r(x + 0.14),
    y: _r(tableY + 0.03),
    w: _r(labelW - 0.24),
    h: _r(hdrH - 0.06),
    fontFace: FONT_MINOR,
    fontSize: 12,
    bold: true,
    color: C.text1,
    valign: "middle",
    margin: 0,
  });

  // Period header labels & vertical gridlines
  pList.forEach((pl, pi) => {
    const px = gridX + pi * colW;
    _line(slide, pres, `DIAG_gantt_vgrid_${pi}`, px, tableY, px, bodyY + bodyH, C.accent4, 0.5);
    slide.addText(String(pl), {
      objectName: `DIAG_gantt_period_${pi + 1}`,
      x: _r(px + 0.02),
      y: _r(tableY + 0.03),
      w: _r(colW - 0.04),
      h: _r(hdrH - 0.06),
      fontFace: FONT_MINOR,
      fontSize: 12,
      bold: true,
      color: C.accent3,
      align: "center",
      valign: "middle",
      margin: 0,
    });
  });
  _line(slide, pres, "DIAG_gantt_vgrid_end", x + w, tableY, x + w, bodyY + bodyH, C.accent4, 0.5);

  // Task rows + duration bars / milestone diamonds
  parsedTasks.forEach(({ t, ri, st, sVal, eVal, isMilestone }) => {
    const ry = bodyY + ri * rowH;
    const midY = ry + rowH / 2;
    if (ri > 0) {
      _line(slide, pres, `DIAG_gantt_rsep_${ri}`, x, ry, x + w, ry, C.accent4, 0.5);
    }

    const barCol = STATUS_COLOR[st];

    const lblRuns = [];
    if (t.phase) {
      lblRuns.push({
        text: `[${t.phase}] `,
        options: { fontFace: FONT_MINOR, fontSize: 12, bold: true, color: C.accent3 },
      });
    }
    lblRuns.push({
      text: t.name || `任务 ${ri + 1}`,
      options: { fontFace: FONT_MINOR, fontSize: 12, bold: true, color: C.text1 },
    });
    slide.addText(lblRuns, {
      objectName: `DIAG_gantt_lbl_${ri + 1}`,
      x: _r(x + 0.14),
      y: _r(ry + 0.03),
      w: _r(labelW - 0.24),
      h: _r(rowH - 0.06),
      valign: "middle",
      margin: 0,
    });

    if (isMilestone) {
      const mx = gridX + sVal * colW;
      const dSz = Math.min(0.24, rowH * 0.56);
      slide.addShape(S.diamond || S.rect, {
        objectName: `DIAG_gantt_ms_${ri + 1}`,
        x: _r(mx - dSz / 2),
        y: _r(midY - dSz / 2),
        w: _r(dSz),
        h: _r(dSz),
        fill: { color: barCol },
        line: { type: "none" },
      });
      if (t.owner) {
        const rightSpace = x + w - (mx + dSz / 2 + 0.08);
        const placeLeft = rightSpace < 1.2;
        slide.addText(String(t.owner), {
          objectName: `DIAG_gantt_ms_txt_${ri + 1}`,
          x: _r(placeLeft ? mx - dSz / 2 - 1.38 : mx + dSz / 2 + 0.08),
          y: _r(ry + 0.04),
          w: 1.30,
          h: _r(rowH - 0.08),
          fontFace: FONT_MINOR,
          fontSize: 12,
          bold: true,
          color: C.text1,
          align: placeLeft ? "right" : "left",
          valign: "middle",
          margin: 0,
        });
      }
    } else {
      const bx = gridX + sVal * colW + 0.04;
      const bw = Math.max(0.28, (eVal - sVal) * colW - 0.08);
      const bh = Math.min(0.28, Math.max(0.18, rowH * 0.56));
      slide.addShape(S.rect, {
        objectName: `DIAG_gantt_bar_${ri + 1}`,
        x: _r(bx),
        y: _r(midY - bh / 2),
        w: _r(bw),
        h: _r(bh),
        fill: { color: barCol },
        line: { type: "none" },
      });
      if (t.owner) {
        const rightSpace = x + w - (bx + bw + 0.08);
        if (bw >= 1.35) {
          slide.addText(String(t.owner), {
            objectName: `DIAG_gantt_bar_txt_${ri + 1}`,
            x: _r(bx + 0.08),
            y: _r(midY - bh / 2),
            w: _r(bw - 0.16),
            h: _r(bh),
            fontFace: FONT_MINOR,
            fontSize: 12,
            bold: true,
            color: C.background1,
            align: "center",
            valign: "middle",
            margin: 0,
          });
        } else if (rightSpace >= 1.1) {
          slide.addText(String(t.owner), {
            objectName: `DIAG_gantt_bar_txt_${ri + 1}`,
            x: _r(bx + bw + 0.08),
            y: _r(ry + 0.03),
            w: _r(Math.min(1.5, rightSpace)),
            h: _r(rowH - 0.06),
            fontFace: FONT_MINOR,
            fontSize: 12,
            color: C.accent3,
            align: "left",
            valign: "middle",
            margin: 0,
          });
        }
      }
    }
  });
  _line(slide, pres, "DIAG_gantt_btm", x, bodyY + bodyH, x + w, bodyY + bodyH, C.text1, 0.75);

  // Optional Today dashed reference marker (dedicated bottom strip -> zero collision at any todayAt)
  if (hasToday) {
    const tPos = Math.max(0, Math.min(pList.length, Number(todayAt)));
    const tx = gridX + tPos * colW;
    _line(slide, pres, "DIAG_gantt_today_line", tx, tableY + hdrH, tx, bodyY + bodyH, C.accent2, 1.0, {
      dashType: "dash",
    });
    const lblText = String(todayLabel || "当前");
    const lblW = Math.max(1.25, Math.min(2.2, lblText.length * 0.18 + 0.30));
    const lblX = Math.max(gridX, Math.min(x + w - lblW, tx - lblW / 2));
    slide.addText(lblText, {
      objectName: "DIAG_gantt_today_lbl",
      x: _r(lblX),
      y: _r(bodyY + bodyH + 0.04),
      w: _r(lblW),
      h: 0.24,
      fontFace: FONT_MINOR,
      fontSize: 12,
      bold: true,
      color: C.text1,
      align: "center",
      valign: "middle",
      margin: 0,
    });
  }
}

/**
 * 11. NINE_BOX ATOM — HRBP 3x3 Talent Calibration Nine-Box Grid
 *     (X-axis Performance Low->High x Y-axis Potential Low->High, 9 tiered editable cards)
 *
 * @param {object} slide
 * @param {object} pres
 * @param {object} opts
 * @param {string} [opts.xAxis="绩效表现"]
 * @param {string} [opts.yAxis="发展潜力"]
 * @param {string[]} [opts.xTicks=["待提升","达标","卓越"]]
 * @param {string[]} [opts.yTicks=["高潜","中潜","稳定"]] - top -> bottom
 * @param {Array<{title:string, metric?:string, desc?:string, tier?:string}>} opts.boxes - 9 cells (row-major top-left -> bottom-right)
 */
function drawNineBoxGrid(slide, pres, opts = {}) {
  const C = pres.SchemeColor;
  const S = pres.ShapeType;
  const {
    xAxis = "绩效表现",
    yAxis = "发展潜力",
    xTicks = ["待提升", "达标", "卓越"],
    yTicks = ["高潜", "中潜", "稳定"],
    boxes = [],
    x = 0.667,
    y = 2.16,
    w = 12.0,
    h = 3.54,
  } = opts;

  const list = boxes.slice(0, 9);
  if (list.length < 9) return;

  const yAxisW = 0.92;
  const xAxisH = 0.58;
  const gridX = x + yAxisW;
  const gridY = y;
  const gridW = w - yAxisW;
  const gridH = h - xAxisH;

  const gap = 0.08;
  const cellW = (gridW - gap * 2) / 3;
  const cellH = (gridH - gap * 2) / 3;

  // Axes
  const axX = gridX - 0.12;
  const axY = gridY + gridH + 0.06;
  _line(slide, pres, "DIAG_ninebox_yaxis", axX, axY, axX, gridY, C.text1, 0.75, { endArrowType: "triangle" });
  _line(slide, pres, "DIAG_ninebox_xaxis", axX, axY, gridX + gridW, axY, C.text1, 0.75, { endArrowType: "triangle" });

  // Y-axis row ticks (top -> bottom)
  for (let r = 0; r < 3; r++) {
    const cy = gridY + r * (cellH + gap);
    slide.addText(String(yTicks[r] || ""), {
      objectName: `DIAG_ninebox_ytick_${r + 1}`,
      x: _r(x),
      y: _r(cy + cellH / 2 - 0.15),
      w: _r(yAxisW - 0.22),
      h: 0.30,
      fontFace: FONT_MINOR,
      fontSize: 12,
      bold: true,
      color: C.accent3,
      align: "right",
      valign: "middle",
      margin: 0,
    });
  }

  // X-axis col ticks + dedicated non-overlapping axis caption row
  for (let c = 0; c < 3; c++) {
    const cx = gridX + c * (cellW + gap);
    slide.addText(String(xTicks[c] || ""), {
      objectName: `DIAG_ninebox_xtick_${c + 1}`,
      x: _r(cx),
      y: _r(axY + 0.04),
      w: _r(cellW),
      h: 0.22,
      fontFace: FONT_MINOR,
      fontSize: 12,
      bold: true,
      color: C.accent3,
      align: "center",
      valign: "middle",
      margin: 0,
    });
  }
  slide.addText(`纵轴：${yAxis} ↑   |   横轴：${xAxis} →`, {
    objectName: "DIAG_ninebox_axis_note",
    x: _r(gridX),
    y: _r(axY + 0.28),
    w: _r(gridW),
    h: 0.22,
    fontFace: FONT_MINOR,
    fontSize: 12,
    color: C.accent3,
    align: "center",
    valign: "middle",
    margin: 0,
  });

  // Default tier map by (row, col): top-right=star, top-mid/mid-right=high, bottom-left=risk, else core
  const defaultTier = (r, c) => {
    if (r === 0 && c === 2) return "star";
    if ((r === 0 && c === 1) || (r === 1 && c === 2)) return "high";
    if (r === 2 && c === 0) return "risk";
    return "core";
  };

  for (let idx = 0; idx < 9; idx++) {
    const r = Math.floor(idx / 3);
    const c = idx % 3;
    const item = list[idx] || {};
    const tier = item.tier || defaultTier(r, c);
    const cx = gridX + c * (cellW + gap);
    const cy = gridY + r * (cellH + gap);

    const isStar = tier === "star";
    const isHigh = tier === "high";
    const isRisk = tier === "risk";
    const fillCol = isStar || isHigh ? C.background2 : C.background1;
    const barCol = isStar ? C.accent2 : isHigh ? C.accent5 : isRisk ? C.accent6 : C.accent1;
    const borderCol = isStar ? C.accent2 : isHigh ? C.accent5 : isRisk ? C.accent6 : C.accent4;

    slide.addShape(S.rect, {
      objectName: `DIAG_ninebox_bg_${idx + 1}`,
      x: _r(cx),
      y: _r(cy),
      w: _r(cellW),
      h: _r(cellH),
      fill: { color: fillCol },
      line: { color: borderCol, width: isStar ? 1.0 : 0.75 },
    });
    slide.addShape(S.rect, {
      objectName: `DIAG_ninebox_bar_${idx + 1}`,
      x: _r(cx),
      y: _r(cy),
      w: 0.07,
      h: _r(cellH),
      fill: { color: barCol },
      line: { type: "none" },
    });

    const hasMetric = Boolean(item.metric);
    slide.addText(item.title || "", {
      objectName: `DIAG_ninebox_title_${idx + 1}`,
      x: _r(cx + 0.16),
      y: _r(cy + 0.08),
      w: _r(hasMetric ? cellW - 1.50 : cellW - 0.24),
      h: 0.28,
      fontFace: FONT_MINOR,
      fontSize: 13,
      bold: true,
      color: C.text1,
      valign: "middle",
      margin: 0,
    });
    if (hasMetric) {
      slide.addText(String(item.metric), {
        objectName: `DIAG_ninebox_metric_${idx + 1}`,
        x: _r(cx + cellW - 1.32),
        y: _r(cy + 0.08),
        w: 1.20,
        h: 0.28,
        fontFace: FONT_MINOR,
        fontSize: 12,
        bold: true,
        color: isStar ? C.text1 : barCol,
        align: "right",
        valign: "middle",
        margin: 0,
      });
    }
    slide.addText(item.desc || "", {
      objectName: `DIAG_ninebox_desc_${idx + 1}`,
      x: _r(cx + 0.16),
      y: _r(cy + 0.38),
      w: _r(cellW - 0.26),
      h: _r(Math.max(0.32, cellH - 0.44)),
      fontFace: FONT_MINOR,
      fontSize: 12,
      color: C.accent3,
      lineSpacingMultiple: 1.2,
      valign: "top",
      margin: 0,
    });
  }
}

/**
 * 12. FUNNEL ATOM — 3–5 Layer Conversion / Filtration Funnel with Aligned Side Annotations
 *
 * @param {object} slide
 * @param {object} pres
 * @param {object} opts
 * @param {Array<{title:string, metric?:string, conversion?:string, desc?:string, ratio?:number, highlight?:boolean}>} opts.stages - Top (broadest) -> bottom (conversion), 3..5 items
 */
function drawFunnelStages(slide, pres, opts = {}) {
  const C = pres.SchemeColor;
  const S = pres.ShapeType;
  const {
    stages = [],
    x = 0.667,
    y = 2.22,
    w = 12.0,
    h = 3.44,
  } = opts;

  const list = Array.isArray(stages) ? stages.filter((s) => s && typeof s === "object").slice(0, 5) : [];
  const n = list.length;
  if (n < 2 || ![x, y, w, h].every((v) => Number.isFinite(Number(v))) || w < 6.4 || h < 1.2) return;

  const funnelAreaW = Math.min(5.10, Math.max(2.4, w * 0.425));
  const leaderGap = 0.42;
  const infoX = x + funnelAreaW + leaderGap;
  const infoW = Math.max(2.4, w - funnelAreaW - leaderGap);
  const centerX = x + funnelAreaW / 2;

  const vGap = 0.10;
  const layerH = Math.max(0.42, (h - vGap * (n - 1)) / n);

  // Editorial single-focal rule: at most 1 focal layer uses accent2 (explicit highlight, else bottom conversion layer).
  // Non-focal layers use a clean neutral tonal ramp (never C.text2, which collides with accent2 in S01 Klein Blue).
  let focalIdx = list.findIndex((st) => Boolean(st.highlight));
  if (focalIdx < 0) focalIdx = n - 1;

  const nonFocalRamp = [
    { fill: C.accent1, txt: C.background1, bar: C.accent1 },
    { fill: C.accent3, txt: C.background1, bar: C.accent3 },
    { fill: C.accent4, txt: C.text1, bar: C.accent4 },
    { fill: C.background2, txt: C.text1, bar: C.accent4 },
  ];
  let nfCursor = 0;

  list.forEach((stage, i) => {
    const sy = y + i * (layerH + vGap);
    const defaultFrac = 1.0 - (0.64 * i) / Math.max(1, n - 1);
    const rawFrac = stage.ratio !== undefined && Number.isFinite(Number(stage.ratio)) ? Number(stage.ratio) : defaultFrac;
    const frac = Math.max(0.32, Math.min(1.0, rawFrac));
    const sw = Math.max(1.68, funnelAreaW * frac);
    const sx = centerX - sw / 2;

    const isFocal = i === focalIdx;
    let fillCol, txtCol, barCol;
    if (isFocal) {
      fillCol = C.accent2;
      txtCol = C.background1;
      barCol = C.accent2;
    } else {
      const tone = nonFocalRamp[Math.min(nfCursor, nonFocalRamp.length - 1)];
      nfCursor += 1;
      fillCol = tone.fill;
      txtCol = tone.txt;
      barCol = tone.bar;
    }

    slide.addShape(S.trapezoid || S.rect, {
      objectName: `DIAG_funnel_layer_bg_${i + 1}`,
      x: _r(sx),
      y: _r(sy),
      w: _r(sw),
      h: _r(layerH),
      flipV: true,
      fill: { color: fillCol },
      line: fillCol === C.background2 ? { color: C.accent4, width: 0.75 } : { type: "none" },
    });

    const insideTxt = stage.metric ? `${stage.title || ""}  ${stage.metric}` : (stage.title || "");
    slide.addText(insideTxt, {
      objectName: `DIAG_funnel_layer_txt_${i + 1}`,
      x: _r(sx + 0.12),
      y: _r(sy + 0.04),
      w: _r(Math.max(1.2, sw - 0.24)),
      h: _r(layerH - 0.08),
      fontFace: FONT_MINOR,
      fontSize: 12,
      bold: true,
      color: txtCol,
      align: "center",
      valign: "middle",
      margin: 0,
    });

    const midY = sy + layerH / 2;
    const edgeRightX = sx + sw - 0.08;
    _line(slide, pres, `DIAG_funnel_leader_${i + 1}`, edgeRightX, midY, infoX - 0.04, midY, isFocal ? C.accent2 : C.accent4, 0.75);

    slide.addShape(S.rect, {
      objectName: `DIAG_funnel_card_bg_${i + 1}`,
      x: _r(infoX),
      y: _r(sy),
      w: _r(infoW),
      h: _r(layerH),
      fill: { color: isFocal ? C.background2 : C.background1 },
      line: { color: isFocal ? C.accent2 : C.accent4, width: 0.75 },
    });
    slide.addShape(S.rect, {
      objectName: `DIAG_funnel_card_bar_${i + 1}`,
      x: _r(infoX),
      y: _r(sy),
      w: 0.08,
      h: _r(layerH),
      fill: { color: barCol },
      line: { type: "none" },
    });

    const badge = stage.conversion || stage.metric || "";
    const hasBadge = Boolean(badge);
    slide.addText(stage.title || "", {
      objectName: `DIAG_funnel_card_title_${i + 1}`,
      x: _r(infoX + 0.20),
      y: _r(sy + 0.06),
      w: _r(hasBadge ? infoW - 2.05 : infoW - 0.32),
      h: 0.26,
      fontFace: FONT_MINOR,
      fontSize: 13,
      bold: true,
      color: C.text1,
      valign: "middle",
      margin: 0,
    });
    if (hasBadge) {
      slide.addText(String(badge), {
        objectName: `DIAG_funnel_card_metric_${i + 1}`,
        x: _r(infoX + infoW - 1.78),
        y: _r(sy + 0.06),
        w: 1.62,
        h: 0.26,
        fontFace: FONT_MINOR,
        fontSize: 12,
        bold: true,
        color: isFocal ? C.text1 : C.accent1,
        align: "right",
        valign: "middle",
        margin: 0,
      });
    }
    if (stage.desc) {
      slide.addText(stage.desc, {
        objectName: `DIAG_funnel_card_desc_${i + 1}`,
        x: _r(infoX + 0.20),
        y: _r(sy + 0.34),
        w: _r(infoW - 0.32),
        h: _r(Math.max(0.24, layerH - 0.38)),
        fontFace: FONT_MINOR,
        fontSize: 12,
        color: C.accent3,
        valign: "middle",
        margin: 0,
      });
    }
  });
}

/**
 * 13. CYCLE ATOM — 3–6 Station Reinforcing Flywheel / Operating Loop with Shared Center Hub
 *
 * @param {object} slide
 * @param {object} pres
 * @param {object} opts
 * @param {{title:string, subtitle?:string}} [opts.hub]
 * @param {Array<{title:string, desc?:string, metric?:string, highlight?:boolean}>} opts.stations - 3..6 clockwise nodes starting from top
 */
function drawCycleFlywheel(slide, pres, opts = {}) {
  const C = pres.SchemeColor;
  const S = pres.ShapeType;
  const {
    hub = { title: "增长飞轮", subtitle: "持续沉淀复用" },
    stations = [],
    x = 0.667,
    y = 2.20,
    w = 12.0,
    h = 3.48,
  } = opts;

  const list = Array.isArray(stations) ? stations.filter((s) => s && typeof s === "object").slice(0, 6) : [];
  const n = list.length;
  if (n < 3 || ![x, y, w, h].every((v) => Number.isFinite(Number(v))) || w < 7.2 || h < 2.2) return;

  const wheelW = Math.min(7.00, Math.max(4.4, w * 0.58));
  const panelGap = 0.36;
  const panelX = x + wheelW + panelGap;
  const panelW = Math.max(2.2, w - wheelW - panelGap);

  const cx = x + wheelW / 2;
  const cy = y + h / 2;
  const stationW = n >= 5 ? 1.86 : 2.04;
  const stationH = n >= 5 ? 0.64 : 0.70;
  const rx = Math.max(0.8, wheelW / 2 - stationW / 2 - 0.14);
  const ry = Math.max(0.6, h / 2 - stationH / 2 - 0.08);

  const hubW = 2.08;
  const hubH = 0.88;

  // Helper: point on rectangle boundary along direction (dx, dy) from center
  const rectBoundary = (rcx, rcy, rw, rh, dx, dy) => {
    const hw = rw / 2;
    const hh = rh / 2;
    const tx = Math.abs(dx) > 1e-6 ? hw / Math.abs(dx) : Infinity;
    const ty = Math.abs(dy) > 1e-6 ? hh / Math.abs(dy) : Infinity;
    const t = Math.min(tx, ty);
    return { x: rcx + dx * t, y: rcy + dy * t };
  };

  const nodes = list.map((st, idx) => {
    const theta = -Math.PI / 2 + (idx * 2 * Math.PI) / n;
    const ncx = cx + rx * Math.cos(theta);
    const ncy = cy + ry * Math.sin(theta);
    return {
      st,
      idx,
      cx: ncx,
      cy: ncy,
      x: ncx - stationW / 2,
      y: ncy - stationH / 2,
      focal: Boolean(st.highlight),
    };
  });
  if (!nodes.some((nd) => nd.focal)) {
    nodes[0].focal = true;
  }

  // Draw clockwise ring connectors and dashed radial write-back spokes first (sit behind boxes)
  nodes.forEach((nd, idx) => {
    const next = nodes[(idx + 1) % n];
    const vx = next.cx - nd.cx;
    const vy = next.cy - nd.cy;
    const vlen = Math.hypot(vx, vy) || 1;
    const ux = vx / vlen;
    const uy = vy / vlen;
    const p1 = rectBoundary(nd.cx, nd.cy, stationW + 0.08, stationH + 0.08, ux, uy);
    const p2 = rectBoundary(next.cx, next.cy, stationW + 0.12, stationH + 0.12, -ux, -uy);
    _line(slide, pres, `DIAG_cycle_arc_${idx + 1}`, p1.x, p1.y, p2.x, p2.y, C.accent1, 1.0, {
      endArrowType: "triangle",
    });

    // Dashed radial spoke toward shared center hub
    const sx = cx - nd.cx;
    const sy = cy - nd.cy;
    const slen = Math.hypot(sx, sy) || 1;
    const sux = sx / slen;
    const suy = sy / slen;
    const sp1 = rectBoundary(nd.cx, nd.cy, stationW + 0.06, stationH + 0.06, sux, suy);
    const sp2 = rectBoundary(cx, cy, hubW + 0.14, hubH + 0.14, -sux, -suy);
    _line(slide, pres, `DIAG_cycle_spoke_${idx + 1}`, sp1.x, sp1.y, sp2.x, sp2.y, C.accent4, 0.75, {
      dashType: "dash",
      endArrowType: "triangle",
    });
  });

  // Central Hub
  slide.addShape(S.rect, {
    objectName: "DIAG_cycle_hub_bg",
    x: _r(cx - hubW / 2),
    y: _r(cy - hubH / 2),
    w: _r(hubW),
    h: _r(hubH),
    fill: { color: C.accent1 },
    line: { type: "none" },
  });
  slide.addText(
    hub.subtitle
      ? [
          { text: hub.title || "核心枢纽", options: { fontFace: FONT_MINOR, fontSize: 13, bold: true, color: C.background1, breakLine: true } },
          { text: hub.subtitle, options: { fontFace: FONT_MINOR, fontSize: 12, color: C.background2 } },
        ]
      : hub.title || "核心枢纽",
    {
      objectName: "DIAG_cycle_hub_txt",
      x: _r(cx - hubW / 2 + 0.10),
      y: _r(cy - hubH / 2 + 0.06),
      w: _r(hubW - 0.20),
      h: _r(hubH - 0.12),
      fontFace: FONT_MINOR,
      fontSize: 13,
      bold: true,
      color: C.background1,
      align: "center",
      valign: "middle",
      margin: 0,
    }
  );

  // Station Cards
  nodes.forEach((nd, idx) => {
    const isFocal = nd.focal;
    slide.addShape(S.rect, {
      objectName: `DIAG_cycle_node_bg_${idx + 1}`,
      x: _r(nd.x),
      y: _r(nd.y),
      w: _r(stationW),
      h: _r(stationH),
      fill: { color: isFocal ? C.background2 : C.background1 },
      line: { color: isFocal ? C.accent2 : C.accent4, width: isFocal ? 1.25 : 0.75 },
    });
    slide.addShape(S.rect, {
      objectName: `DIAG_cycle_node_bar_${idx + 1}`,
      x: _r(nd.x),
      y: _r(nd.y),
      w: _r(stationW),
      h: 0.06,
      fill: { color: isFocal ? C.accent2 : C.accent1 },
      line: { type: "none" },
    });

    const nodeText = nd.st.metric ? `${nd.st.title || ""}\n${nd.st.metric}` : nd.st.title || "";
    slide.addText(nodeText, {
      objectName: `DIAG_cycle_node_txt_${idx + 1}`,
      x: _r(nd.x + 0.08),
      y: _r(nd.y + 0.08),
      w: _r(stationW - 0.16),
      h: _r(stationH - 0.12),
      fontFace: FONT_MINOR,
      fontSize: 12,
      bold: true,
      color: C.text1,
      align: "center",
      valign: "middle",
      margin: 0,
    });
  });

  // Right-hand structured takeaway panel
  const rowGap = 0.10;
  const rowH = (h - rowGap * (n - 1)) / n;
  nodes.forEach((nd, idx) => {
    const ryPos = y + idx * (rowH + rowGap);
    const isFocal = nd.focal;
    slide.addShape(S.rect, {
      objectName: `DIAG_cycle_panel_bg_${idx + 1}`,
      x: _r(panelX),
      y: _r(ryPos),
      w: _r(panelW),
      h: _r(rowH),
      fill: { color: isFocal ? C.background2 : C.background1 },
      line: { color: isFocal ? C.accent2 : C.accent4, width: 0.75 },
    });
    slide.addShape(S.rect, {
      objectName: `DIAG_cycle_panel_bar_${idx + 1}`,
      x: _r(panelX),
      y: _r(ryPos),
      w: 0.07,
      h: _r(rowH),
      fill: { color: isFocal ? C.accent2 : C.accent1 },
      line: { type: "none" },
    });
    const line1 = nd.st.metric ? `${nd.st.title || ""}  ·  ${nd.st.metric}` : (nd.st.title || "");
    slide.addText(
      nd.st.desc
        ? [
            { text: line1, options: { fontFace: FONT_MINOR, fontSize: 12, bold: true, color: C.text1, breakLine: true } },
            { text: nd.st.desc, options: { fontFace: FONT_MINOR, fontSize: 12, color: C.accent3 } },
          ]
        : line1,
      {
        objectName: `DIAG_cycle_panel_txt_${idx + 1}`,
        x: _r(panelX + 0.16),
        y: _r(ryPos + 0.04),
        w: _r(panelW - 0.24),
        h: _r(rowH - 0.08),
        fontFace: FONT_MINOR,
        fontSize: 12,
        bold: true,
        color: C.text1,
        valign: "middle",
        margin: 0,
      }
    );
  });
}

/**
 * 14. SWIMLANE ATOM — Cross-Functional Process Swimlane with Role Lanes & Handoffs
 *
 * @param {object} slide
 * @param {object} pres
 * @param {object} opts
 * @param {string[]} [opts.stages] - Stage column headers (3..5), e.g. ["需求收集","评审排期","研发联调","灰度发布"]
 * @param {Array<{role:string, steps:Array<{col:number, title:string, desc?:string, highlight?:boolean}>}>} opts.lanes - 2..4 lanes
 */
function drawSwimlaneProcess(slide, pres, opts = {}) {
  const C = pres.SchemeColor;
  const S = pres.ShapeType;
  const {
    stages = ["阶段一", "阶段二", "阶段三", "阶段四"],
    lanes = [],
    x = 0.667,
    y = 2.18,
    w = 12.0,
    h = 3.52,
  } = opts;

  const lList = Array.isArray(lanes) ? lanes.filter((l) => l && typeof l === "object").slice(0, 4) : [];
  const sList = Array.isArray(stages) ? stages.slice(0, 5) : [];
  if (lList.length < 2 || sList.length < 2 || ![x, y, w, h].every((v) => Number.isFinite(Number(v))) || w < 5.0 || h < 1.8) return;

  const roleColW = Math.min(1.75, Math.max(1.1, w * 0.18));
  const hdrH = 0.34;
  const stageAreaX = x + roleColW;
  const stageAreaW = Math.max(2.5, w - roleColW);
  const colW = stageAreaW / sList.length;
  const bodyY = y + hdrH;
  const bodyH = Math.max(1.2, h - hdrH);
  const laneH = bodyH / lList.length;

  // Stage column headers
  slide.addText("责任角色", {
    objectName: "DIAG_swim_hdr_role",
    x: _r(x),
    y: _r(y),
    w: _r(roleColW - 0.08),
    h: _r(hdrH),
    fontFace: FONT_MINOR,
    fontSize: 12,
    bold: true,
    color: C.accent3,
    align: "left",
    valign: "middle",
    margin: 0,
  });

  sList.forEach((stName, ci) => {
    const cx = stageAreaX + ci * colW;
    slide.addShape(S.rect, {
      objectName: `DIAG_swim_hdr_bg_${ci + 1}`,
      x: _r(cx + 0.04),
      y: _r(y),
      w: _r(colW - 0.08),
      h: _r(hdrH),
      fill: { color: C.background2 },
      line: { color: C.accent4, width: 0.5 },
    });
    slide.addText(String(stName), {
      objectName: `DIAG_swim_hdr_txt_${ci + 1}`,
      x: _r(cx + 0.08),
      y: _r(y),
      w: _r(colW - 0.16),
      h: _r(hdrH),
      fontFace: FONT_MINOR,
      fontSize: 12,
      bold: true,
      color: C.text1,
      align: "center",
      valign: "middle",
      margin: 0,
    });
  });

  // Collect placed steps in global column sequence for clean handoff arrows
  const placed = [];

  lList.forEach((lane, li) => {
    const ly = bodyY + li * laneH;
    // Top lane divider
    _line(slide, pres, `DIAG_swim_div_${li + 1}`, x, ly, x + w, ly, C.accent4, 0.5);

    // Role label container on left
    slide.addShape(S.rect, {
      objectName: `DIAG_swim_role_bg_${li + 1}`,
      x: _r(x),
      y: _r(ly + 0.06),
      w: _r(roleColW - 0.10),
      h: _r(laneH - 0.12),
      fill: { color: C.background2 },
      line: { color: C.accent4, width: 0.5 },
    });
    slide.addText(lane.role || `角色 ${li + 1}`, {
      objectName: `DIAG_swim_role_txt_${li + 1}`,
      x: _r(x + 0.08),
      y: _r(ly + 0.08),
      w: _r(roleColW - 0.26),
      h: _r(laneH - 0.16),
      fontFace: FONT_MINOR,
      fontSize: 12,
      bold: true,
      color: C.text1,
      align: "center",
      valign: "middle",
      margin: 0,
    });

    (Array.isArray(lane.steps) ? lane.steps : []).forEach((step, si) => {
      if (!step || typeof step !== "object") return;
      const rawCol = step.col !== undefined ? Number(step.col) : si;
      const safeCol = Number.isFinite(rawCol) ? Math.round(rawCol) : si;
      const colIdx = Math.max(0, Math.min(sList.length - 1, safeCol));
      const bx = stageAreaX + colIdx * colW + 0.12;
      const bw = Math.max(0.60, colW - 0.24);
      const bh = Math.max(0.32, Math.min(laneH - 0.18, 0.88));
      const by = ly + (laneH - bh) / 2;
      placed.push({
        li,
        colIdx,
        cx: bx + bw / 2,
        cy: by + bh / 2,
        left: bx,
        right: bx + bw,
        top: by,
        bottom: by + bh,
        highlight: Boolean(step.highlight),
        step,
      });
    });
  });

  // Bottom closing divider
  _line(slide, pres, `DIAG_swim_div_bottom`, x, bodyY + bodyH, x + w, bodyY + bodyH, C.accent4, 0.5);

  // Sort placed steps by stage column then lane index, draw handoff connectors first
  placed.sort((a, b) => a.colIdx - b.colIdx || a.li - b.li);
  for (let k = 0; k < placed.length - 1; k++) {
    const cur = placed[k];
    const nxt = placed[k + 1];
    const isCrossLane = cur.li !== nxt.li;
    if (cur.colIdx === nxt.colIdx) {
      // Vertical handoff in same stage column
      const y1 = cur.cy < nxt.cy ? cur.bottom : cur.top;
      const y2 = cur.cy < nxt.cy ? nxt.top : nxt.bottom;
      _line(slide, pres, `DIAG_swim_arrow_${k + 1}`, cur.cx, y1, nxt.cx, y2, isCrossLane ? C.accent2 : C.accent3, 0.75, {
        endArrowType: "triangle",
      });
    } else {
      // L-shaped orthogonal connector from right edge of cur to left edge of nxt
      const midX = (cur.right + nxt.left) / 2;
      if (!isCrossLane) {
        _line(slide, pres, `DIAG_swim_arrow_${k + 1}`, cur.right, cur.cy, nxt.left, nxt.cy, C.accent3, 0.75, {
          endArrowType: "triangle",
        });
      } else {
        const elbowCol = cur.highlight || nxt.highlight ? C.accent2 : C.accent1;
        _line(slide, pres, `DIAG_swim_arrow_h1_${k + 1}`, cur.right, cur.cy, midX, cur.cy, elbowCol, 0.75);
        _line(slide, pres, `DIAG_swim_arrow_v_${k + 1}`, midX, cur.cy, midX, nxt.cy, elbowCol, 0.75);
        _line(slide, pres, `DIAG_swim_arrow_h2_${k + 1}`, midX, nxt.cy, nxt.left, nxt.cy, elbowCol, 0.75, {
          endArrowType: "triangle",
        });
      }
    }
  }

  // Draw step cards above connectors
  placed.forEach((p, idx) => {
    const isFocal = p.highlight;
    const bw = p.right - p.left;
    const bh = p.bottom - p.top;
    slide.addShape(S.rect, {
      objectName: `DIAG_swim_step_bg_${idx + 1}`,
      x: _r(p.left),
      y: _r(p.top),
      w: _r(bw),
      h: _r(bh),
      fill: { color: isFocal ? C.background2 : C.background1 },
      line: { color: isFocal ? C.accent2 : C.accent4, width: isFocal ? 1.25 : 0.75 },
    });
    slide.addShape(S.rect, {
      objectName: `DIAG_swim_step_bar_${idx + 1}`,
      x: _r(p.left),
      y: _r(p.top),
      w: _r(bw),
      h: 0.05,
      fill: { color: isFocal ? C.accent2 : C.accent1 },
      line: { type: "none" },
    });
    slide.addText(
      p.step.desc
        ? [
            { text: p.step.title || "", options: { fontFace: FONT_MINOR, fontSize: 12, bold: true, color: C.text1, breakLine: true } },
            { text: p.step.desc, options: { fontFace: FONT_MINOR, fontSize: 12, color: C.accent3 } },
          ]
        : p.step.title || "",
      {
        objectName: `DIAG_swim_step_txt_${idx + 1}`,
        x: _r(p.left + 0.08),
        y: _r(p.top + 0.07),
        w: _r(bw - 0.16),
        h: _r(bh - 0.10),
        fontFace: FONT_MINOR,
        fontSize: 12,
        bold: true,
        color: C.text1,
        align: "center",
        valign: "middle",
        margin: 0,
      }
    );
  });
}

module.exports = {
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
};
