/**
 * 100% Original Geometric Native DrawingML Vector Icon Registry for commercial-pptx-studio.
 *
 * Design principles:
 * - Zero third-party icon packs, zero trademarked logos, zero raster media (0 <p:pic>) -> 100% commercial-safe (MIT).
 * - Built exclusively from native PowerPoint DrawingML preset shapes & lines bound to SchemeColor tokens,
 *   so every icon scales infinitely and recolors automatically on one-click theme swap (V23).
 * - All shapes are named `ICON_<name>_<part>` for clean identification in Selection Pane & verify_deck.py.
 */

const ICON_NAMES = [
  "trend_up",
  "trend_down",
  "target",
  "users",
  "shield",
  "clock",
  "calendar",
  "chart_bar",
  "chart_pie",
  "layers",
  "rocket",
  "compass",
  "bulb",
  "check",
  "alert",
  "globe",
  "briefcase",
  "wallet",
  "gear",
  "flag",
  "award",
  "link",
  "funnel",
  "database",
  "sparkle",
  "document",
  "message",
  "lock",
  "star",
  "roadmap",
  "refresh",
  "arrow_right",
];

function _r(n) {
  return Number(n.toFixed(3));
}

/**
 * Draw a native geometric vector icon on a PptxGenJS slide.
 *
 * @param {object} slide - PptxGenJS slide instance
 * @param {object} pres - PptxGenJS presentation instance (for ShapeType & SchemeColor)
 * @param {string} name - Icon name from ICON_NAMES
 * @param {object} [opts]
 * @param {number} opts.x - Left coordinate in inches
 * @param {number} opts.y - Top coordinate in inches
 * @param {number} [opts.size=0.38] - Icon bounding box width/height in inches
 * @param {string} [opts.color] - SchemeColor for icon strokes/fills (defaults to pres.SchemeColor.accent1)
 * @param {string} [opts.accentColor] - Secondary accent SchemeColor (defaults to pres.SchemeColor.accent2)
 * @param {string|null} [opts.badgeBg=null] - Optional background badge SchemeColor (e.g. C.background2)
 * @param {"circle"|"square"} [opts.badgeShape="square"] - Badge container geometry when badgeBg is set
 * @param {number} [opts.strokePt=1.25] - Base stroke width in pt (0.75..1.5pt)
 */
function addIcon(slide, pres, name, opts = {}) {
  const C = pres.SchemeColor;
  const S = pres.ShapeType;
  const iconName = ICON_NAMES.includes(name) ? name : "target";
  const {
    x = 1.0,
    y = 1.0,
    size = 0.38,
    color = C.accent1,
    accentColor = C.accent2,
    badgeBg = null,
    surfaceBg = null,
    badgeShape = "square",
    strokePt = 1.25,
  } = opts;
  const cutoutBg = badgeBg || surfaceBg || C.background1;

  let ox = x;
  let oy = y;
  let sz = size;
  let partIdx = 0;

  const nm = (suffix) => `ICON_${iconName}_${++partIdx}_${suffix}`;

  if (badgeBg) {
    slide.addShape(badgeShape === "circle" ? S.ellipse : S.rect, {
      objectName: nm("badge"),
      x: _r(x),
      y: _r(y),
      w: _r(size),
      h: _r(size),
      fill: { color: badgeBg },
      line: { type: "none" },
    });
    const pad = size * 0.22;
    ox = x + pad;
    oy = y + pad;
    sz = size - pad * 2;
  }

  const p = (u) => _r(ox + sz * u);
  const q = (v) => _r(oy + sz * v);
  const d = (k) => _r(sz * k);

  const rect = (u, v, wu, hv, fillCol, lineCol = null, lw = strokePt) => {
    const cfg = {
      objectName: nm("r"),
      x: p(u),
      y: q(v),
      w: d(wu),
      h: d(hv),
      fill: fillCol ? { color: fillCol } : { type: "none" },
      line: lineCol ? { color: lineCol, width: lw } : { type: "none" },
    };
    slide.addShape(S.rect, cfg);
  };

  const oval = (u, v, wu, hv, fillCol, lineCol = null, lw = strokePt) => {
    slide.addShape(S.ellipse, {
      objectName: nm("o"),
      x: p(u),
      y: q(v),
      w: d(wu),
      h: d(hv),
      fill: fillCol ? { color: fillCol } : { type: "none" },
      line: lineCol ? { color: lineCol, width: lw } : { type: "none" },
    });
  };

  const shape = (shapeType, u, v, wu, hv, fillCol, lineCol = null, extra = {}) => {
    slide.addShape(shapeType, {
      objectName: nm("s"),
      x: p(u),
      y: q(v),
      w: d(wu),
      h: d(hv),
      fill: fillCol ? { color: fillCol } : { type: "none" },
      line: lineCol ? { color: lineCol, width: strokePt } : { type: "none" },
      ...extra,
    });
  };

  const seg = (u1, v1, u2, v2, lineCol = color, lw = strokePt, extra = {}) => {
    const x1 = p(u1);
    const y1 = q(v1);
    const x2 = p(u2);
    const y2 = q(v2);
    const minX = Math.min(x1, x2);
    const minY = Math.min(y1, y2);
    const w = Math.abs(x2 - x1);
    const h = Math.abs(y2 - y1);
    const flipV = (x2 >= x1 && y2 < y1) || (x2 < x1 && y2 >= y1);
    slide.addShape(S.line, {
      objectName: nm("l"),
      x: _r(minX),
      y: _r(minY),
      w: _r(w),
      h: _r(h),
      flipV,
      line: { color: lineCol, width: lw, ...extra },
    });
  };

  switch (iconName) {
    case "trend_up":
      seg(0.08, 0.86, 0.92, 0.86, color, 1.0);
      seg(0.12, 0.72, 0.42, 0.44, accentColor, strokePt);
      seg(0.42, 0.44, 0.60, 0.56, accentColor, strokePt);
      seg(0.60, 0.56, 0.88, 0.20, accentColor, strokePt, { endArrowType: "triangle" });
      break;

    case "trend_down":
      seg(0.08, 0.86, 0.92, 0.86, color, 1.0);
      seg(0.12, 0.22, 0.42, 0.48, accentColor, strokePt);
      seg(0.42, 0.48, 0.60, 0.36, accentColor, strokePt);
      seg(0.60, 0.36, 0.88, 0.74, accentColor, strokePt, { endArrowType: "triangle" });
      break;

    case "target":
      oval(0.08, 0.08, 0.84, 0.84, null, color, strokePt);
      oval(0.26, 0.26, 0.48, 0.48, null, color, 1.0);
      oval(0.41, 0.41, 0.18, 0.18, accentColor, null);
      break;

    case "users":
      oval(0.32, 0.14, 0.36, 0.36, null, color, strokePt);
      shape(S.chord || S.rect, 0.16, 0.58, 0.68, 0.28, color, null);
      oval(0.70, 0.26, 0.22, 0.22, accentColor, null);
      break;

    case "shield":
      shape(S.homePlate || S.pentagon, 0.14, 0.10, 0.72, 0.80, null, color, { rotate: 90 });
      oval(0.42, 0.40, 0.16, 0.16, accentColor, null);
      break;

    case "clock":
      oval(0.08, 0.08, 0.84, 0.84, null, color, strokePt);
      seg(0.50, 0.50, 0.50, 0.24, color, strokePt);
      seg(0.50, 0.50, 0.72, 0.58, accentColor, strokePt);
      break;

    case "calendar":
      rect(0.10, 0.20, 0.80, 0.70, null, color, strokePt);
      rect(0.10, 0.20, 0.80, 0.20, color, null);
      seg(0.30, 0.10, 0.30, 0.26, color, strokePt);
      seg(0.70, 0.10, 0.70, 0.26, color, strokePt);
      rect(0.24, 0.54, 0.16, 0.16, accentColor, null);
      rect(0.50, 0.54, 0.26, 0.16, color, null);
      break;

    case "chart_bar":
      seg(0.08, 0.88, 0.92, 0.88, color, 1.0);
      rect(0.14, 0.52, 0.18, 0.36, color, null);
      rect(0.41, 0.32, 0.18, 0.56, color, null);
      rect(0.68, 0.14, 0.18, 0.74, accentColor, null);
      break;

    case "chart_pie":
      shape(S.donut, 0.08, 0.08, 0.84, 0.84, color, null);
      shape(S.pie || S.triangle, 0.50, 0.08, 0.42, 0.42, accentColor, null);
      break;

    case "layers":
      shape(S.diamond, 0.10, 0.10, 0.80, 0.36, accentColor, null);
      seg(0.12, 0.56, 0.50, 0.74, color, strokePt);
      seg(0.50, 0.74, 0.88, 0.56, color, strokePt);
      seg(0.12, 0.74, 0.50, 0.92, color, strokePt);
      seg(0.50, 0.92, 0.88, 0.74, color, strokePt);
      break;

    case "rocket":
      shape(S.triangle, 0.26, 0.08, 0.48, 0.56, color, null);
      rect(0.34, 0.56, 0.32, 0.20, color, null);
      oval(0.43, 0.32, 0.14, 0.14, cutoutBg, null);
      shape(S.triangle, 0.38, 0.78, 0.24, 0.16, accentColor, null, { rotate: 180 });
      break;

    case "compass":
      oval(0.08, 0.08, 0.84, 0.84, null, color, strokePt);
      shape(S.diamond, 0.36, 0.20, 0.28, 0.60, accentColor, null, { rotate: 30 });
      oval(0.45, 0.45, 0.10, 0.10, C.background1, null);
      break;

    case "bulb":
      oval(0.22, 0.08, 0.56, 0.56, null, color, strokePt);
      rect(0.36, 0.64, 0.28, 0.14, color, null);
      seg(0.38, 0.86, 0.62, 0.86, accentColor, strokePt);
      oval(0.42, 0.28, 0.16, 0.16, accentColor, null);
      break;

    case "check":
      oval(0.08, 0.08, 0.84, 0.84, null, color, strokePt);
      seg(0.28, 0.52, 0.44, 0.68, accentColor, 1.5);
      seg(0.44, 0.68, 0.74, 0.34, accentColor, 1.5);
      break;

    case "alert":
      shape(S.triangle, 0.08, 0.10, 0.84, 0.80, null, accentColor);
      seg(0.50, 0.36, 0.50, 0.62, accentColor, 1.5);
      oval(0.46, 0.70, 0.08, 0.08, accentColor, null);
      break;

    case "globe":
      oval(0.08, 0.08, 0.84, 0.84, null, color, strokePt);
      oval(0.30, 0.08, 0.40, 0.84, null, color, 0.9);
      seg(0.10, 0.50, 0.90, 0.50, accentColor, 0.9);
      break;

    case "briefcase":
      rect(0.10, 0.28, 0.80, 0.58, null, color, strokePt);
      rect(0.34, 0.14, 0.32, 0.14, null, color, strokePt);
      seg(0.10, 0.50, 0.90, 0.50, color, 1.0);
      rect(0.43, 0.44, 0.14, 0.14, accentColor, null);
      break;

    case "wallet":
      rect(0.10, 0.22, 0.80, 0.60, null, color, strokePt);
      rect(0.60, 0.42, 0.30, 0.20, accentColor, null);
      oval(0.68, 0.48, 0.08, 0.08, C.background1, null);
      break;

    case "gear":
      shape(S.star8 || S.star5, 0.08, 0.08, 0.84, 0.84, color, null);
      oval(0.32, 0.32, 0.36, 0.36, cutoutBg, null);
      oval(0.43, 0.43, 0.14, 0.14, accentColor, null);
      break;

    case "flag":
      seg(0.20, 0.12, 0.20, 0.90, color, 1.5);
      rect(0.20, 0.14, 0.64, 0.40, accentColor, null);
      break;

    case "award":
      oval(0.20, 0.08, 0.60, 0.60, null, color, strokePt);
      oval(0.36, 0.24, 0.28, 0.28, accentColor, null);
      seg(0.34, 0.66, 0.24, 0.92, color, 1.5);
      seg(0.66, 0.66, 0.76, 0.92, color, 1.5);
      break;

    case "link":
      oval(0.08, 0.30, 0.44, 0.40, null, color, strokePt);
      oval(0.48, 0.30, 0.44, 0.40, null, accentColor, strokePt);
      seg(0.36, 0.50, 0.64, 0.50, color, 1.5);
      break;

    case "funnel":
      shape(S.trapezoid || S.triangle, 0.08, 0.12, 0.84, 0.34, color, null, { rotate: 180 });
      rect(0.38, 0.48, 0.24, 0.38, accentColor, null);
      break;

    case "database":
      shape(S.can, 0.16, 0.10, 0.68, 0.80, null, color);
      seg(0.16, 0.48, 0.84, 0.48, accentColor, 1.0);
      seg(0.16, 0.68, 0.84, 0.68, color, 0.9);
      break;

    case "sparkle":
      shape(S.star4 || S.diamond, 0.14, 0.14, 0.72, 0.72, accentColor, null);
      oval(0.76, 0.12, 0.14, 0.14, color, null);
      break;

    case "document":
      rect(0.18, 0.08, 0.64, 0.84, null, color, strokePt);
      seg(0.32, 0.32, 0.68, 0.32, accentColor, 1.25);
      seg(0.32, 0.50, 0.68, 0.50, color, 1.0);
      seg(0.32, 0.68, 0.56, 0.68, color, 1.0);
      break;

    case "message":
      rect(0.10, 0.14, 0.80, 0.56, null, color, strokePt);
      shape(S.triangle, 0.22, 0.68, 0.22, 0.20, color, null, { rotate: 180 });
      seg(0.26, 0.34, 0.74, 0.34, accentColor, 1.25);
      seg(0.26, 0.50, 0.60, 0.50, color, 1.0);
      break;

    case "lock":
      oval(0.26, 0.10, 0.48, 0.42, null, color, strokePt);
      rect(0.16, 0.42, 0.68, 0.48, color, null);
      oval(0.43, 0.58, 0.14, 0.14, accentColor, null);
      break;

    case "star":
      shape(S.star5, 0.08, 0.08, 0.84, 0.84, accentColor, null);
      break;

    case "roadmap":
      seg(0.12, 0.50, 0.88, 0.50, color, 1.25);
      oval(0.12, 0.38, 0.22, 0.24, color, null);
      oval(0.40, 0.38, 0.22, 0.24, accentColor, null);
      oval(0.68, 0.38, 0.22, 0.24, color, null);
      break;

    case "refresh":
      oval(0.12, 0.12, 0.76, 0.76, null, color, strokePt);
      shape(S.triangle, 0.70, 0.10, 0.22, 0.22, accentColor, null, { rotate: 90 });
      shape(S.triangle, 0.08, 0.68, 0.22, 0.22, accentColor, null, { rotate: 270 });
      break;

    case "arrow_right":
      shape(S.rightArrow, 0.10, 0.24, 0.80, 0.52, accentColor, null);
      break;

    default:
      oval(0.10, 0.10, 0.80, 0.80, null, color, strokePt);
      oval(0.38, 0.38, 0.24, 0.24, accentColor, null);
  }
}

function listIcons() {
  return [...ICON_NAMES];
}

module.exports = {
  ICON_NAMES,
  addIcon,
  listIcons,
};
