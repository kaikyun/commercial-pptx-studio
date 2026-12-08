/**
 * Commercial-Grade Native DrawingML <a:custGeom> Vector Icon Registry for commercial-pptx-studio.
 *
 * Architecture (Path B — Offline Stroke-to-Outline + 2D Boolean Union):
 * - Precompiled from @tabler/icons v3.56.0 (MIT License, Copyright (c) 2020-2026 Paweł Kuna,
 *   https://github.com/tabler/tabler-icons) via scripts/build_icon_registry.py into
 *   registry/icons_custgeom.json.
 * - Every icon renders as a SINGLE native PowerPoint <a:custGeom> pure-fill shape
 *   (<a:solidFill><a:schemeClr/></a:solidFill> + <a:ln><a:noFill/></a:ln>), so:
 *   1. Visual weight scales proportionally at any size (0.24in..4.0in) without OOXML stroke distortion.
 *   2. Zero <a:ln> width conflict with V09 grammar line-width rules.
 *   3. Exact 2D Boolean Union + strict Y-down CW exterior / CCW hole winding eliminates
 *      overlapping-stroke hollow artifacts across PowerPoint, WPS, Keynote, and LibreOffice.
 *   4. 100% bound to SchemeColor tokens -> automatic one-click theme swap (V23).
 *
 * Commercial Notice Requirement:
 * - Tabler Icons is MIT-licensed (commercial use permitted, copyright + license notice MUST be
 *   retained in distributed copies). Always bundle the verbatim notice via
 *   `python3 scripts/user_state.py render-third-party-notices` into every delivery pack (S5.2).
 */

const fs = require("fs");
const path = require("path");

const REGISTRY_PATH = path.resolve(__dirname, "..", "registry", "icons_custgeom.json");

let _cache = null;
function loadIconRegistry() {
  if (!_cache) {
    _cache = JSON.parse(fs.readFileSync(REGISTRY_PATH, "utf8"));
  }
  return _cache;
}

const _reg = loadIconRegistry();
const ICON_NAMES = Object.keys(_reg.icons);
const _TABLER_SLUG_TO_ID = {};
for (const [id, entry] of Object.entries(_reg.icons)) {
  if (entry.tabler) {
    _TABLER_SLUG_TO_ID[entry.tabler] = id;
  }
}

function _r(n) {
  return Number(n.toFixed(4));
}

function resolveIconId(name) {
  if (!name) return "target";
  if (_reg.icons[name]) return name;
  const norm = String(name).trim().toLowerCase();
  if (_reg.icons[norm]) return norm;
  const underscored = norm.replace(/-/g, "_");
  if (_reg.icons[underscored]) return underscored;
  const dashed = norm.replace(/_/g, "-");
  if (_TABLER_SLUG_TO_ID[dashed]) return _TABLER_SLUG_TO_ID[dashed];
  return "target";
}

function listIcons() {
  return [...ICON_NAMES];
}

function getIconSourceMetadata() {
  return { ..._reg.source };
}

/**
 * Convert compact flat integer ring arrays (0..gridUnits) into PptxGenJS custGeom `points`.
 */
function buildCustGeomPoints(rings, szInches, gridUnits = 1000) {
  const scale = szInches / gridUnits;
  const points = [];
  for (const ring of rings) {
    if (!Array.isArray(ring) || ring.length < 6) continue;
    for (let i = 0; i < ring.length; i += 2) {
      const px = _r(ring[i] * scale);
      const py = _r(ring[i + 1] * scale);
      if (i === 0) {
        points.push({ x: px, y: py, moveTo: true });
      } else {
        points.push({ x: px, y: py });
      }
    }
    points.push({ close: true });
  }
  return points;
}

/**
 * Draw a native <a:custGeom> pure-fill vector icon on a PptxGenJS slide.
 *
 * @param {object} slide - PptxGenJS slide instance
 * @param {object} pres - PptxGenJS presentation instance (for ShapeType & SchemeColor)
 * @param {string} name - Icon ID from ICON_NAMES (or Tabler slug)
 * @param {object} [opts]
 * @param {number} [opts.x=1.0] - Left coordinate in inches
 * @param {number} [opts.y=1.0] - Top coordinate in inches
 * @param {number} [opts.size=0.38] - Icon bounding box width/height in inches
 * @param {string} [opts.color] - SchemeColor for icon fill (defaults to pres.SchemeColor.accent1)
 * @param {string|null} [opts.badgeBg=null] - Optional background badge SchemeColor (e.g. C.background2)
 * @param {"square"|"circle"|"roundRect"} [opts.badgeShape="square"] - Badge container geometry
 */
function addIcon(slide, pres, name, opts = {}) {
  const C = pres.SchemeColor;
  const S = pres.ShapeType;
  const iconId = resolveIconId(name);
  const entry = _reg.icons[iconId];

  const {
    x = 1.0,
    y = 1.0,
    size = 0.38,
    color = C.accent1,
    badgeBg = null,
    badgeShape = "square",
  } = opts;

  let ox = x;
  let oy = y;
  let sz = size;

  if (badgeBg) {
    const shapeType =
      badgeShape === "circle"
        ? S.ellipse
        : badgeShape === "roundRect"
        ? S.roundRect
        : S.rect;
    const badgeCfg = {
      objectName: `ICON_${iconId}_badge`,
      x: _r(x),
      y: _r(y),
      w: _r(size),
      h: _r(size),
      fill: { color: badgeBg },
      line: { type: "none" },
    };
    if (badgeShape === "roundRect") {
      badgeCfg.rectRadius = 0.22;
    }
    slide.addShape(shapeType, badgeCfg);
    const pad = size * 0.22;
    ox = x + pad;
    oy = y + pad;
    sz = size - pad * 2;
  }

  const points = buildCustGeomPoints(entry.rings, sz, _reg.grid_units || 1000);
  slide.addShape(S.custGeom, {
    objectName: `ICON_${iconId}`,
    x: _r(ox),
    y: _r(oy),
    w: _r(sz),
    h: _r(sz),
    points,
    fill: { color },
    line: { type: "none" },
  });
}

module.exports = {
  ICON_NAMES,
  addIcon,
  resolveIconId,
  listIcons,
  getIconSourceMetadata,
};
