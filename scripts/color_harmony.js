#!/usr/bin/env node
/**
 * Pigment-physics color mixing (Kubelka-Munk via rvanwijnen/spectral.js, MIT)
 * and perceptual OKLCH ramp helper for commercial-pptx-studio.
 *
 * Usage:
 *   node color_harmony.js mix --c1 "#205EA6" --c2 "#FFFCF0" [--t 0.5]
 *   node color_harmony.js palette --c1 "#205EA6" --c2 "#FFFCF0" [--steps 5]
 *   node color_harmony.js harmonize --primary "#205EA6" --accent "#BC5215" --paper "#FFFCF0" --ink "#100F0F"
 */

const fs = require("fs");
const path = require("path");

function resolveSpectral() {
  const localNm = path.resolve(__dirname, "..", "node_modules", "spectral.js");
  if (fs.existsSync(localNm)) return require(localNm);
  return require("spectral.js");
}

const { Color, mix, palette } = resolveSpectral();

function normalizeHex(h) {
  const clean = String(h || "").trim().replace(/^#/, "");
  if (!/^[0-9A-Fa-f]{6}$/.test(clean)) {
    throw new Error(`Invalid 6-digit hex color: ${JSON.stringify(h)}`);
  }
  return `#${clean.toUpperCase()}`;
}

function mixPigment(hex1, hex2, t = 0.5) {
  const rawT = Number(t);
  if (!Number.isFinite(rawT)) {
    throw new Error(`Invalid mix ratio t: ${JSON.stringify(t)} (expected finite number in 0..1)`);
  }
  const w2 = Math.max(0, Math.min(1, rawT));
  const w1 = 1 - w2;
  const out = mix([new Color(normalizeHex(hex1)), w1], [new Color(normalizeHex(hex2)), w2]);
  return out.toString("hex").toUpperCase();
}

function pigmentPalette(hex1, hex2, steps = 5) {
  const rawSteps = Number(steps);
  if (!Number.isFinite(rawSteps)) {
    throw new Error(`Invalid steps: ${JSON.stringify(steps)} (expected finite integer in 2..12)`);
  }
  const n = Math.max(2, Math.min(12, Math.round(rawSteps)));
  return palette(new Color(normalizeHex(hex1)), new Color(normalizeHex(hex2)), n).map((c) =>
    c.toString("hex").toUpperCase()
  );
}

function srgbToOklch(hex) {
  const h = normalizeHex(hex).slice(1);
  const chan = (idx) => {
    const v = parseInt(h.slice(idx, idx + 2), 16) / 255;
    return v <= 0.04045 ? v / 12.92 : Math.pow((v + 0.055) / 1.055, 2.4);
  };
  const r = chan(0);
  const g = chan(2);
  const b = chan(4);
  const l = Math.cbrt(0.4122214708 * r + 0.5363325363 * g + 0.0514459929 * b);
  const m = Math.cbrt(0.2119034982 * r + 0.6806995451 * g + 0.1073969566 * b);
  const s = Math.cbrt(0.0883024619 * r + 0.2817188376 * g + 0.6299787005 * b);
  const L = 0.2104542553 * l + 0.793617785 * m - 0.0040720468 * s;
  const a = 1.9779984951 * l - 2.428592205 * m + 0.4505937099 * s;
  const bv = 0.0259040371 * l + 0.7827717662 * m - 0.808675766 * s;
  const C = Math.hypot(a, bv);
  const H = (Math.atan2(bv, a) * 180) / Math.PI;
  return {
    L: Number(L.toFixed(4)),
    C: Number(C.toFixed(4)),
    H: Number(((H + 360) % 360).toFixed(2)),
  };
}

function harmonizeTheme({ primary, accent, paper = "#FFFCF0", ink = "#100F0F" }) {
  const p = normalizeHex(primary);
  const a = normalizeHex(accent);
  const bg = normalizeHex(paper);
  const fg = normalizeHex(ink);
  return {
    primary: p,
    accent: a,
    paper: bg,
    ink: fg,
    oklch_primary: srgbToOklch(p),
    oklch_accent: srgbToOklch(a),
    pigment_ramp_to_paper: pigmentPalette(p, bg, 5),
    pigment_ramp_to_ink: pigmentPalette(p, fg, 5),
    muted_surface_lt2: mixPigment(bg, p, 0.06),
    subtle_rule_accent4: mixPigment(bg, fg, 0.18),
    accent_tint_wash: mixPigment(bg, a, 0.12),
  };
}

function parseArgs(argv) {
  const cmd = argv[0];
  const opts = {};
  for (let i = 1; i < argv.length; i++) {
    const k = argv[i];
    if (k.startsWith("--")) {
      opts[k.slice(2)] = argv[++i];
    }
  }
  return { cmd, opts };
}

if (require.main === module) {
  const { cmd, opts } = parseArgs(process.argv.slice(2));
  if (cmd === "mix" && opts.c1 && opts.c2) {
    console.log(JSON.stringify({ hex: mixPigment(opts.c1, opts.c2, opts.t ?? 0.5) }));
  } else if (cmd === "palette" && opts.c1 && opts.c2) {
    console.log(JSON.stringify({ colors: pigmentPalette(opts.c1, opts.c2, opts.steps ?? 5) }));
  } else if (cmd === "harmonize" && opts.primary && opts.accent) {
    console.log(
      JSON.stringify(
        harmonizeTheme({
          primary: opts.primary,
          accent: opts.accent,
          paper: opts.paper || "#FFFCF0",
          ink: opts.ink || "#100F0F",
        }),
        null,
        2
      )
    );
  } else {
    console.error("Usage: node color_harmony.js (mix|palette|harmonize) --c1 ... --c2 ...");
    process.exit(2);
  }
}

module.exports = { mixPigment, pigmentPalette, srgbToOklch, harmonizeTheme };
