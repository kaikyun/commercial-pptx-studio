#!/usr/bin/env node
/**
 * Deterministic deck_spec.json regression assertions for commercial-pptx-studio & promptfoo.
 *
 * Dual usage:
 *   1) Promptfoo JS assertion: module.exports = (output, context) => ({ pass, score, reason })
 *   2) Standalone CLI check: node evals/assert_deck_spec.js <path/to/deck_spec.json>
 */

const fs = require("fs");
const path = require("path");

const SKILL_ROOT = path.resolve(__dirname, "..");
const STYLES_PATH = path.join(SKILL_ROOT, "registry", "styles.json");
const FLUENT_MANIFEST_PATH = path.join(SKILL_ROOT, "assets", "fluent_stickers", "manifest.json");
const VALID_ATOMS = new Set([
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
]);

function extractJson(raw) {
  if (raw && typeof raw === "object") return raw;
  const txt = String(raw || "").trim();
  const fenced = txt.match(/```(?:json)?\s*([\s\S]*?)```/i);
  const candidate = fenced ? fenced[1].trim() : txt;
  return JSON.parse(candidate);
}

function flattenText(val) {
  if (!val) return "";
  if (typeof val === "string") return val;
  if (Array.isArray(val)) return val.map(flattenText).join("\n");
  if (typeof val === "object") {
    if (val.baselineKpi) {
      return `${val.baselineKpi.value || ""}${val.baselineKpi.unit || ""}`;
    }
    if (typeof val.text === "string") return val.text;
  }
  return "";
}

function validateDeckSpec(spec) {
  const reg = JSON.parse(fs.readFileSync(STYLES_PATH, "utf8"));
  const validStyles = new Set(Object.keys(reg.styles || {}));
  const validLayouts = new Set(Object.keys(reg.layouts || {}));
  const errors = [];

  if (!spec || typeof spec !== "object") {
    return { pass: false, score: 0, reason: "Spec is not a JSON object." };
  }
  if (!validStyles.has(spec.style_id)) {
    errors.push(`Invalid style_id: ${JSON.stringify(spec.style_id)}`);
  }
  if (!Array.isArray(spec.slides) || spec.slides.length === 0) {
    errors.push("slides must be a non-empty array.");
  } else {
    const styleObj = reg.styles[spec.style_id];
    const allowedLayoutsForStyle = styleObj && Array.isArray(styleObj.layout_ids)
      ? new Set(styleObj.layout_ids)
      : validLayouts;
    let validFluentSlugs = null;
    if (fs.existsSync(FLUENT_MANIFEST_PATH)) {
      const fReg = JSON.parse(fs.readFileSync(FLUENT_MANIFEST_PATH, "utf8"));
      validFluentSlugs = new Set(Object.keys(fReg.stickers || {}));
    }

    spec.slides.forEach((sc, idx) => {
      const p = `Slide #${idx + 1}`;
      if (!sc || typeof sc !== "object" || Array.isArray(sc)) {
        errors.push(`${p}: slide entry must be an object.`);
        return;
      }
      const lid = sc.layout_id || sc.layout;
      if (!validLayouts.has(lid)) {
        errors.push(`${p}: unknown layout_id '${lid}'`);
      } else if (!allowedLayoutsForStyle.has(lid)) {
        errors.push(`${p}: layout_id '${lid}' is not allowed for style '${spec.style_id}'`);
      }

      const phs = sc.placeholders && typeof sc.placeholders === "object" ? sc.placeholders : {};
      const titleTxt = flattenText(phs["PH_标题"] || phs["PH_主标题"] || phs["PH_章节标题"]).trim();
      const hanziCount = (titleTxt.match(/[\u4e00-\u9fff]/g) || []).length;
      if (lid !== "L01" && lid !== "L03" && lid !== "L10" && hanziCount > 24) {
        errors.push(`${p}: title exceeds concise limit (${hanziCount} hanzi): "${titleTxt}"`);
      }

      // Check against fake 01/02 numbering in L11 parallel labels
      if (lid === "L11") {
        for (const [k, v] of Object.entries(phs)) {
          if (k.startsWith("PH_标签_") || k.startsWith("PH_KPI标签_")) {
            const label = flattenText(v).trim();
            if (/^0[1-9]$/.test(label)) {
              errors.push(`${p}: fake sequence label '${label}' in ${k}; use real business metric label.`);
            }
          }
        }
      }

      // Check body bullet count <= 5
      for (const [k, v] of Object.entries(phs)) {
        if (k.startsWith("PH_正文") || k.startsWith("PH_要点正文")) {
          const lines = flattenText(v)
            .split(/\r?\n/)
            .map((s) => s.trim())
            .filter(Boolean);
          if (lines.length > 5) {
            errors.push(`${p}: ${k} has ${lines.length} bullets (>5)`);
          }
        }
      }

      if (Array.isArray(sc.diagrams)) {
        sc.diagrams.forEach((d, di) => {
          if (!d || typeof d !== "object" || Array.isArray(d)) {
            errors.push(`${p}: diagram #${di + 1} must be an object.`);
            return;
          }
          if (!VALID_ATOMS.has(d.atom)) {
            errors.push(`${p}: diagram #${di + 1} unknown atom '${d.atom}'`);
            return;
          }
          const dData = d.data && typeof d.data === "object" ? d.data : d;
          if (d.atom === "funnel" && (!Array.isArray(dData.stages) || dData.stages.length < 2)) {
            errors.push(`${p}: diagram #${di + 1} (funnel) requires data.stages array (>=2).`);
          } else if (d.atom === "cycle" && (!Array.isArray(dData.stations) || dData.stations.length < 3)) {
            errors.push(`${p}: diagram #${di + 1} (cycle) requires data.stations array (>=3).`);
          } else if (d.atom === "swimlane" && (!Array.isArray(dData.lanes) || dData.lanes.length < 2)) {
            errors.push(`${p}: diagram #${di + 1} (swimlane) requires data.lanes array (>=2).`);
          }
        });
      }

      const rawStickers = [];
      if (sc.sticker) rawStickers.push(sc.sticker);
      if (Array.isArray(sc.stickers)) rawStickers.push(...sc.stickers);
      rawStickers.forEach((st, si) => {
        if (!st || (typeof st !== "string" && typeof st !== "object")) {
          errors.push(`${p}: sticker #${si + 1} invalid entry.`);
          return;
        }
        let slug = null;
        if (typeof st === "string" && st.startsWith("fluent:")) {
          slug = st.slice("fluent:".length).trim();
        } else if (typeof st === "object") {
          if (typeof st.fluent === "string") slug = st.fluent.trim();
          else if (typeof st.path === "string" && st.path.startsWith("fluent:")) {
            slug = st.path.slice("fluent:".length).trim();
          }
        }
        if (slug !== null && validFluentSlugs && !validFluentSlugs.has(slug)) {
          errors.push(`${p}: sticker #${si + 1} unknown fluent slug '${slug}'`);
        }
      });
    });
  }

  return {
    pass: errors.length === 0,
    score: errors.length === 0 ? 1 : 0,
    reason: errors.length === 0 ? "All deck_spec structural and anti-AI rules passed." : errors.join("; "),
  };
}

module.exports = (output) => {
  try {
    const spec = extractJson(output);
    return validateDeckSpec(spec);
  } catch (err) {
    return { pass: false, score: 0, reason: `JSON parse failure: ${err.message}` };
  }
};

if (require.main === module) {
  const target = process.argv[2];
  if (!target) {
    console.error("Usage: node evals/assert_deck_spec.js <deck_spec.json>");
    process.exit(2);
  }
  const spec = extractJson(fs.readFileSync(target, "utf8"));
  const res = validateDeckSpec(spec);
  console.log(JSON.stringify(res, null, 2));
  process.exit(res.pass ? 0 : 1);
}
