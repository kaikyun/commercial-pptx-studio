# Third-Party Notices & Open-Source Attributions

`commercial-pptx-studio` is a locally authored Antigravity skill that incorporates or adapts the following open-source components under their respective licenses:

1. **OOXML Theme Application & PPTX XSD Validator (`scripts/ooxml_engine/` & `scripts/polish_ooxml.py`)**
   - **Source**: `anthropics/skills` (`skills/pptx`, commit `6e83444f`, https://github.com/anthropics/skills)
   - **License**: Apache License 2.0 (full verbatim license text preserved in `scripts/ooxml_engine/LICENSE.txt`)
   - **Files included & modifications**:
     - `scripts/ooxml_engine/office/validate.py`, `office/validators/{base.py,pptx.py}`, `office/schemas/` (trimmed to the 15 PPTX-reachable ISO-29500/ECMA-376 XSD files; unused DOCX/XLSX validators and schemas removed), `office/helpers/`, `office/soffice.py`.
     - Theme color injection, fail-fast `srgbClr`/`prstDash` checks, `<c:crossesAt val="autoZero"/>` repair, and empty ZIP directory stripping originally from upstream `apply_theme.js` have been **ported, modified, and merged into `scripts/polish_ooxml.py`** (`--theme` / `--theme-only`) for single-pass atomic processing.

2. **Aesthetic Style Presets Reference (`references/style-catalog.md`, selected style archetypes)**
   - **Source**: `qybaihe/codex-ppt` (`references/aesthetic-style-library.md`, commit `2a132f1`, https://github.com/qybaihe/codex-ppt)
   - **License**: MIT License (Copyright (c) 2026 qybaihe)
   - **Usage**: Curated aesthetic archetype names, color inspirations, and scenario routing adapted for 100% native vector editable PPTX templates (no demo images or raster pipelines bundled).

3. **Visual Aesthetics & Anti-AI-Slop Principles (`references/anti-ai-aesthetics.md`)**
   - **Source**: Distilled and adapted for 16:9 commercial PPTX templates from `google-gemini/demolab` (`gemini-frontend-design`, https://github.com/google-gemini/demolab)
   - **License**: Apache License 2.0

4. **Design-Critique & Anti-Template Methodology (`references/anti-ai-aesthetics.md`, Section 6)**
   - **Source**: Selected craft-review & anti-template heuristics adapted from `dickwu/apple-design-skill` (`SKILL.md`, commit `f3379ac`, https://github.com/dickwu/apple-design-skill)
   - **License**: MIT License (Copyright (c) 2026 Peilin Wu)
   - **Scope Boundary**: Only general MIT-licensed critique heuristics (interchangeability test, remove-one-accessory restraint, numbers-not-adjectives review format) were distilled in original wording; **zero Apple HIG guideline text, Apple fonts, or Apple trademarks/assets are included**.

5. **Recommended Runtime Fonts (External Prerequisite — Not Bundled)**
   - **Source Han Serif CN (思源宋体 CN)** & **Source Han Sans CN (思源黑体 CN)** — Adobe official static OTF releases (`SIL Open Font License 1.1`, free for personal and commercial use)
     - https://github.com/adobe-fonts/source-han-serif/releases
     - https://github.com/adobe-fonts/source-han-sans/releases
   - **Maple Mono CN** (`subframe7536/maple-font`, tag `v7.9`, https://github.com/subframe7536/maple-font) — `SIL Open Font License 1.1` (optional monospace CJK accent font)
   - **Mona Sans** (`github/mona-sans`, tag `v2.0.27`, https://github.com/github/mona-sans) — `SIL Open Font License 1.1` (optional KPI display sans font)
   - **Departure Mono** (`rektdeckard/departure-mono`, tag `v1.500`, https://github.com/rektdeckard/departure-mono) — **`MIT License` (`Copyright (c) 2024 Helena Zhang & Tobias Fried`)** (optional retro pixel mono badge font)

6. **Flexoki Ink & Paper Palette Presets (`S02-D` / `S02-E` in `registry/styles.json` & `scripts/generate_theme_skins.py`)**
   - **Source**: `kepano/flexoki` (`2.0.0`, https://github.com/kepano/flexoki)
   - **License**: MIT License (`Copyright (c) 2023 Steph Ango`)
   - **Usage**: Exact Flexoki paper/ink hex tokens calibrated against WCAG AA >= 4.5:1 into `S02-D` (`FlexokiPaperInk`) and `S02-E` (`FlexokiNightInk`).
   - **Verbatim License Text**:

```text
MIT License

Copyright (c) 2023 Steph Ango

Permission is hereby granted, free of charge, to any person obtaining a copy
of this software and associated documentation files (the "Software"), to deal
in the Software without restriction, including without limitation the rights
to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
copies of the Software, and to permit persons to whom the Software is
furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all
copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
SOFTWARE.
```

7. **Pigment-Physics Color Mixing (`scripts/color_harmony.js` & `package.json`)**
   - **Source**: `rvanwijnen/spectral.js` (`v3.0.0`, https://github.com/rvanwijnen/spectral.js)
   - **License**: MIT License (`Copyright (c) 2025 Ronald van Wijnen`)
   - **Usage**: Installed as an npm dependency (`spectral.js`) for Kubelka-Munk pigment mixing (`color_harmony.js`).

8. **Distilled Design, Diagram & Eval Heuristics (Documentation / Rule Synthesis Only — No Upstream Assets Bundled)**
   - `cathrynlavery/diagram-design` (`MIT`, commit `6496251`) — schematic density, single-focal accent, and honest funnel/loop/swimlane layout conventions synthesized into `references/grid-and-chart-spec.md` & `scripts/diagram_atoms.js`.
   - `jakubkrehel/skills` (`MIT`, commit `f8457b0`) — perceptual OKLCH contrast & color-token methodology synthesized into `scripts/extract_brand_profile.py` & `references/anti-ai-aesthetics.md`.
   - `zarazhangrui/frontend-slides` (`MIT`, `v2.1.0`) — "Show, don't tell" style discovery heuristics synthesized into `references/workflow-and-gates.md`.
   - `nextlevelbuilder/ui-ux-pro-max-skill` (`MIT`, `v2.15.0`) — scenario-to-layout/narrative mapping table distilled into `references/style-catalog.md`.
   - `Leonxlnx/taste-skill` (`MIT`, `v2.5.1`) & `Nutlope/hallmark` (`MIT`, commit `04977e1`) — anti-AI-slop rules synthesized into `references/anti-ai-aesthetics.md`.
   - `promptfoo/promptfoo` (`MIT`, `0.128.0`) — optional local eval harness schema (`evals/promptfooconfig.yaml`, `evals/assert_deck_spec.js`).
   - *Note*: `openai/skills` (`49f948f`) was checked; `skills/.curated/slides` is no longer present in upstream `.curated`, so nothing from `openai/skills` was bundled.

9. **Curated 3D Transparent Sticker Library (`assets/fluent_stickers/`, 23 PNGs)**
   - **Source**: `microsoft/fluentui-emoji` (commit `1ffb34c`, https://github.com/microsoft/fluentui-emoji)
   - **License**: MIT License (`Copyright (c) Microsoft Corporation.`, verbatim copy stored in `assets/fluent_stickers/LICENSE.txt`)
   - **Mandatory Commercial Distribution Requirement**: Whenever a compiled `.pptx` embeds `IMG_可爱贴纸_FLUENT_*` / `FLUENT_STICKER_*` images, `scripts/user_state.py render-copyright --pptx` and `render-third-party-notices --pptx` automatically detect and attach the Microsoft MIT License text below.

10. **Precompiled Native Vector Icon Paths (`registry/icons_custgeom.json`, `scripts/icon_registry.js`, `scripts/build_icon_registry.py`)**
   - **Source**: `@tabler/icons` **v3.56.0** (https://github.com/tabler/tabler-icons)
   - **License**: MIT License — `Copyright (c) 2020-2026 Paweł Kuna`
   - **Usage & Modification**: 72 curated `24×24` outline SVG icons were compiled offline via Stroke-to-Outline expansion and 2D Boolean Union (`scripts/build_icon_registry.py`) into closed pure-fill OOXML `<a:custGeom>` polygon rings stored in `registry/icons_custgeom.json`.
   - **Mandatory Commercial Distribution Requirement**: Under the MIT License, commercial use and modification are permitted, **provided the copyright notice and permission notice below are retained in all distributed copies** (automatically bundled into commercial delivery packs via `scripts/user_state.py render-copyright` and `render-third-party-notices`).
   - **Verbatim License Text**:

```text
MIT License

Copyright (c) 2020-2026 Paweł Kuna

Permission is hereby granted, free of charge, to any person obtaining a copy
of this software and associated documentation files (the "Software"), to deal
in the Software without restriction, including without limitation the rights
to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
copies of the Software, and to permit persons to whom the Software is
furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all
copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
SOFTWARE.
```
