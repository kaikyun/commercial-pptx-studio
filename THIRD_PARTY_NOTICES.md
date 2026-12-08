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
   - **Source Han Serif CN (思源宋体 CN)** & **Source Han Sans CN (思源黑体 CN)** — Adobe official static OTF releases
   - **License**: SIL Open Font License 1.1 (free for personal and commercial use)
   - **Official Releases**:
     - https://github.com/adobe-fonts/source-han-serif/releases
     - https://github.com/adobe-fonts/source-han-sans/releases

6. **Precompiled Native Vector Icon Paths (`registry/icons_custgeom.json`, `scripts/icon_registry.js`, `scripts/build_icon_registry.py`)**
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
