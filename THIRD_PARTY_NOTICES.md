# Third-Party Notices & Open-Source Attributions

`commercial-pptx-studio` is a locally authored Antigravity skill that incorporates or adapts the following open-source components under their respective licenses:

1. **OOXML Theme Application & 39-Schema XSD Validator (`scripts/ooxml_engine/`)**
   - **Source**: `anthropics/skills` (`skills/pptx`, commit `6e83444f`, https://github.com/anthropics/skills)
   - **License**: Apache License 2.0 (full verbatim license text preserved in `scripts/ooxml_engine/LICENSE.txt`)
   - **Files included**: `apply_theme.js`, `office/validate.py`, `office/validators/`, `office/schemas/`, `office/helpers/`, `office/soffice.py`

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
