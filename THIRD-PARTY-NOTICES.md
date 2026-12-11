# Third-Party Notices

This repository (`pptx_skill`, licensed under Apache-2.0) distills and integrates practices and tooling inspired by or adapted from the following open-source projects:

## 1. Anthropic `skills/pptx`
- Source: `https://github.com/anthropics/skills/tree/main/skills/pptx`
- License: Apache License 2.0
- Components incorporated or adapted:
  - OOXML ISO/IEC 29500 XSD schemas and validation modules under `scripts/office/` (`schemas/`, `validators/`, `helpers/`, `validate.py`, `soffice.py`)
  - Package utilities adapted from `add_slide.py`, `clean.py`, `apply_theme.js`, and `slide_text.py`
  - Technical `pptxgenjs` OOXML pitfalls and safe-font list documented in `references/`

## 2. Matthias Brusdeylins `ppt-skill`
- Source: `https://github.com/Brusdeylins/ppt-skill`
- License: MIT License (Copyright (c) 2026 Matthias Brusdeylins)
- Practices and assets incorporated or adapted:
  - Story-first planning concepts (Pyramid Principle, SCQA/SCR, MECE, densification, assertion headlines, title-reading test, self-study vs. presented guidance) distilled in `references/storytelling.md`
  - Design craft principles (60-30-10 color balance, theme color roles, hairlines over heavy frames, layout discipline) distilled in `references/design-craft.md`
  - Optional neutral starter template (`assets/neutral-template.pptx`)

## 3. Runtime Packages (installed via npm / pip, not vendored)
- `pptxgenjs`, `jszip`, `react`, `react-dom`, `react-icons`, `sharp`
- `lxml`, `Pillow`, `defusedxml`, `python-pptx`
