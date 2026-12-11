# pptx_skill

A standalone, one-stop toolkit for building, editing, auditing, validating, and visually reviewing PowerPoint (`.pptx`) presentations.

`pptx_skill` distills executive presentation craft, a `pptxgenjs` component kit with real OOXML theme injection, ISO/IEC 29500 XSD validation, an offline geometry and typography linter, safe OOXML package editing, and LibreOffice + `vision_skill` visual QA into one self-contained repository.

## Repository Layout

```
pptx_skill/
  SKILL.md                  # Agent playbook and workflow guide
  README.md                 # Setup, usage, and architecture
  LICENSE                   # Apache-2.0
  THIRD-PARTY-NOTICES.md    # Upstream attributions (Anthropic skills/pptx, ppt-skill)
  package.json              # Node dependencies (pptxgenjs, jszip, react-icons, sharp)
  requirements.txt          # Python dependencies (lxml, Pillow, defusedxml, python-pptx)
  assets/
    color_system.json       # Single source of truth for Swiss Graphite (#FF4400) & 5 curated CCs
    neutral-template.pptx   # Clean 16:9 Swiss Graphite starter template for OOXML workflows
  examples/
    demo_deck.js            # Complete 6-slide showcase exercising all deck_kit components
  references/
    official-templates.md   # Investigating official.pptx -> template.pptx + template_profile.json
    storytelling.md         # Pyramid Principle, BLUF, assertion titles, density rules
    design-craft.md         # 60-30-10 color balance, anti-slop layouts, charts & tables
    pptxgenjs-gotchas.md    # OOXML / pptxgenjs traps and automatic guards
    visual-qa.md            # LibreOffice rendering, portable AppImage setup, vision QA
    templates-ooxml.md      # Unpack -> add-slide -> XML edit -> clean -> pack workflow
  scripts/
    pptx_tool.py            # Unified Python CLI
    js/
      deck_kit.js           # High-craft pptxgenjs builder + palettes + templateProfile + icons + auto-theme
      apply_theme.js        # OOXML theme1.xml injector + chart crossesAt repair
    plib/
      inspect_text.py       # Deck inventory, theme reader, markdown & placeholder extractor
      audit.py              # Offline TTF-metric overflow, overlap, margin, font & hygiene linter
      package_ops.py        # Status checks, unpack/pack, pure-Python theme fallback
      render_review.py      # LibreOffice + pdftoppm rendering, montage builder, vision_skill review
      template_ops.py       # Official corporate template investigation, pruning, color/footer adaptation, and profile export
    office/                 # Vendored ISO/IEC 29500 schemas, validators, soffice shim, add_slide, clean
  tests/
    test_skill.py           # Offline end-to-end verification suite
```

## Setup

### Python (audit, inspect, validate, package editing, render, review)
```bash
pip install -r requirements.txt
```

### Node.js (deck authoring with `deck_kit.js` and `apply_theme.js`)
```bash
npm install
```

### Optional Rendering & Visual QA
- `pdftoppm` (`poppler-utils`) and LibreOffice (`soffice` on `PATH`, `PPTX_SOFFICE=/path/to/soffice`, or an extracted portable Linux AppImage; see `references/visual-qa.md`).
- For AI visual slide reviews, install sibling `skills/vision_skill` with OpenRouter credentials.

Check your setup at any time:
```bash
python3 scripts/pptx_tool.py status
```

## Quick Start

Build the 6-slide showcase deck (using the default **Swiss Graphite** `#FF4400` palette and Focus Mode CC) and run all offline quality gates:
```bash
python3 scripts/pptx_tool.py palettes
node examples/demo_deck.js /tmp/demo_deck.pptx
python3 scripts/pptx_tool.py validate /tmp/demo_deck.pptx
python3 scripts/pptx_tool.py inspect /tmp/demo_deck.pptx
python3 scripts/pptx_tool.py audit /tmp/demo_deck.pptx --strict
python3 scripts/pptx_tool.py text /tmp/demo_deck.pptx --check-placeholders
```

Render slides and prepare (or run) a visual QA review:
```bash
python3 scripts/pptx_tool.py render /tmp/demo_deck.pptx -o /tmp/demo_renders --montage
python3 scripts/pptx_tool.py review /tmp/demo_deck.pptx -o /tmp/demo_review --slides-dir /tmp/demo_renders
```

### Adapting an Official Corporate Template

Drop a company template at `skills/pptx_skill/official.pptx` (or `official.potx`), inspect it, review the generated plan, and build an adapted Swiss Graphite `template.pptx` + `template_profile.json` (preserving kept layouts and approved footers):

```bash
python3 scripts/pptx_tool.py template-inspect --init-plan
# Review/edit template_plan.json (see references/official-templates.md)
python3 scripts/pptx_tool.py template-adapt --plan template_plan.json --export-assets
```

Then either build directly on `template.pptx` via `open_adapted_template()` / OOXML editing, or pass `templateProfile: true` to `deck_kit.createDeck(...)` to inherit the approved footer, canvas size, safe zone, and exported logo.

## Running Tests

```bash
python3 -m unittest discover -s tests -v
```

The test suite verifies `deck_kit.js`, `apply_theme.js`, ISO/IEC 29500 XSD validation, `inspect`, `text` (including placeholder detection), `audit` (confirming clean decks pass and intentional overflow, overlap, double-bullet, unsafe-font, and placeholder defects fail), `theme` injection (both Node and Python backends), `unpack`/`add-slide`/`clean`/`pack`, montage stitching, and `review` batch generation.

## Attribution

This repository builds on open-source OOXML schemas, validation utilities, and presentation craft distilled from Anthropic's `skills/pptx` (Apache-2.0) and Matthias Brusdeylins's `ppt-skill` (MIT). See `THIRD-PARTY-NOTICES.md` for full details.
