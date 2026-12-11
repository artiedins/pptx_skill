---
name: pptx
description: End-to-end PowerPoint (.pptx) authoring, design system, OOXML editing, deterministic geometry auditing, schema validation, and visual QA. Use whenever creating, editing, auditing, or reviewing presentations.
---

# PPTX Skill

A complete toolkit for building executive-grade `.pptx` decks from scratch, safely editing existing `.pptx` templates, validating OOXML compliance against ISO/IEC 29500 schemas, auditing layout geometry offline, and running visual QA with `vision_skill`.

## Start Here: Pick Your Workflow

1. **Check the environment first**:
   ```bash
   python3 skills/pptx_skill/scripts/pptx_tool.py status
   ```
2. **Choose the right path**:
   - **Adapting an official corporate template (`skills/pptx_skill/official.pptx` or `.potx`)** -> Use `pptx_tool.py template-inspect --init-plan`, review `template_plan.json` (layouts, approved footers, hardcoded colors, fonts), and run `pptx_tool.py template-adapt` to create `template.pptx` + `template_profile.json` styled with Swiss Graphite (see `references/official-templates.md`).
   - **Building a new deck from scratch (or with `template_profile.json`)** -> Use `scripts/js/deck_kit.js` (Node + `pptxgenjs` + auto-theme injection; pass `templateProfile: true` to inherit approved footers, canvas, and exported logo).
   - **Editing an existing template or branded `.pptx`** -> Use `pptx_tool.py unpack`, `add-slide`, direct XML edits, `clean`, and `pack --validate --original` (see `references/templates-ooxml.md`).
   - **Auditing, extracting, or reviewing any `.pptx`** -> Use `pptx_tool.py inspect`, `text`, `audit`, `validate`, `render`, and `review`.

## The 5-Step Build & Verification Loop

### 1. Plan the Story Before Writing Code
Read `references/storytelling.md` when structuring executive or strategic decks:
- Lead with the recommendation (Pyramid Principle / BLUF), not background chronology.
- Write **assertion titles** ("Platform migration lifts gross margin by 340 bps across three core regions"), never topic labels ("Architecture Overview"). Run the **title-reading test**: reading slide titles alone must tell the entire story.
- Decide **presented** (low text, visual anchors, verbal detail in speaker notes) vs. **self-study** (self-contained prose + structured takeaways) up front.
- Assign a distinct layout archetype to every consecutive slide so no two adjacent slides look like the same template.

### 2. Build With `scripts/js/deck_kit.js`
Read `references/design-craft.md` and `references/pptxgenjs-gotchas.md` for design rules and OOXML traps.

`deck_kit.js` wraps `pptxgenjs` with our unified `#FF4400`-highlight color system (`assets/color_system.json`), defaulting to **Swiss Graphite** (`#14171C` Obsidian Graphite, `#FFFFFF` Gallery White, `#FF4400` Signal Orange highlight, and a 6-color CC: `#FF4400`, `#1B365D`, `#0D7A7E`, `#E2A832`, `#5C85B8`, `#8792A0`, plus Focus Mode CC for charts). Four companion `#FF4400` palettes (`warmBauhaus`, `obsidianMonolith`, `nordicTitanium`, `cobaltTelemetry`) are also available via `pptx_tool.py palettes`. It provides real OOXML `SchemeColor` masters (`COVER_DARK`, `SECTION_DARK`, `CONTENT_LIGHT`, `CONTENT_DARK`), memoized crisp PNG icon rendering (`react-icons` + `sharp`), and anti-slop executive components:
- `addCoverSlide`, `addSectionSlide`, `addContentSlide` (explicit left-aligned kicker + title + automatic section tracker + source footer + speaker notes)
- `addKpiStrip` (open vertical hairline dividers, zero grey-box card fatigue)
- `addHairlineMatrix` (clean 2x2 or 1x2 crosshair layout)
- `addSignalRows` (pill-led rows separated by subtle hairlines)
- `addActionRows` (numbered actions with a dedicated right-hand timing pill column)
- `addTimeline` (horizontal milestone track with phase nodes)
- `addCleanChart` (native OOXML charts with direct data labels, hidden redundant value axes, and automatic `crossesAt` schema repair)
- `addStyledTable` (header band, alternating tint, explicit column widths and alignment)
- `addCard`, `addPill`, `addIconBadge`, `addHairline`, `addBulletList`
- `save(outPath)` writes the `.pptx` AND automatically runs `apply_theme.js` to inject real `clrScheme` + `fontScheme` into `ppt/theme/theme1.xml`, repair chart XML, and strip invalid ZIP folder entries.

Minimal starter:
```js
const kit = require('./skills/pptx_skill/scripts/js/deck_kit.js');

async function main() {
  // Defaults to Swiss Graphite (#FF4400 highlight + 6-color CC)
  const deck = kit.createDeck({
    title: 'Q1 Executive Brief',
    author: 'Strategy Team',
    footer: 'Q1 Executive Brief',
  });

  deck.addCoverSlide({
    kicker: 'STRATEGY BRIEF',
    title: 'Q1 Platform Priorities',
    subtitle: 'Three investment decisions required before peak traffic ramps open.',
    meta: 'Leadership Review | Dec 2026',
    notes: 'Open with the three investment decisions needed this quarter.',
  });

  const s = deck.addContentSlide({
    kicker: 'KEY SIGNALS',
    title: 'Enterprise demand concentrates in three high-margin workload lanes',
    section: '01 Overview',
    source: 'Source: Quarterly platform capacity & revenue model',
    notes: 'Walk left to right across the three KPI anchors.',
  });
  deck.addKpiStrip(s, [
    { value: '$4.8B', label: 'Annualized GMV', sub: '2026 forecast', accent: true },
    { value: '+42%', label: 'Peak RPS growth', sub: 'Year over year' },
    { value: '6 mo', label: 'Migration window', sub: 'Apr-Sep 2026' },
  ], { y: 1.55, h: 1.45 });

  await deck.save('out.pptx');
}
main();
```

### 3. Run Deterministic Checks (Fast, Offline, Zero Cost)
Always run all three checks right after saving:
```bash
python3 skills/pptx_skill/scripts/pptx_tool.py validate out.pptx
python3 skills/pptx_skill/scripts/pptx_tool.py audit out.pptx
python3 skills/pptx_skill/scripts/pptx_tool.py text out.pptx --check-placeholders
```
- `validate` checks full ISO/IEC 29500 XSD schemas, relationships, content types, chart XML, and ZIP structure.
- `audit` measures wrapped text heights with real Linux metric fonts (`LiberationSans` / `LiberationSerif` / `LiberationMono`) to catch text overflow, foreground bounding-box overlaps, out-of-bounds shapes, unsafe fonts, double bullets, trailing title periods, and leftover placeholders.
- Fix every `ERROR` (and review every `WARN`) before rendering.

### 4. Render & Visually Review Every Slide
Offline audits catch geometry and XML bugs, but rendered pixels catch visual hierarchy, contrast, alignment rhythm, and grey-box card fatigue. Read `references/visual-qa.md` for full setup (including portable LibreOffice AppImage instructions if `soffice` is not installed globally).
```bash
python3 skills/pptx_skill/scripts/pptx_tool.py render out.pptx -o /tmp/pptx_renders --montage
python3 skills/pptx_skill/scripts/pptx_tool.py review out.pptx -o /tmp/pptx_review --slides-dir /tmp/pptx_renders --run
```
- Per-slide pass: strict 1-to-10 JSON rubric inspecting clipping, overlap, contrast, whitespace, and polish.
- Deck-level pass: cross-model review of the labeled `montage.png` contact sheet to catch consecutive duplicate layouts, card fatigue, and palette drift.

### 5. Adapt Official Corporate Templates & Edit Existing Decks Safely
When a user drops an official company template at `skills/pptx_skill/official.pptx` (or `.potx`), investigate it first so you can decide which layouts, approved legal/compliance footers, fonts, and brand assets to preserve while adapting the color system to Swiss Graphite (`#FF4400`):
```bash
python3 skills/pptx_skill/scripts/pptx_tool.py template-inspect --init-plan
# Review and customize skills/pptx_skill/template_plan.json (see references/official-templates.md)
python3 skills/pptx_skill/scripts/pptx_tool.py template-adapt --plan skills/pptx_skill/template_plan.json --export-assets
```
This writes `skills/pptx_skill/template.pptx` (for Python/OOXML authoring) and `skills/pptx_skill/template_profile.json` (pass `templateProfile: true` into `deck_kit.createDeck(...)`).

Never rewrite a rich corporate template from scratch if you only need to update or add slides:
```bash
python3 skills/pptx_skill/scripts/pptx_tool.py inspect deck.pptx
python3 skills/pptx_skill/scripts/pptx_tool.py unpack deck.pptx /tmp/pptx_unpacked
python3 skills/pptx_skill/scripts/pptx_tool.py add-slide /tmp/pptx_unpacked slide2.xml --after slide2.xml
# Edit ppt/slides/slideN.xml carefully with defusedxml.minidom
python3 skills/pptx_skill/scripts/pptx_tool.py clean /tmp/pptx_unpacked
python3 skills/pptx_skill/scripts/pptx_tool.py pack /tmp/pptx_unpacked edited.pptx --validate --original deck.pptx
```

## CLI Quick Reference (`scripts/pptx_tool.py`)

| Command | Purpose |
| --- | --- |
| `status [--json]` | Check Python libs, Node libs, `soffice`, `pdftoppm`, fonts, `vision_skill` |
| `template-inspect [official.pptx] [--init-plan] [--json]` | Investigate layouts, approved footers, brand assets, fonts, and hardcoded colors |
| `template-adapt [official.pptx] [--plan plan.json] [-o template.pptx]` | Prune layouts/slides, preserve approved footers, apply `#FF4400` palette, validate XSD, write `template_profile.json` |
| `template-preview [official.pptx] [-o preview.pptx]` | Build a 1-slide-per-layout labeled preview deck for visual inspection |
| `inspect <deck> [--json]` | Slide count, canvas size, theme colors/fonts, layouts, slide summary |
| `text <deck> [--check-placeholders]` | Markdown dump of text, tables, charts, alt-text, and speaker notes |
| `audit <deck> [--strict] [--verbose] [--json]` | Offline overflow, overlap, OOB, font, bullet, and hygiene linter |
| `validate <target> [--original src] [--auto-repair]` | ISO/IEC 29500 OOXML XSD & relationship validation |
| `palettes [--json]` | Show the default Swiss Graphite `#FF4400` palette, 6-color CC, and companion palettes |
| `theme <deck> [theme.json|palette] [-o out.pptx]` | Inject real OOXML `clrScheme` and `fontScheme` (defaults to `swissGraphite`) + repair chart XML |
| `unpack <deck> <dir>` | Safely extract `.pptx` and pretty-print XML parts for editing |
| `pack <dir> <out.pptx> [--validate] [--original src]` | Compact XML whitespace, rezip cleanly, and optionally validate |
| `add-slide <target> <source> [--after slideN.xml]` | Duplicate a slide or instantiate a layout with full OOXML bookkeeping |
| `clean <unpacked_dir>` | Remove orphaned slides, media, rels, and content-types |
| `render <deck> -o <dir> [--montage] [--dpi 150]` | Export PDF + PNG/JPG slides + labeled contact sheet via LibreOffice |
| `review <deck> -o <dir> [--slides-dir dir] [--run]` | Generate (or run) `vision_skill` per-slide JSON rubric + montage audit |

## Reference Guides (Read On Demand)

| Guide | Read when... |
| --- | --- |
| `references/official-templates.md` | Investigating `official.pptx`/`.potx`, deciding what to keep, preserving approved footers, and creating `template.pptx` |
| `references/storytelling.md` | Planning deck narrative, executive storylines, assertion titles, or density |
| `references/design-craft.md` | Choosing palettes, breaking card fatigue, spacing, charts, and tables |
| `references/pptxgenjs-gotchas.md` | Writing raw `pptxgenjs` code or debugging OOXML/PowerPoint quirks |
| `references/visual-qa.md` | Setting up LibreOffice rendering or running `vision_skill` visual loops |
| `references/templates-ooxml.md` | Unpacking, duplicating, and editing existing `.pptx` templates via XML |
