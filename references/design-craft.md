# Visual Design Craft & Anti-Slop Rules

Good slide design is disciplined restraint: strong contrast, deliberate whitespace, clear hierarchy, and structural variety across consecutive slides.

## 1. Color System & Discipline (60-30-10 Rule)

All default colors and chart Color Cycles (CC) in `pptx_skill` are defined in one source of truth (`assets/color_system.json`) and locked to **Swiss Graphite**, an editorial Braun/Dieter Rams system built around **`#FF4400` Signal Orange** as the focal highlight.

### Master Palette: Swiss Graphite (Default)

| Role | OOXML Slot | Hex | Purpose & Contrast |
| --- | --- | --- | --- |
| Primary Ink / Dark Canvas | `dk1` | `#14171C` | Headings, body copy, dark covers & section dividers (17.96:1 on white) |
| Primary Light Canvas | `lt1` | `#FFFFFF` | Clean 60% content slide canvas, dark-slide headings |
| Secondary Ink / Captions | `dk2` | `#4B535E` | Subtitles, footers, axis labels, secondary body copy (7.78:1 on white) |
| Subtle Surface / Alt Row | `lt2` | `#F4F5F7` | Alternating table rows, light cards, montage canvas |
| Hairline Border | `border` | `#DCE0E6` | 0.75 pt layout dividers, KPI rules, 0.5 pt table borders |
| Caution / Gate Pill | `amber` | `#B45309` | Caution or timing pills where white text needs >= 4.5:1 (5.02:1 on white) |
| **Focal Highlight (CC1)** | `accent1` | **`#FF4400`** | **10% highlight**: focal KPI, dark cover kicker (5.20:1 on `dk1`), focal chart series |
| **Primary Anchor (CC2)** | `accent2` | `#1B365D` | Prussian Navy: baseline chart series, badges, timeline spotlight (12.12:1 w/ white), `hlink` |
| **Secondary Cool (CC3)** | `accent3` | `#0D7A7E` | Instrument Teal: secondary categories, pills (5.12:1 w/ white) |
| **Warm Accent (CC4)** | `accent4` | `#E2A832` | Signal Gold: 4th categorical series (high L* step above `#FF4400`; chart fill only, not small text on white) |
| **Mid-Cool Series (CC5)** | `accent5` | `#5C85B8` | Steel Cerulean: 5th categorical series (cool bridge between navy and slate) |
| **Neutral Series (CC6)** | `accent6` | `#8792A0` | Architectural Slate: 6th series, benchmark bars, dark-slide metadata hairlines |

### Color Cycle (CC) Rules

- **Standard Categorical CC (6 series)**: `["#FF4400", "#1B365D", "#0D7A7E", "#E2A832", "#5C85B8", "#8792A0"]`.
- **Focus Mode CC (`focusSeries: "last"` or index in `addCleanChart`)**: Reserves `#FF4400` strictly for the focal/forecast series and paints baseline/comparison series from `["#1B365D", "#8792A0", "#0D7A7E", "#5C85B8", "#E2A832"]`. For 2-series before/after charts (e.g., 2025 vs 2026), Prussian Navy (`#1B365D`) anchors the baseline and `#FF4400` spotlights the target.
- **60-30-10 restraint**: Keep `#FF4400` under ~10% of slide area. Never color all 4 KPIs or all 4 matrix tags `#FF4400` at once; star one hero metric (`accent: true`) and let `#14171C` / `#1B365D` carry supporting structure.
- **WCAG & CVD accessibility**: `#FF4400` on dark `#14171C` passes WCAG AA (5.20:1); on pure white (`3.45:1`) reserve it for large numerals (>= 18 pt), bold uppercase kickers, graphical bars, and focal badges rather than small body copy. Never rely on color alone in 4+ series charts: pair the CC with direct data labels (`showValue: true`), clear legends, or marker/dash variation.
- **Theme-linked colors**: Use `pres.SchemeColor` (`deck.C.text1`, `deck.C.accent1`, etc.) and inject real OOXML `clrScheme` values into `ppt/theme/theme1.xml` (automatic in `deck_kit.js` and `pptx_tool.py theme`).

### Curated `#FF4400` Palettes Available (`pptx_tool.py palettes`)

Five `#FF4400`-highlight palettes and CCs ship in `assets/color_system.json`. **Swiss Graphite** is the skill-wide default because it delivered the best balance of Swiss editorial restraint, dark-cover authority, and multi-series chart separation:

| Key | Name | Character | Neutrals (`dk1` / `lt2`) | 6-Color CC |
| --- | --- | --- | --- | --- |
| `swissGraphite` *(Default)* | Swiss Graphite | Braun / Dieter Rams precision | `#14171C` / `#F4F5F7` | `#FF4400`, `#1B365D`, `#0D7A7E`, `#E2A832`, `#5C85B8`, `#8792A0` |
| `warmBauhaus` | Warm Bauhaus | Tactile alabaster & espresso | `#1C1917` / `#F6F4EF` | `#FF4400`, `#1B4958`, `#356B5B`, `#E5AE3C`, `#6B8BA4`, `#968E84` |
| `obsidianMonolith` | Obsidian Monolith | Architectural monochrome | `#111215` / `#F3F4F6` | `#FF4400`, `#1F242D`, `#2E5C7A`, `#626B7A`, `#98A1B0`, `#C7CDD6` |
| `nordicTitanium` | Nordic Titanium | Scandinavian fjord slate | `#131E26` / `#F2F6F8` | `#FF4400`, `#134659`, `#2D7D9A`, `#E3AD3E`, `#4E7EA3`, `#8798A4` |
| `cobaltTelemetry` | Cobalt Telemetry | High-contrast telemetry | `#0F172A` / `#F1F5F9` | `#FF4400`, `#1E3A8A`, `#0E7490`, `#EAB308`, `#60A5FA`, `#8290A3` |

## 2. Defeating Grey-Box Card Fatigue

The single most common AI presentation flaw is repeating identical rounded grey boxes with colored top borders on slide after slide. Visual reviews immediately penalize this as "generic template fatigue".

**The cure**: Let whitespace and 0.75 pt hairlines do the structural work, and vary the visual archetype across every adjacent slide.

| Instead of... | Use... | `deck_kit.js` Helper |
| --- | --- | --- |
| 4 boxed stat cards | Open horizontal KPI strip with vertical hairlines | `addKpiStrip()` |
| 2x2 grid of grey rectangles | Open 2x2 hairline crosshair matrix on white canvas | `addHairlineMatrix()` |
| Stacked boxed callouts | Badge-led signal rows separated by subtle horizontal rules | `addSignalRows()` |
| Bulleted action list with inline dates | Numbered action rows with a dedicated right-hand timing pill column | `addActionRows()` |
| Numbered process boxes | Horizontal milestone track with phase nodes and highlighted surge window | `addTimeline()` |
| All-white deck from Slide 2 to 12 | Dark cover + occasional dark section/emphasis slide for visual pacing | `COVER_DARK`, `SECTION_DARK`, `CONTENT_DARK` |

**No-repeat layout rule**: Never use the exact same layout archetype on two consecutive slides. Reserve filled cards (`addCard`) for true focal moments (at most 1 to 2 slides in a 10-slide deck), and give cards subtle borders (`#DCE0E6`) or whisper shadows (`opacity: 0.06`), never thick dark outlines.

## 3. Typography & Spatial Hierarchy

- **Cross-platform QA-safe fonts**: Stick to `Arial`, `Calibri`, `Cambria`, `Georgia`, `Times New Roman`, or `Courier New`. Avoid `Aptos`, `Segoe UI`, `Inter`, or custom web fonts unless they are installed on the Linux rendering host; otherwise LibreOffice substitutes a wider font and breaks text wrapping.
- **Consistent scale** (16:9 wide canvas, 13.333 x 7.5 in):
  - Cover title: 34 to 42 pt bold
  - Slide kicker / section tag: 9.5 to 10.5 pt uppercase bold, wide tracking (`charSpacing: 1.5`)
  - Slide assertion title: 20 to 23 pt bold, explicit left alignment, max 2 lines
  - Big KPI numeral: 28 to 36 pt bold
  - Section / card heading: 13 to 15 pt bold
  - Body text & table cells: 11 to 13 pt regular (never below 9.5 pt for body copy)
  - Source footer & slide number: 8.5 to 9.5 pt muted slate
- **Whitespace floor**: Keep outer margins at least 0.50 to 0.55 in left/right, leave breathing room between header rule and body (`>= 0.15 in`), and keep at least 30% open canvas on every slide.
- **No accidental breaks**: Use non-breaking hyphens (`\u2011`, `deck.NBH`) inside key codes and hyphenated terms (`Tier‑1`, `Cross‑Region`, `Q1‑Q2`) so LibreOffice and PowerPoint never orphan a prefix across lines.

## 4. Charts & Tables That Read in 3 Seconds

### Native Charts (`addCleanChart`)
- Use native OOXML charts (never flattened screenshots of plots) so numbers remain editable in PowerPoint.
- Show direct data labels on bars/columns (`showValue: true`) and hide the redundant numeric value axis (`valAxisHidden: true`) plus gridlines unless precision lookup matters.
- Use Prussian Navy (`#1B365D`) or Architectural Slate (`#8792A0`) for baseline series and `#FF4400` (`accent1`) strictly for the focal highlight series or forecast via `focusSeries: "last"`.
- Keep chart legends inline or top-positioned with generous non-overlapping spacing; when labeling custom legend chips manually, keep >= 0.25 in horizontal gap between bounding boxes.

### Executive Tables (`addStyledTable`)
- Keep tables under 5 columns and 7 rows; split or summarize larger datasets.
- Dark `dk1` (`#14171C`) header band with crisp white bold labels, subtle alternating row tint (`lt2` `#F4F5F7`), thin `0.5 pt` borders (`#DCE0E6`), right-aligned numeric columns, and left-aligned text columns.
- Highlight one key total or priority row rather than coloring every cell.

## 5. Lessons Learned From Real Visual QA Overhauls

Across iterative visual review loops on multi-slide executive briefs, the biggest visual quality gains consistently came from five concrete fixes:
1. **Explicit left-aligned titles via `addText`** instead of relying on master text placeholders (eliminated unexpected vertical/horizontal centering quirks).
2. **Replacing repetitive tinted grey cards** with open hairline KPI strips, crosshair matrices, and pill-led signal rows.
3. **Separating action text from timing pills** into a dedicated right-hand column (eliminating badge-on-text collisions).
4. **Adding explicit header rules and section pills** consistently across content slides so the eye immediately anchors at the same coordinates.
5. **Tightening dense copy by 15% to 20%** wherever vertical box fill exceeded 85%, preventing clipped final lines in LibreOffice PDF exports.
