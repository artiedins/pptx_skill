# pptxgenjs & OOXML Gotchas

`pptxgenjs` is fast and produces native PowerPoint files, but it has sharp edges that silently corrupt OOXML or distort rendered slides if left unguarded. `deck_kit.js` and `apply_theme.js` guard against every issue below automatically; keep this list handy whenever writing custom `pptxgenjs` calls.

## 1. Never Prefix Hex Colors With `#`
- **Bug**: Passing `color: "#14171C"` writes `<a:srgbClr val="#14171C"/>`, which violates ISO/IEC 29500 XSD and causes PowerPoint to show a repair dialog on open.
- **Fix**: Always pass 6-character uppercase hex without `#` (e.g. `"14171C"`), or pass through `kit.hex(color)` / `deck.C.*`. `apply_theme.js` scans the generated deck and throws on any invalid `<a:srgbClr>` value.

## 2. Never Reuse Shadow Option Objects
- **Bug**: `pptxgenjs` mutates the `shadow` object in place (converting points to EMU internally). Reusing one `const SHADOW = { ... }` across two shapes causes the second shape to receive astronomically large EMU values, producing blown-out black smears or invalid XML.
- **Fix**: Always create a fresh shadow object per shape using `kit.makeShadow(...)`.

## 3. Never Pass Negative Shadow Offsets
- **Bug**: Negative `offset` (e.g. `offset: -2`) emits negative `dist` attributes in `<a:outerShdw>`, which fails OOXML schema validation.
- **Fix**: Keep `offset >= 0` and cast upward using `angle: 270`. `kit.makeShadow` throws if `offset < 0`.

## 4. Escape `&` in Presentation Metadata (`pres.company`, `pres.title`)
- **Bug**: `pptxgenjs` interpolates `pres.company` into `docProps/app.xml` without XML-escaping `&`, breaking XML parsing when a company name contains `&` (e.g. `"Research & Development"`).
- **Fix**: Escape `&` as `&amp;` (handled automatically in `createDeck`).

## 5. Chart `<c:crossesAt val="autoZero"/>` Schema Error
- **Bug**: `pptxgenjs` emits `<c:crossesAt val="autoZero"/>` on several chart axes instead of the valid OOXML element `<c:crosses val="autoZero"/>`. XSD validation fails and older PowerPoint builds complain.
- **Fix**: `apply_theme.js` (and `pptx_tool.py theme`) automatically rewrites `<c:crossesAt val="autoZero"/>` to `<c:crosses val="autoZero"/>` in every `ppt/charts/chart*.xml`.

## 6. Real Theme Colors Require Post-Processing `theme1.xml`
- **Bug**: `pres.theme` in `pptxgenjs` only sets font names (`headFontFace`, `bodyFontFace`); it leaves PowerPoint's default Office blue color palette inside `ppt/theme/theme1.xml`. Using `pres.SchemeColor.accent1` without updating `theme1.xml` renders default Office blue instead of your palette!
- **Fix**: Always run `applyTheme()` (automatic in `deck.save(outPath)`) or `pptx_tool.py theme deck.pptx theme.json` so `clrScheme` holds your actual 12 OOXML color slots.

## 7. Do Not Pass Explicit `fontFace` When Using Theme Fonts
- **Bug**: Hardcoding `fontFace: "Arial"` on every text box breaks PowerPoint's live theme-font switching.
- **Fix**: Let text inherit from `pres.theme`, or use `"+mj-lt"` (major/heading font) and `"+mn-lt"` (minor/body font) inside charts and master styles.

## 8. Explicit `addText` Beats Master Placeholders for Precision Headers
- **Bug**: Relying on `pptxgenjs` slide-master placeholders can produce inconsistent left/vertical alignment between PowerPoint and LibreOffice when titles wrap to two lines.
- **Fix**: `deck_kit.js`'s `addContentSlide()` renders the section kicker, left-aligned assertion title, header rule, section pill, and footer explicitly with deterministic coordinates.

## 9. Bullet Lists: Never Double-Bullet
- **Bug**: Combining `bullet: true` (which inserts OOXML `<a:buChar>`) with text that already starts with `"• "` or `"- "` produces ugly double bullets (`• • Item`).
- **Fix**: Pass plain strings to `addBulletList()` (which strips accidental prefixes) or set `bullet: true` on clean text only. `pptx_tool.py audit` flags `DOUBLE_BULLET` as an `ERROR`.

## 10. Non-Breaking Hyphens & Smart Line Wrapping
- **Bug**: LibreOffice aggressively wraps after standard ASCII hyphens (`Cross-Region`, `Tier-1`, `Q1-Q2`), stranding single words or numbers on a new line.
- **Fix**: Use `\u2011` (`kit.NBH`) inside key hyphenated terms and `\u2013` (`kit.ENDASH`) for numeric ranges.

## 11. Rounded Rectangles + Edge Accent Bars
- **Bug**: Placing a sharp rectangular vertical accent bar on the left edge of a `roundRect` card leaves tiny protruding corners outside the rounded radius.
- **Fix**: Use crisp square-corner cards (`rect`) with a clean left or top accent bar, or inset rounded cards without edge bars.

## 12. Valid `prstDash` Values & ZIP Folder Entries
- **Bug**: Only standard OOXML dash presets (`solid`, `dot`, `dash`, `lgDash`, `dashDot`, `lgDashDot`, `lgDashDotDot`, `sysDash`, `sysDot`, `sysDashDot`, `sysDashDotDot`) are valid; passing `"dashed"` or `"dotted"` fails XSD validation. Also, ZIP archives containing explicit directory entries (`ppt/`, `ppt/slides/`) can trigger validator warnings.
- **Fix**: `apply_theme.js` checks `<a:prstDash>` values and strips folder ZIP entries when writing the final `.pptx`.
