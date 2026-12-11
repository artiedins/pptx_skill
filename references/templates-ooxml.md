# Editing Existing Templates & OOXML Packages

When a user supplies a branded `.pptx` template or an existing presentation to update, preserve their slide masters, layouts, custom fonts, and theme XML instead of rebuilding from scratch.

If you want to **adapt** a raw corporate template (`official.pptx` / `official.potx`) into a pruned, Swiss Graphite (`#FF4400`) `template.pptx` while preserving approved footers and chosen layouts, start with `references/official-templates.md` (`pptx_tool.py template-inspect` -> `template-adapt`). Use this guide when directly editing slides inside an existing deck or your adapted `template.pptx`.

## 1. Inspect First

Always inspect the deck's structure, layouts, text, and theme before unpacking:
```bash
python3 skills/pptx_skill/scripts/pptx_tool.py inspect template.pptx
python3 skills/pptx_skill/scripts/pptx_tool.py text template.pptx
```
A clean neutral 16:9 starter template is bundled at `assets/neutral-template.pptx` if you want a minimal OOXML base.

## 2. The Safe Unpack -> Edit -> Clean -> Pack Loop

```bash
# 1. Extract and pretty-print all XML parts safely (guards against zip-slip)
python3 skills/pptx_skill/scripts/pptx_tool.py unpack template.pptx /tmp/pptx_work

# 2. Duplicate an existing slide or instantiate a slide layout with full bookkeeping
python3 skills/pptx_skill/scripts/pptx_tool.py add-slide /tmp/pptx_work slide2.xml --after slide2.xml
# Or instantiate a blank layout:
python3 skills/pptx_skill/scripts/pptx_tool.py add-slide /tmp/pptx_work slideLayout3.xml

# 3. Edit ppt/slides/slideN.xml (and reorder <p:sldId> entries in ppt/presentation.xml if needed)
# Use defusedxml.minidom in a small Python script rather than brittle regex replacements.

# 4. Remove any deleted/orphaned slides, unreferenced media, rels, and content types
python3 skills/pptx_skill/scripts/pptx_tool.py clean /tmp/pptx_work

# 5. Compact formatting whitespace, rezip cleanly, and validate against the original baseline
python3 skills/pptx_skill/scripts/pptx_tool.py pack /tmp/pptx_work edited.pptx --validate --original template.pptx

# 6. Run offline geometry audit & placeholder scan
python3 skills/pptx_skill/scripts/pptx_tool.py audit edited.pptx
python3 skills/pptx_skill/scripts/pptx_tool.py text edited.pptx --check-placeholders
```

## 3. Why `add-slide` and `clean` Matter

Manually copying `slide2.xml` to `slide9.xml` without package bookkeeping breaks PowerPoint:
- `add-slide` registers the new slide in `[Content_Types].xml`, allocates a unique `rId` in `ppt/_rels/presentation.xml.rels`, inserts a fresh `<p:sldId id="..." r:id="..."/>` in `ppt/presentation.xml`, updates slide counts in `docProps/app.xml`, and strips shared `notesSlide` relationships so two slides do not corrupt each other's speaker notes.
- Note: `add-slide` warns if a duplicated slide references a chart, SmartArt diagram, or embedded OLE object, because those parts cannot be blindly shared across two slides without duplicating the underlying chart/embedding XML too.
- `clean` deletes slides removed from `<p:sldIdLst>` along with orphaned `.rels`, unreferenced media/charts/notes, and stale `[Content_Types].xml` overrides.

## 4. Safe XML Editing Rules

- **Use `defusedxml.minidom`**, never raw regexes on nested `<p:txBody>` structures.
- **Preserve formatting runs**: Replace text inside existing `<a:t>` elements rather than wiping `<a:rPr>` run properties, so template typography, colors, and sizes stay intact.
- **Keep `xml:space="preserve"`** on any `<a:t>` with leading or trailing spaces (important when multiple runs form one sentence).
- **Never delete required empty siblings** like `<p:nvSpPr>` or `<a:endParaRPr>`.
- **Keep `<p:notesMasterIdLst>` directly after `<p:sldIdLst>`** in `ppt/presentation.xml`; moving it can trigger PowerPoint's shared-master-theme open error (checked by `validate`).
- **Always validate with `--original template.pptx`**: That baseline mode distinguishes pre-existing quirks in a third-party corporate template from new schema errors introduced by your edits.
