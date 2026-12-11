# Visual QA Workflow (LibreOffice + vision_skill)

Deterministic checks (`validate` + `audit`) catch XML schema errors, text overflow, and bounding-box collisions offline in seconds. Visual QA catches everything pixel-level: visual hierarchy, contrast feel, alignment rhythm, chart label crowding, and repetitive card fatigue.

## 1. Rendering Slides to Images

Run:
```bash
python3 skills/pptx_skill/scripts/pptx_tool.py render deck.pptx -o /tmp/pptx_renders --montage --dpi 150
```
This exports `deck.pdf` via LibreOffice (using `scripts/office/soffice.py`, which isolates a temporary user profile, strips external hyperlinks before drawing, and applies an `AF_UNIX` socket `LD_PRELOAD` shim automatically inside sandboxed Linux environments), converts every page to PNG via `pdftoppm`, and stitches a labeled `montage.png` contact sheet.

### Portable LibreOffice Setup (When `soffice` Is Not Installed Globally)

On Linux hosts without root `apt install libreoffice`, you can run LibreOffice completely in userspace using the official portable AppImage (works even without FUSE by extracting once):
```bash
mkdir -p ~/.local/share/pptx_skill/libreoffice
cd ~/.local/share/pptx_skill/libreoffice
# Download LibreOffice Fresh Basic AppImage from https://appimages.libreitalia.org/
chmod +x LibreOffice-*.AppImage
./LibreOffice-*.AppImage --appimage-extract
# Verify extracted binary:
./squashfs-root/opt/libreoffice*/program/soffice --version
```
`pptx_tool.py` and `scripts/office/soffice.py` automatically discover:
1. `--soffice /path/to/soffice`
2. `PPTX_SOFFICE=/path/to/soffice`
3. `soffice` / `libreoffice` on `PATH`
4. `~/.local/share/pptx_skill/libreoffice/squashfs-root/opt/*/program/soffice` and `/tmp/lo/...`

Check discovery anytime with `python3 skills/pptx_skill/scripts/pptx_tool.py status`.

## 2. Two-Tier Visual Review With `vision_skill`

Always review at TWO levels so you catch both micro-defects (one clipped line on Slide 7) and macro-defects (four consecutive slides with identical layouts):

### Tier A: Per-Slide Strict Rubric (JSON Batch)
- Model: fast, sharp vision model (default `openai/gpt-5.4-mini`).
- Evaluates every individual slide PNG on a strict 1-to-10 rubric covering clipping/overflow, overlap, contrast, visual hierarchy, whitespace, and executive craft.
- Outputs structured JSON (`score`, `verdict`, `issues[]`, `strengths[]`) so you can sort worst slides first and track score progression across iterations.

### Tier B: Cross-Model Deck Montage Audit
- Model: second-opinion model (default `anthropic/claude-sonnet-4.6`) inspecting the single labeled `montage.png` contact sheet.
- Catches deck-wide issues that per-slide calls miss: consecutive duplicate templates, grey-box card fatigue, inconsistent header/footer rhythm, and palette drift.

### Running Both via `pptx_tool.py review`

Prepare specs only (zero API spend, inspects exact prompts and commands):
```bash
python3 skills/pptx_skill/scripts/pptx_tool.py review deck.pptx -o /tmp/pptx_review --slides-dir /tmp/pptx_renders
```

Execute end-to-end with a strict spend cap:
```bash
python3 skills/pptx_skill/scripts/pptx_tool.py review deck.pptx -o /tmp/pptx_review --slides-dir /tmp/pptx_renders --max-spend 0.50 --run
```

## 3. Iteration Target & Stopping Criteria

1. Fix all `high` severity issues and any clipping, overlap, or contrast defects first.
2. Address deck-level structural feedback from the montage review (layout variety, card de-cluttering, spacing).
3. Re-run `validate`, `audit`, `render --montage`, and re-check modified slides (plus the updated montage).
4. Ship when:
   - `pptx_tool.py validate` passes cleanly.
   - `pptx_tool.py audit` reports 0 errors.
   - Every slide scores >= 8.0/10 visually (target average >= 8.5/10) with zero clipping or overlap.
   - If a specific chart or dense table looks ambiguous at 150 DPI, crop that region (`vision.py prep`) and inspect the crop directly before signing off.
