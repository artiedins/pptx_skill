#!/usr/bin/env python3
import argparse
import json
import subprocess
import sys
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent
SKILL_ROOT = SCRIPT_DIR.parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from plib.audit import audit_deck, format_audit_report
from plib.inspect_text import extract_text_markdown, format_inspect_text, inspect_deck
from plib.package_ops import (
    apply_theme_cli,
    check_status,
    format_palettes_text,
    format_status,
    load_color_system,
    pack_pptx,
    unpack_pptx,
)
from plib.render_review import build_montage, prepare_review, render_deck
from plib.template_ops import (
    adapt_template,
    build_default_plan,
    build_layout_preview_deck,
    format_template_report,
    investigate_template,
    resolve_official_template_path,
)


def _run_office_script(script_name, extra_args):
    script = SCRIPT_DIR / "office" / script_name
    cmd = [sys.executable, str(script)] + list(extra_args)
    res = subprocess.run(cmd)
    return res.returncode


def cmd_status(args):
    st = check_status(SKILL_ROOT)
    if args.json:
        print(json.dumps(st, indent=2))
    else:
        print(format_status(st))
    return 0


def cmd_inspect(args):
    data = inspect_deck(args.deck)
    if args.json:
        print(json.dumps(data, indent=2))
    else:
        print(format_inspect_text(data))
    return 0


def cmd_text(args):
    md, placeholders = extract_text_markdown(args.deck, check_placeholders=args.check_placeholders)
    print(md, end="")
    if args.check_placeholders:
        if placeholders:
            print("\nPlaceholder hits:", file=sys.stderr)
            for p in placeholders:
                print(f"  Slide {p['slide']:02d} [{p['kind']}] ({p['source']}): {p['match']}", file=sys.stderr)
            return 1
        print("Placeholder scan: clean (0 hits).", file=sys.stderr)
    return 0


def cmd_audit(args):
    report = audit_deck(args.deck)
    if args.json:
        print(json.dumps(report, indent=2))
    else:
        print(format_audit_report(report, include_info=args.verbose))
    if args.strict and (report["counts"]["ERROR"] > 0 or report["counts"]["WARN"] > 0):
        return 1
    return 0 if report["passed"] else 1


def cmd_validate(args):
    extra = [args.target]
    if args.original:
        extra += ["--original", args.original]
    if args.auto_repair:
        extra.append("--auto-repair")
    return _run_office_script("validate.py", extra)


def cmd_palettes(args):
    cs = load_color_system(SKILL_ROOT)
    if args.json:
        print(json.dumps(cs, indent=2))
    else:
        print(format_palettes_text(cs))
    return 0


def cmd_theme(args):
    res = apply_theme_cli(SKILL_ROOT, args.deck, args.theme_json, args.out)
    print(f"Applied theme via {res['backend']} -> {res['output']}")
    return 0


def cmd_unpack(args):
    res = unpack_pptx(args.deck, args.out_dir, pretty=not args.no_pretty)
    print(f"Unpacked {args.deck} -> {res['dest']} ({res['xml_pretty_printed']} XML parts pretty-printed)")
    return 0


def cmd_pack(args):
    out = pack_pptx(args.src_dir, args.out_pptx, compact=not args.no_compact)
    print(f"Packed {args.src_dir} -> {out}")
    if args.validate:
        extra = [out]
        if args.original:
            extra += ["--original", args.original]
        return _run_office_script("validate.py", extra)
    return 0


def cmd_add_slide(args):
    extra = [args.target, args.source]
    if args.after:
        extra += ["--after", args.after]
    if args.out:
        extra += ["-o", args.out]
    return _run_office_script("add_slide.py", extra)


def cmd_clean(args):
    return _run_office_script("clean.py", [args.unpacked_dir])


def cmd_render(args):
    if args.montage_only:
        imgs = sorted(Path(args.deck).glob("*.png")) + sorted(Path(args.deck).glob("*.jpg"))
        imgs = [p for p in imgs if "montage" not in p.name.lower()]
        out_img = Path(args.out) if Path(args.out).suffix else Path(args.out) / "montage.png"
        mpath = build_montage(imgs, out_img, cols=args.cols)
        print(f"Wrote montage: {mpath}")
        return 0
    res = render_deck(
        args.deck,
        args.out,
        dpi=args.dpi,
        fmt=args.format,
        montage=args.montage,
        cols=args.cols,
        soffice_bin=args.soffice,
    )
    print(f"Rendered {len(res['slides'])} slides -> {args.out}")
    if res["montage"]:
        print(f"Montage: {res['montage']}")
    return 0


def cmd_review(args):
    meta = prepare_review(
        SKILL_ROOT,
        args.deck,
        args.out,
        slides_dir=args.slides_dir,
        model=args.model,
        montage_model=args.montage_model,
        max_spend=args.max_spend,
        dpi=args.dpi,
        cols=args.cols,
        soffice_bin=args.soffice,
        execute=args.run,
    )
    print(json.dumps(meta, indent=2))
    return 0


def cmd_template_inspect(args):
    official = resolve_official_template_path(SKILL_ROOT, args.official)
    dossier = investigate_template(official, target_palette=args.palette, skill_root=SKILL_ROOT)
    if args.save_dossier:
        dp = Path(args.save_dossier)
        dp.parent.mkdir(parents=True, exist_ok=True)
        dp.write_text(json.dumps(dossier, indent=2) + "\n", encoding="utf-8")
        print(f"Saved dossier -> {dp}", file=sys.stderr)
    if args.init_plan is not None:
        plan = build_default_plan(dossier, palette_name=args.palette, skill_root=SKILL_ROOT)
        plan_path = SKILL_ROOT / "template_plan.json" if args.init_plan == "__default__" else Path(args.init_plan)
        plan_path.parent.mkdir(parents=True, exist_ok=True)
        plan_path.write_text(json.dumps(plan, indent=2) + "\n", encoding="utf-8")
        print(f"Wrote editable starter plan -> {plan_path}", file=sys.stderr)
    if args.json:
        print(json.dumps(dossier, indent=2))
    else:
        print(format_template_report(dossier))
    return 0


def _resolve_layout_ref(ref_str, layouts):
    low = str(ref_str).strip().lower()
    for l in layouts:
        if l["file"].lower() == low or l["name"].lower() == low:
            return l
    raise ValueError(f"Layout {ref_str!r} not found in official template. Available: {[l['file'] + ':' + l['name'] for l in layouts]}")


def cmd_template_adapt(args):
    official = resolve_official_template_path(SKILL_ROOT, args.official)
    out_path = Path(args.out) if args.out else (SKILL_ROOT / "template.pptx")
    profile_out = Path(args.profile) if args.profile else out_path.with_name(f"{out_path.stem}_profile.json")
    export_dir = None
    if args.export_assets is not None:
        export_dir = out_path.with_name("template_assets") if args.export_assets == "__default__" else Path(args.export_assets)

    dossier = investigate_template(official, target_palette=args.palette or "default", skill_root=SKILL_ROOT)
    if args.plan:
        plan = json.loads(Path(args.plan).read_text(encoding="utf-8"))
    else:
        plan = build_default_plan(dossier, palette_name=args.palette or "default", skill_root=SKILL_ROOT)

    if args.palette:
        plan["palette"] = args.palette
    if args.fonts:
        plan["fonts"] = args.fonts
    if args.remap:
        plan.setdefault("color_adaptation", {})["mode"] = args.remap
    if args.preserve_color:
        pres = list(plan.setdefault("color_adaptation", {}).get("preserve_colors") or [])
        for c in args.preserve_color:
            cleaned = c.lstrip("#").upper()
            if cleaned not in pres:
                pres.append(cleaned)
        plan["color_adaptation"]["preserve_colors"] = pres

    if args.keep_roles:
        wanted_roles = [r.strip() for r in args.keep_roles.split(",") if r.strip()]
        picked = []
        seen = set()
        for role in wanted_roles:
            for l in dossier["layouts"]:
                if l["suggested_role"] == role and l["file"] not in seen:
                    picked.append({"file": l["file"], "role": role, "name": l["name"]})
                    seen.add(l["file"])
        plan["keep_layouts"] = picked
        plan["prune_unlisted_layouts"] = True

    if args.keep_layout:
        existing = {(e if isinstance(e, str) else e.get("file")) for e in (plan.get("keep_layouts") or [])}
        # When caller explicitly passes --keep-layout without --plan, use those exact layouts.
        if not args.plan and not args.keep_roles:
            plan["keep_layouts"] = []
            existing = set()
        for ref in args.keep_layout:
            lay = _resolve_layout_ref(ref, dossier["layouts"])
            if lay["file"] not in existing:
                plan["keep_layouts"].append({"file": lay["file"], "role": lay["suggested_role"], "name": lay["name"]})
                existing.add(lay["file"])
        plan["prune_unlisted_layouts"] = True

    if args.drop_layout:
        drop_files = {_resolve_layout_ref(ref, dossier["layouts"])["file"] for ref in args.drop_layout}
        plan["keep_layouts"] = [e for e in (plan.get("keep_layouts") or []) if (e if isinstance(e, str) else e.get("file")) not in drop_files]
        plan["prune_unlisted_layouts"] = True

    if args.keep_all_layouts:
        plan["prune_unlisted_layouts"] = False

    if args.keep_slides is not None:
        raw_ks = args.keep_slides.strip().lower()
        if raw_ks == "none" or raw_ks == "":
            plan["keep_slides"] = []
        elif raw_ks == "all":
            plan["keep_slides"] = list(range(1, dossier["slide_count"] + 1))
        else:
            plan["keep_slides"] = [int(x.strip()) for x in raw_ks.split(",") if x.strip()]

    if args.no_starter_slides:
        plan["create_starter_slides"] = False
    elif args.starter_slides:
        plan["create_starter_slides"] = True

    if args.footer:
        f_cfg = plan.setdefault("footers", {})
        f_cfg["canonical_footer"] = args.footer
        req = list(f_cfg.get("required_statements") or [])
        if args.footer not in req:
            req.insert(0, args.footer)
        f_cfg["required_statements"] = req

    if args.stamp_footer_on:
        f_cfg = plan.setdefault("footers", {})
        f_cfg["stamp_missing_on_roles"] = [r.strip() for r in args.stamp_footer_on.split(",") if r.strip()]

    res = adapt_template(
        official,
        out_path,
        plan=plan,
        skill_root=SKILL_ROOT,
        profile_out=profile_out,
        export_assets_dir=export_dir,
        validate=not args.no_validate,
    )
    if args.json:
        print(json.dumps(res, indent=2))
    else:
        prof = res["profile"]
        summ = prof["adaptation_summary"]
        ver = prof["approved_footers"]["verification"]
        print(f"Adapted template -> {res['output']}")
        print(f"Profile JSON     -> {res['profile_path']}")
        print(f"Palette          : {prof['theme']['name']} ({prof['palette_key']}) | " f"Fonts: {prof['theme']['headFontFace']} / {prof['theme']['bodyFontFace']}")
        print(
            f"Layouts          : {summ['layouts_before']} -> {summ['layouts_after']} | "
            f"Slides: {summ['slides_before']} -> {summ['slides_after']} | "
            f"Hardcoded colors remapped: {summ['hardcoded_colors_remapped']}"
        )
        print(f"Approved footers : {'PASS' if ver['passed'] else 'MISSING'} " f"({len(ver['verified'])} verified, {len(ver['missing'])} missing)")
        if ver["missing"]:
            for m in ver["missing"]:
                print(f"  ! Missing required footer statement: {m}")
        if summ["xsd_validated"] is not None:
            print(f"OOXML validation : {'PASS' if summ['xsd_validated'] else 'FAIL'}")
        if export_dir:
            print(f"Brand assets     : {len(prof['brand_assets'])} exported to {export_dir}")
    ver = res["profile"]["approved_footers"]["verification"]
    xsd = res["profile"]["adaptation_summary"]["xsd_validated"]
    if (xsd is False) or (not ver["passed"]):
        return 1
    return 0


def cmd_template_preview(args):
    official = resolve_official_template_path(SKILL_ROOT, args.official)
    out_path = Path(args.out) if args.out else official.with_name(f"{official.stem}_layout_preview.pptx")
    res = build_layout_preview_deck(official, out_path)
    print(f"Wrote layout preview ({res['layouts_previewed']} layouts) -> {res['output']}")
    return 0


def build_parser():
    p = argparse.ArgumentParser(prog="pptx_tool.py", description="Unified PPTX inspect, audit, validate, theme, render, review, and OOXML package CLI")
    sub = p.add_subparsers(dest="cmd", required=True)

    sp = sub.add_parser("status", help="Check Python, Node, LibreOffice, fonts, and vision_skill availability")
    sp.add_argument("--json", action="store_true")
    sp.set_defaults(func=cmd_status)

    sp = sub.add_parser("inspect", help="Inspect slide count, canvas, theme, layouts, and slide inventory")
    sp.add_argument("deck")
    sp.add_argument("--json", action="store_true")
    sp.set_defaults(func=cmd_inspect)

    sp = sub.add_parser("text", help="Extract slide text, tables, charts, alt-text, and speaker notes as Markdown")
    sp.add_argument("deck")
    sp.add_argument("--check-placeholders", action="store_true")
    sp.set_defaults(func=cmd_text)

    sp = sub.add_parser("audit", help="Run offline geometry, typography, overflow, overlap, and hygiene checks")
    sp.add_argument("deck")
    sp.add_argument("--json", action="store_true")
    sp.add_argument("--verbose", action="store_true", help="Include INFO findings")
    sp.add_argument("--strict", action="store_true", help="Exit non-zero on warnings as well as errors")
    sp.set_defaults(func=cmd_audit)

    sp = sub.add_parser("validate", help="Run full ISO/IEC 29500 OOXML XSD and relationship validation")
    sp.add_argument("target", help=".pptx file or unpacked directory")
    sp.add_argument("--original", help="Original .pptx baseline for edit validation")
    sp.add_argument("--auto-repair", action="store_true")
    sp.set_defaults(func=cmd_validate)

    sp = sub.add_parser("palettes", help="List the #FF4400 color system, default palette, and 6-color cycles (CC)")
    sp.add_argument("--json", action="store_true")
    sp.set_defaults(func=cmd_palettes)

    sp = sub.add_parser("theme", help="Inject real OOXML clrScheme and fontScheme from JSON or a built-in palette")
    sp.add_argument("deck")
    sp.add_argument("theme_json", nargs="?", default="default", help="Theme JSON path or palette name (default: swissGraphite)")
    sp.add_argument("-o", "--out", help="Output path (defaults to in-place)")
    sp.set_defaults(func=cmd_theme)

    sp = sub.add_parser("unpack", help="Safely unpack a .pptx and pretty-print XML parts for editing")
    sp.add_argument("deck")
    sp.add_argument("out_dir")
    sp.add_argument("--no-pretty", action="store_true")
    sp.set_defaults(func=cmd_unpack)

    sp = sub.add_parser("pack", help="Compact XML and rezip an unpacked directory into a .pptx")
    sp.add_argument("src_dir")
    sp.add_argument("out_pptx")
    sp.add_argument("--no-compact", action="store_true")
    sp.add_argument("--validate", action="store_true")
    sp.add_argument("--original", help="Original .pptx baseline when --validate is set")
    sp.set_defaults(func=cmd_pack)

    sp = sub.add_parser("add-slide", help="Duplicate a slide or instantiate a layout with clean OOXML bookkeeping")
    sp.add_argument("target", help="Unpacked directory or .pptx file")
    sp.add_argument("source", help="slideN.xml or slideLayoutN.xml")
    sp.add_argument("--after", help="Insert after slideN.xml")
    sp.add_argument("-o", "--out", help="Output .pptx when target is a .pptx file")
    sp.set_defaults(func=cmd_add_slide)

    sp = sub.add_parser("clean", help="Remove orphaned slides, media, rels, and content-types from unpacked dir")
    sp.add_argument("unpacked_dir")
    sp.set_defaults(func=cmd_clean)

    sp = sub.add_parser("render", help="Render slides to images via LibreOffice + pdftoppm and optional montage")
    sp.add_argument("deck", help=".pptx file (or image folder when --montage-only is set)")
    sp.add_argument("-o", "--out", required=True, help="Output directory (or montage file path with --montage-only)")
    sp.add_argument("--dpi", type=int, default=150)
    sp.add_argument("--format", choices=["png", "jpg"], default="png")
    sp.add_argument("--montage", action="store_true")
    sp.add_argument("--montage-only", action="store_true")
    sp.add_argument("--cols", type=int, default=4)
    sp.add_argument("--soffice", help="Path to soffice binary or AppImage")
    sp.set_defaults(func=cmd_render)

    sp = sub.add_parser("review", help="Prepare (or run) a vision_skill visual QA batch and montage audit")
    sp.add_argument("deck")
    sp.add_argument("-o", "--out", required=True)
    sp.add_argument("--slides-dir", help="Pre-rendered slide images directory")
    sp.add_argument("--model", default="openai/gpt-5.4-mini")
    sp.add_argument("--montage-model", default="anthropic/claude-sonnet-4.6")
    sp.add_argument("--max-spend", type=float, default=0.50)
    sp.add_argument("--dpi", type=int, default=150)
    sp.add_argument("--cols", type=int, default=4)
    sp.add_argument("--soffice", help="Path to soffice binary or AppImage")
    sp.add_argument("--run", action="store_true", help="Execute vision_skill calls instead of prepare-only")
    sp.set_defaults(func=cmd_review)

    sp = sub.add_parser(
        "template-inspect",
        help="Investigate an official corporate template (default: skills/pptx_skill/official.pptx) for layouts, approved footers, brand assets, fonts, and hardcoded colors",
    )
    sp.add_argument("official", nargs="?", default=None, help="Path to official .pptx/.potx (default: skills/pptx_skill/official.pptx)")
    sp.add_argument("--palette", default="default", help="Target palette for suggested color remapping (default: swissGraphite)")
    sp.add_argument("--json", action="store_true", help="Print full JSON dossier")
    sp.add_argument("--save-dossier", help="Write full JSON dossier to path")
    sp.add_argument("--init-plan", nargs="?", const="__default__", default=None, help="Write an editable starter plan JSON (default: skills/pptx_skill/template_plan.json)")
    sp.set_defaults(func=cmd_template_inspect)

    sp = sub.add_parser(
        "template-adapt",
        help="Adapt official.pptx into template.pptx + template_profile.json with kept layouts, preserved approved footers, and the chosen #FF4400 color system",
    )
    sp.add_argument("official", nargs="?", default=None, help="Path to official .pptx/.potx (default: skills/pptx_skill/official.pptx)")
    sp.add_argument("-o", "--out", default=None, help="Output template .pptx path (default: skills/pptx_skill/template.pptx)")
    sp.add_argument("--profile", default=None, help="Output profile JSON path (default: <out_stem>_profile.json)")
    sp.add_argument("--plan", default=None, help="Path to customized template_plan.json")
    sp.add_argument("--palette", default=None, help="Target palette name or theme JSON path (default: swissGraphite)")
    sp.add_argument("--fonts", choices=["keep", "palette"], default=None, help="Keep official fonts or apply palette fonts")
    sp.add_argument("--remap", choices=["theme-matched", "explicit", "theme-only"], default=None, help="Hardcoded <a:srgbClr> remapping strategy")
    sp.add_argument("--preserve-color", action="append", default=None, help="Hex color (e.g. CC1122) to leave untouched during remapping (repeatable)")
    sp.add_argument("--keep-roles", default=None, help="Comma-separated canonical roles to keep (e.g. cover,section,content,two_column,blank)")
    sp.add_argument("--keep-layout", action="append", default=None, help="Keep specific layout filename or name (repeatable)")
    sp.add_argument("--drop-layout", action="append", default=None, help="Drop specific layout filename or name (repeatable)")
    sp.add_argument("--keep-all-layouts", action="store_true", help="Do not prune unlisted layouts")
    sp.add_argument("--keep-slides", default=None, help="Keep official slides: 'none', 'all', or comma-separated 1-based indices (e.g. 1,12)")
    sp.add_argument("--starter-slides", action="store_true", help="Create one clean starter slide per kept layout")
    sp.add_argument("--no-starter-slides", action="store_true", help="Leave template.pptx with 0 slides (layouts only)")
    sp.add_argument("--footer", default=None, help="Canonical approved footer statement override")
    sp.add_argument("--stamp-footer-on", default=None, help="Comma-separated roles to stamp canonical footer onto if missing")
    sp.add_argument("--export-assets", nargs="?", const="__default__", default=None, help="Export master/layout brand logos to directory (default: <out_dir>/template_assets)")
    sp.add_argument("--no-validate", action="store_true", help="Skip ISO/IEC 29500 XSD validation")
    sp.add_argument("--json", action="store_true", help="Print full adaptation result JSON")
    sp.set_defaults(func=cmd_template_adapt)

    sp = sub.add_parser(
        "template-preview",
        help="Build a 1-slide-per-layout labeled preview deck from official.pptx for visual inspection",
    )
    sp.add_argument("official", nargs="?", default=None, help="Path to official .pptx/.potx (default: skills/pptx_skill/official.pptx)")
    sp.add_argument("-o", "--out", default=None, help="Output preview .pptx path")
    sp.set_defaults(func=cmd_template_preview)

    return p


def main():
    parser = build_parser()
    args = parser.parse_args()
    try:
        rc = args.func(args)
    except Exception as exc:
        print(f"Error: {exc}", file=sys.stderr)
        sys.exit(2)
    sys.exit(rc)


if __name__ == "__main__":
    main()
