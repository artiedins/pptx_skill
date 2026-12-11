import os
import re
from dataclasses import dataclass
from pathlib import Path

from PIL import ImageFont
from pptx import Presentation

from plib.inspect_text import (
    NS_A,
    emu_to_in,
    extract_slide_title,
    get_notes_text,
    get_shape_alt_text,
    iter_all_shapes,
    read_theme_info,
    scan_placeholders_in_text,
)

DPI = 96.0

SAFE_FONTS = {
    "arial",
    "helvetica",
    "calibri",
    "cambria",
    "georgia",
    "times new roman",
    "courier new",
    "consolas",
    "dejavu sans",
    "dejavu serif",
    "dejavu sans mono",
    "liberation sans",
    "liberation serif",
    "liberation mono",
    "carlito",
    "caladea",
    "noto sans",
    "noto serif",
    "verdana",
    "tahoma",
    "trebuchet ms",
    "+mj-lt",
    "+mn-lt",
    "+mj-ea",
    "+mn-ea",
    "+mj-cs",
    "+mn-cs",
}

ABBREV_END_RE = re.compile(r"(?:\.\.\.|U\.S\.|U\.K\.|Inc\.|Corp\.|Ltd\.|Co\.|Jr\.|Sr\.|Dr\.|vs\.|etc\.)$")
LITERAL_BULLET_RE = re.compile(r"^\s*(?:[\u2022\u25AA\u25B8\u25CF\u25E6\u2023]|-\s+|\*\s+)")

FONT_FILE_CANDIDATES = {
    "sans": {
        (False, False): [
            "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
            "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        ],
        (True, False): [
            "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf",
            "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
        ],
        (False, True): [
            "/usr/share/fonts/truetype/liberation/LiberationSans-Italic.ttf",
            "/usr/share/fonts/truetype/dejavu/DejaVuSans-Oblique.ttf",
        ],
        (True, True): [
            "/usr/share/fonts/truetype/liberation/LiberationSans-BoldItalic.ttf",
            "/usr/share/fonts/truetype/dejavu/DejaVuSans-BoldOblique.ttf",
        ],
    },
    "serif": {
        (False, False): [
            "/usr/share/fonts/truetype/liberation/LiberationSerif-Regular.ttf",
            "/usr/share/fonts/truetype/dejavu/DejaVuSerif.ttf",
        ],
        (True, False): [
            "/usr/share/fonts/truetype/liberation/LiberationSerif-Bold.ttf",
            "/usr/share/fonts/truetype/dejavu/DejaVuSerif-Bold.ttf",
        ],
        (False, True): [
            "/usr/share/fonts/truetype/liberation/LiberationSerif-Italic.ttf",
            "/usr/share/fonts/truetype/dejavu/DejaVuSerif-Italic.ttf",
        ],
        (True, True): [
            "/usr/share/fonts/truetype/liberation/LiberationSerif-BoldItalic.ttf",
            "/usr/share/fonts/truetype/dejavu/DejaVuSerif-BoldItalic.ttf",
        ],
    },
    "mono": {
        (False, False): [
            "/usr/share/fonts/truetype/liberation/LiberationMono-Regular.ttf",
            "/usr/share/fonts/truetype/dejavu/DejaVuSansMono.ttf",
        ],
        (True, False): [
            "/usr/share/fonts/truetype/liberation/LiberationMono-Bold.ttf",
            "/usr/share/fonts/truetype/dejavu/DejaVuSansMono-Bold.ttf",
        ],
        (False, True): [
            "/usr/share/fonts/truetype/liberation/LiberationMono-Italic.ttf",
            "/usr/share/fonts/truetype/dejavu/DejaVuSansMono-Oblique.ttf",
        ],
        (True, True): [
            "/usr/share/fonts/truetype/liberation/LiberationMono-BoldItalic.ttf",
            "/usr/share/fonts/truetype/dejavu/DejaVuSansMono-BoldOblique.ttf",
        ],
    },
}

_FONT_CACHE = {}


@dataclass
class AuditConfig:
    margin_warn_in: float = 0.25
    oob_tol_in: float = 0.06
    overflow_warn_ratio: float = 1.12
    overflow_err_ratio: float = 1.25
    overflow_warn_in: float = 0.08
    overflow_err_in: float = 0.20
    min_body_pt: float = 9.5
    min_footer_pt: float = 7.5
    overlap_min_area_sqin: float = 0.05
    overlap_min_dim_in: float = 0.08


def _font_family_bucket(font_name):
    low = (font_name or "").lower()
    if any(k in low for k in ("courier", "consolas", "mono", "menlo", "fira code")):
        return "mono"
    if any(k in low for k in ("times", "georgia", "cambria", "caladea", "serif", "garamond")):
        return "serif"
    return "sans"


def _load_font(font_name, pt_size, bold=False, italic=False):
    px = max(6, int(round(pt_size * DPI / 72.0)))
    bucket = _font_family_bucket(font_name)
    key = (bucket, bool(bold), bool(italic), px)
    if key in _FONT_CACHE:
        return _FONT_CACHE[key]
    candidates = FONT_FILE_CANDIDATES[bucket][(bool(bold), bool(italic))]
    loaded = None
    for path in candidates:
        if os.path.exists(path):
            try:
                loaded = ImageFont.truetype(path, px)
                break
            except Exception:
                continue
    if loaded is None:
        loaded = ImageFont.load_default()
    _FONT_CACHE[key] = loaded
    return loaded


def _resolve_font_name(raw_name, theme_info):
    if not raw_name:
        return theme_info.get("minor_font") or "Arial"
    low = raw_name.strip().lower()
    if low == "+mj-lt":
        return theme_info.get("major_font") or "Arial"
    if low == "+mn-lt":
        return theme_info.get("minor_font") or "Arial"
    return raw_name.strip()


def _paragraph_has_ooxml_bullet(para):
    ppr = para._p.find(f"{{{NS_A}}}pPr")
    if ppr is None:
        return False
    if ppr.find(f"{{{NS_A}}}buNone") is not None:
        return False
    return ppr.find(f"{{{NS_A}}}buChar") is not None or ppr.find(f"{{{NS_A}}}buAutoNum") is not None


def _measure_text_px(font, text):
    if hasattr(font, "getlength"):
        return float(font.getlength(text))
    bbox = font.getbbox(text)
    return float(bbox[2] - bbox[0])


def _wrap_line_count(text, max_px, font):
    if max_px <= 12.0:
        return 1, False
    total_lines = 0
    long_word_clip = False
    for raw_line in text.split("\n"):
        words = raw_line.split()
        if not words:
            total_lines += 1
            continue
        lines = 1
        cur = words[0]
        if _measure_text_px(font, cur) > max_px * 1.12:
            long_word_clip = True
        for w in words[1:]:
            if _measure_text_px(font, w) > max_px * 1.12:
                long_word_clip = True
            cand = cur + " " + w
            if _measure_text_px(font, cand) <= max_px:
                cur = cand
            else:
                lines += 1
                cur = w
        total_lines += lines
    return total_lines, long_word_clip


def _estimate_text_height_in(shape, theme_info):
    tf = shape.text_frame
    w_in = emu_to_in(shape.width)
    h_in = emu_to_in(shape.height)
    ml = emu_to_in(tf.margin_left) if tf.margin_left is not None else 0.1
    mr = emu_to_in(tf.margin_right) if tf.margin_right is not None else 0.1
    mt = emu_to_in(tf.margin_top) if tf.margin_top is not None else 0.05
    mb = emu_to_in(tf.margin_bottom) if tf.margin_bottom is not None else 0.05

    avail_w_in = max(0.05, w_in - ml - mr)
    avail_h_in = max(0.05, h_in - mt - mb)
    avail_w_px = avail_w_in * DPI

    total_pt = 0.0
    any_long_word = False
    for para in tf.paragraphs:
        text = para.text
        if not text.strip():
            total_pt += 8.0
            continue

        # Split runs across explicit line breaks so mixed-size runs (e.g. 30pt value + 11pt label)
        # use each line's own font size instead of inflating every line to the paragraph max.
        line_groups = [[]]
        if para.runs:
            for r in para.runs:
                r_pt = r.font.size.pt if r.font.size is not None else (para.font.size.pt if para.font.size is not None else 14.0)
                r_bold = bool(r.font.bold) if r.font.bold is not None else bool(para.font.bold)
                r_italic = bool(r.font.italic) if r.font.italic is not None else bool(para.font.italic)
                r_fname = _resolve_font_name(r.font.name or para.font.name, theme_info)
                parts = (r.text or "").split("\n")
                for pi, part in enumerate(parts):
                    if pi > 0:
                        line_groups.append([])
                    if part:
                        line_groups[-1].append((part, r_pt, r_bold, r_italic, r_fname))
        else:
            p_pt = para.font.size.pt if para.font.size is not None else 14.0
            p_bold = bool(para.font.bold)
            p_italic = bool(para.font.italic)
            p_fname = _resolve_font_name(para.font.name, theme_info)
            for pi, part in enumerate(text.split("\n")):
                if pi > 0:
                    line_groups.append([])
                if part:
                    line_groups[-1].append((part, p_pt, p_bold, p_italic, p_fname))

        indent_px = 14.0 if _paragraph_has_ooxml_bullet(para) else 0.0
        ls = para.line_spacing
        sb = para.space_before.pt if para.space_before is not None else 0.0
        sa = para.space_after.pt if para.space_after is not None else 0.0
        total_pt += sb + sa

        for grp in line_groups:
            if not grp:
                total_pt += 8.0
                continue
            grp_text = "".join(item[0] for item in grp)
            pt = max(item[1] for item in grp)
            bold = any(item[2] for item in grp)
            italic = any(item[3] for item in grp)
            fname = grp[0][4]
            font = _load_font(fname, pt, bold=bold, italic=italic)
            n_lines, clipped = _wrap_line_count(grp_text, max(12.0, avail_w_px - indent_px), font)
            if clipped:
                any_long_word = True
            if ls is None:
                line_pt = pt * 1.18
            elif isinstance(ls, (int, float)) and ls <= 5.0:
                line_pt = pt * max(1.0, float(ls))
            else:
                try:
                    line_pt = float(ls.pt)
                except Exception:
                    line_pt = pt * 1.18
            total_pt += n_lines * line_pt

    est_h_in = total_pt / 72.0
    return est_h_in, avail_h_in, any_long_word


def _box_intersection(a, b):
    x1 = max(a[0], b[0])
    y1 = max(a[1], b[1])
    x2 = min(a[2], b[2])
    y2 = min(a[3], b[3])
    if x2 <= x1 or y2 <= y1:
        return 0.0, 0.0, 0.0
    w = x2 - x1
    h = y2 - y1
    return w * h, w, h


def _contains(outer, inner, tol=0.05):
    return outer[0] - tol <= inner[0] and outer[1] - tol <= inner[1] and outer[2] + tol >= inner[2] and outer[3] + tol >= inner[3]


def audit_deck(pptx_path, cfg=None):
    cfg = cfg or AuditConfig()
    prs = Presentation(str(pptx_path))
    theme_info = read_theme_info(pptx_path)
    slide_w = emu_to_in(prs.slide_width)
    slide_h = emu_to_in(prs.slide_height)
    slide_area = slide_w * slide_h

    findings = []

    def add_finding(slide_num, severity, code, message, shape_name=""):
        findings.append(
            {
                "slide": slide_num,
                "severity": severity,
                "code": code,
                "shape": shape_name,
                "message": message,
            }
        )

    # Check theme fonts themselves.
    for slot in ("major_font", "minor_font"):
        tf_name = theme_info.get(slot)
        if tf_name and tf_name.lower() not in SAFE_FONTS:
            add_finding(
                0,
                "WARN",
                "UNSAFE_THEME_FONT",
                f"Theme {slot} '{tf_name}' is not in the LibreOffice/PowerPoint safe font list.",
            )

    for idx, slide in enumerate(prs.slides, 1):
        title = extract_slide_title(slide)
        if title and title.endswith(".") and not ABBREV_END_RE.search(title):
            add_finding(
                idx,
                "WARN",
                "TITLE_TRAILING_PERIOD",
                f"Slide title ends with a period: '{title[:60]}'",
            )

        notes = get_notes_text(slide)
        if idx > 1 and not notes:
            add_finding(idx, "INFO", "MISSING_NOTES", "Slide has no speaker notes.")

        fg_boxes = []
        reported_fonts = set()

        for shape in iter_all_shapes(slide.shapes):
            sname = getattr(shape, "name", "") or "shape"
            left = emu_to_in(getattr(shape, "left", 0))
            top = emu_to_in(getattr(shape, "top", 0))
            w = emu_to_in(getattr(shape, "width", 0))
            h = emu_to_in(getattr(shape, "height", 0))
            right = left + w
            bottom = top + h
            area = w * h
            is_bg_like = area >= 0.72 * slide_area
            is_thin_line = w < 0.10 or h < 0.10

            is_table = getattr(shape, "has_table", False)
            is_chart = getattr(shape, "has_chart", False)
            is_pic = getattr(shape, "shape_type", None) == 13
            has_text = getattr(shape, "has_text_frame", False)
            text_str = shape.text_frame.text.strip() if has_text else ""

            # Out-of-bounds check on foreground elements.
            if (is_table or is_chart or is_pic or text_str) and not is_bg_like:
                if left < -cfg.oob_tol_in or top < -cfg.oob_tol_in or right > slide_w + cfg.oob_tol_in or bottom > slide_h + cfg.oob_tol_in:
                    add_finding(
                        idx,
                        "ERROR",
                        "OUT_OF_BOUNDS",
                        f"Shape extends outside slide canvas ({left:.2f},{top:.2f})-({right:.2f},{bottom:.2f}) vs {slide_w:.2f}x{slide_h:.2f} in.",
                        sname,
                    )
                elif text_str and top < slide_h - 0.65:
                    if left < cfg.margin_warn_in or right > slide_w - cfg.margin_warn_in:
                        add_finding(
                            idx,
                            "WARN",
                            "TIGHT_MARGIN",
                            f"Text shape sits close to slide edge (x={left:.2f}..{right:.2f} in).",
                            sname,
                        )

            # Alt text check for charts and larger images (skip tiny icons <= 0.65 in).
            if is_chart or (is_pic and (w > 0.65 or h > 0.65)):
                if not get_shape_alt_text(shape):
                    kind = "Chart" if is_chart else "Image"
                    add_finding(idx, "INFO", "MISSING_ALT_TEXT", f"{kind} has no alt text (descr).", sname)

            # Foreground box collection for overlap checks.
            if (is_table or is_chart or is_pic or text_str) and not is_bg_like and not is_thin_line:
                fg_boxes.append(
                    {
                        "name": sname,
                        "kind": "table" if is_table else "chart" if is_chart else "pic" if is_pic else "text",
                        "rect": (left, top, right, bottom),
                        "preview": (text_str[:32] if text_str else sname),
                    }
                )

            # Text-specific checks.
            if has_text and text_str:
                # Placeholder check.
                for hit in scan_placeholders_in_text(idx, text_str, sname):
                    add_finding(
                        idx,
                        "ERROR",
                        "PLACEHOLDER_TEXT",
                        f"Placeholder token '{hit['match']}' ({hit['kind']}) found in text.",
                        sname,
                    )

                # Font safety, size floor, and double bullets.
                is_footer_zone = top >= slide_h - 0.65
                is_short_badge = len(text_str) <= 28 and "\n" not in text_str and text_str == text_str.upper()
                min_pt_floor = cfg.min_footer_pt if is_footer_zone else (8.5 if is_short_badge else cfg.min_body_pt)
                min_seen_pt = None

                for para in shape.text_frame.paragraphs:
                    ptext = para.text
                    if _paragraph_has_ooxml_bullet(para) and LITERAL_BULLET_RE.match(ptext):
                        add_finding(
                            idx,
                            "ERROR",
                            "DOUBLE_BULLET",
                            f"Paragraph has OOXML bullet AND literal bullet prefix: '{ptext[:45]}'",
                            sname,
                        )

                    for font_obj in [para.font] + [r.font for r in para.runs if r.text.strip()]:
                        if font_obj.name:
                            resolved = _resolve_font_name(font_obj.name, theme_info)
                            if resolved.lower() not in SAFE_FONTS and resolved not in reported_fonts:
                                reported_fonts.add(resolved)
                                add_finding(
                                    idx,
                                    "WARN",
                                    "UNSAFE_FONT",
                                    f"Font '{resolved}' is not in the cross-platform safe font list.",
                                    sname,
                                )
                        if font_obj.size is not None:
                            pt = font_obj.size.pt
                            if min_seen_pt is None or pt < min_seen_pt:
                                min_seen_pt = pt

                if min_seen_pt is not None and min_seen_pt < min_pt_floor:
                    add_finding(
                        idx,
                        "WARN",
                        "SMALL_FONT",
                        f"Text uses {min_seen_pt:.1f}pt (below {min_pt_floor:.1f}pt floor): '{text_str[:40]}'",
                        sname,
                    )

                # Text overflow estimation (skip rotated shapes).
                rot = getattr(shape, "rotation", 0.0) or 0.0
                if abs(rot) < 1.0 and w >= 0.35 and h >= 0.15:
                    est_h, avail_h, long_word = _estimate_text_height_in(shape, theme_info)
                    delta = est_h - avail_h
                    ratio = est_h / avail_h if avail_h > 0 else 1.0
                    if ratio >= cfg.overflow_err_ratio and delta >= cfg.overflow_err_in:
                        add_finding(
                            idx,
                            "ERROR",
                            "TEXT_OVERFLOW",
                            f"Estimated text height {est_h:.2f} in exceeds box {avail_h:.2f} in (+{delta:.2f} in): '{text_str[:45]}'",
                            sname,
                        )
                    elif ratio >= cfg.overflow_warn_ratio and delta >= cfg.overflow_warn_in:
                        add_finding(
                            idx,
                            "WARN",
                            "TEXT_TIGHT",
                            f"Estimated text height {est_h:.2f} in is tight for box {avail_h:.2f} in (+{delta:.2f} in): '{text_str[:45]}'",
                            sname,
                        )
                    if long_word and len(text_str) > 12:
                        add_finding(
                            idx,
                            "WARN",
                            "WIDE_TOKEN",
                            f"Unbroken token may overflow box width ({w:.2f} in): '{text_str[:45]}'",
                            sname,
                        )

            # Table cell placeholder scan.
            if is_table:
                flat = " ".join(c.text for row in shape.table.rows for c in row.cells)
                for hit in scan_placeholders_in_text(idx, flat, sname):
                    add_finding(
                        idx,
                        "ERROR",
                        "PLACEHOLDER_TEXT",
                        f"Placeholder token '{hit['match']}' ({hit['kind']}) found in table.",
                        sname,
                    )

        # Pairwise foreground overlap check.
        for i in range(len(fg_boxes)):
            a = fg_boxes[i]
            for j in range(i + 1, len(fg_boxes)):
                b = fg_boxes[j]
                if _contains(a["rect"], b["rect"]) or _contains(b["rect"], a["rect"]):
                    continue
                inter_area, iw, ih = _box_intersection(a["rect"], b["rect"])
                if inter_area >= cfg.overlap_min_area_sqin and iw >= cfg.overlap_min_dim_in and ih >= cfg.overlap_min_dim_in:
                    add_finding(
                        idx,
                        "ERROR",
                        "SHAPE_OVERLAP",
                        f"Foreground overlap ({iw:.2f}x{ih:.2f} in) between '{a['preview']}' and '{b['preview']}'.",
                        f"{a['name']} <-> {b['name']}",
                    )

    counts = {"ERROR": 0, "WARN": 0, "INFO": 0}
    for f in findings:
        counts[f["severity"]] = counts.get(f["severity"], 0) + 1

    return {
        "file": str(pptx_path),
        "slide_count": len(prs.slides),
        "counts": counts,
        "passed": counts["ERROR"] == 0,
        "findings": findings,
    }


def format_audit_report(report, include_info=False):
    c = report["counts"]
    status = "PASS" if report["passed"] else "FAIL"
    lines = [
        f"Audit {status}: {report['file']} ({report['slide_count']} slides)",
        f"Summary: {c['ERROR']} errors, {c['WARN']} warnings, {c['INFO']} info",
    ]
    shown = [f for f in report["findings"] if include_info or f["severity"] != "INFO"]
    if not shown:
        lines.append("No errors or warnings found.")
        return "\n".join(lines)

    lines.append("")
    for f in shown:
        loc = f"Slide {f['slide']:02d}" if f["slide"] else "Deck    "
        lines.append(f"  [{f['severity']:5s}] {loc} {f['code']}: {f['message']}")
    return "\n".join(lines)
