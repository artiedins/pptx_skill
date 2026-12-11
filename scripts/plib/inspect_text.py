import re
import zipfile
from pathlib import Path

import defusedxml.ElementTree as ET
from pptx import Presentation

NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"

PLACEHOLDER_PATTERNS = [
    ("lorem", re.compile(r"\blorem\s+ipsum\b", re.I)),
    ("tbd", re.compile(r"\b(?:TBD|TBC|TODO|FIXME)\b")),
    ("xxxx", re.compile(r"\bX{3,}\b")),
    ("bracket_placeholder", re.compile(r"\[(?:insert|add|your|placeholder|tbd|date|name|title)[^\]]*\]", re.I)),
    ("click_to", re.compile(r"\bclick\s+to\s+(?:add|edit)\b", re.I)),
    ("sample_text", re.compile(r"\b(?:sample\s+text|subtitle\s+here|title\s+here|your\s+text\s+here)\b", re.I)),
]


def emu_to_in(emu):
    if emu is None:
        return 0.0
    return round(float(emu) / 914400.0, 3)


def read_theme_info(pptx_path):
    info = {
        "name": None,
        "colors": {},
        "major_font": None,
        "minor_font": None,
    }
    try:
        with zipfile.ZipFile(pptx_path, "r") as zf:
            theme_names = [n for n in zf.namelist() if n.startswith("ppt/theme/theme") and n.endswith(".xml")]
            if not theme_names:
                return info
            theme_names.sort()
            root = ET.fromstring(zf.read(theme_names[0]))
    except Exception:
        return info

    info["name"] = root.attrib.get("name")
    clr_scheme = root.find(f".//{{{NS_A}}}clrScheme")
    if clr_scheme is not None:
        for child in clr_scheme:
            slot = child.tag.split("}")[-1]
            srgb = child.find(f"{{{NS_A}}}srgbClr")
            sys_clr = child.find(f"{{{NS_A}}}sysClr")
            if srgb is not None and "val" in srgb.attrib:
                info["colors"][slot] = "#" + srgb.attrib["val"].upper()
            elif sys_clr is not None:
                val = sys_clr.attrib.get("lastClr") or sys_clr.attrib.get("val")
                if val:
                    info["colors"][slot] = "#" + val.upper() if len(val) == 6 else val

    font_scheme = root.find(f".//{{{NS_A}}}fontScheme")
    if font_scheme is not None:
        maj = font_scheme.find(f"{{{NS_A}}}majorFont/{{{NS_A}}}latin")
        min_f = font_scheme.find(f"{{{NS_A}}}minorFont/{{{NS_A}}}latin")
        if maj is not None:
            info["major_font"] = maj.attrib.get("typeface")
        if min_f is not None:
            info["minor_font"] = min_f.attrib.get("typeface")

    return info


def get_shape_alt_text(shape):
    elem = shape._element
    for tag in ("nvSpPr", "nvPicPr", "nvGraphicFramePr", "nvGrpSpPr", "nvCxnSpPr"):
        nv = elem.find(f"{{{NS_P}}}{tag}")
        if nv is not None:
            cnv = nv.find(f"{{{NS_P}}}cNvPr")
            if cnv is not None:
                return (cnv.attrib.get("descr") or "").strip()
    return ""


def iter_all_shapes(shapes):
    for shape in shapes:
        yield shape
        if hasattr(shape, "shapes"):
            for child in iter_all_shapes(shape.shapes):
                yield child


def extract_slide_title(slide):
    if slide.shapes.title is not None and slide.shapes.title.has_text_frame:
        txt = " ".join(slide.shapes.title.text_frame.text.split())
        if txt:
            return txt

    def best_in_zone(max_top, min_pt):
        best_text = ""
        best_score = -1.0
        for shape in iter_all_shapes(slide.shapes):
            if not getattr(shape, "has_text_frame", False):
                continue
            top_in = emu_to_in(shape.top)
            if top_in > max_top:
                continue
            raw = " ".join(shape.text_frame.text.split())
            if not raw or len(raw) < 3:
                continue
            max_pt = 0.0
            for p in shape.text_frame.paragraphs:
                if p.font.size is not None:
                    max_pt = max(max_pt, p.font.size.pt)
                for r in p.runs:
                    if r.font.size is not None:
                        max_pt = max(max_pt, r.font.size.pt)
            if max_pt < min_pt:
                continue
            score = max_pt - top_in * 2.0
            if score > best_score:
                best_score = score
                best_text = raw
        return best_text

    # Prefer the top header zone so body KPI numbers never beat the real slide title.
    return best_in_zone(1.35, 15.0) or best_in_zone(6.5, 18.0)


def extract_chart_summary(shape):
    try:
        chart = shape.chart
    except Exception:
        return None
    title = ""
    try:
        if chart.has_title and chart.chart_title.has_text_frame:
            title = " ".join(chart.chart_title.text_frame.text.split())
    except Exception:
        title = ""

    series_rows = []
    try:
        for plot in chart.plots:
            cats = []
            try:
                cats = [str(c) for c in plot.categories]
            except Exception:
                cats = []
            for s in plot.series:
                vals = []
                try:
                    vals = [v for v in s.values]
                except Exception:
                    vals = []
                series_rows.append(
                    {
                        "name": str(s.name or ""),
                        "categories": cats,
                        "values": vals,
                    }
                )
    except Exception:
        pass

    return {
        "title": title,
        "chart_type": str(getattr(chart, "chart_type", "")),
        "series": series_rows,
    }


def get_notes_text(slide):
    try:
        if not slide.has_notes_slide:
            return ""
        tf = slide.notes_slide.notes_text_frame
        if tf is None:
            return ""
        return tf.text.strip()
    except Exception:
        return ""


def inspect_deck(pptx_path):
    path = Path(pptx_path)
    prs = Presentation(str(path))
    w_in = emu_to_in(prs.slide_width)
    h_in = emu_to_in(prs.slide_height)
    ratio = round(w_in / h_in, 3) if h_in else 0.0

    layouts = []
    for mi, master in enumerate(prs.slide_masters):
        for li, layout in enumerate(master.slide_layouts):
            layouts.append(
                {
                    "master_index": mi,
                    "layout_index": li,
                    "name": layout.name,
                }
            )

    slides_info = []
    for idx, slide in enumerate(prs.slides, 1):
        shapes = list(iter_all_shapes(slide.shapes))
        text_shapes = 0
        tables = 0
        charts = 0
        pictures = 0
        words = 0
        for sh in shapes:
            if getattr(sh, "has_table", False):
                tables += 1
                for row in sh.table.rows:
                    for cell in row.cells:
                        words += len(cell.text.split())
            elif getattr(sh, "has_chart", False):
                charts += 1
            elif getattr(sh, "shape_type", None) == 13:
                pictures += 1
            elif getattr(sh, "has_text_frame", False):
                txt = sh.text_frame.text.strip()
                if txt:
                    text_shapes += 1
                    words += len(txt.split())
        notes = get_notes_text(slide)
        slides_info.append(
            {
                "slide": idx,
                "layout": slide.slide_layout.name if slide.slide_layout else "",
                "title": extract_slide_title(slide),
                "shape_count": len(shapes),
                "text_shapes": text_shapes,
                "tables": tables,
                "charts": charts,
                "pictures": pictures,
                "word_count": words,
                "has_notes": bool(notes),
                "notes_words": len(notes.split()) if notes else 0,
            }
        )

    return {
        "file": str(path),
        "slide_count": len(prs.slides),
        "width_in": w_in,
        "height_in": h_in,
        "aspect_ratio": ratio,
        "theme": read_theme_info(path),
        "layouts": layouts,
        "slides": slides_info,
    }


def format_inspect_text(data):
    lines = [
        f"File: {data['file']}",
        f"Canvas: {data['width_in']} x {data['height_in']} in (aspect {data['aspect_ratio']})",
        f"Slides: {data['slide_count']}",
    ]
    theme = data.get("theme") or {}
    if theme.get("name") or theme.get("major_font") or theme.get("minor_font"):
        lines.append(f"Theme: {theme.get('name') or 'unnamed'} | " f"fonts: major={theme.get('major_font') or '?'}, minor={theme.get('minor_font') or '?'}")
    if theme.get("colors"):
        pairs = [f"{k}={v}" for k, v in list(theme["colors"].items())[:8]]
        lines.append("Palette: " + ", ".join(pairs))

    layout_names = [l["name"] for l in data.get("layouts", [])]
    if layout_names:
        lines.append("Layouts: " + ", ".join(layout_names))

    lines.append("")
    lines.append("Slides:")
    for s in data["slides"]:
        title = s["title"] or "(no title detected)"
        if len(title) > 78:
            title = title[:75] + "..."
        extras = []
        if s["charts"]:
            extras.append(f"{s['charts']} chart")
        if s["tables"]:
            extras.append(f"{s['tables']} table")
        if s["pictures"]:
            extras.append(f"{s['pictures']} pic")
        extras.append("notes" if s["has_notes"] else "no-notes")
        extra_str = ", ".join(extras)
        lines.append(f"  {s['slide']:02d}. [{s['layout']}] {title} ({s['word_count']}w; {extra_str})")
    return "\n".join(lines)


def scan_placeholders_in_text(slide_num, text, source_label):
    hits = []
    for kind, pattern in PLACEHOLDER_PATTERNS:
        for m in pattern.finditer(text):
            hits.append(
                {
                    "slide": slide_num,
                    "kind": kind,
                    "match": m.group(0),
                    "source": source_label,
                }
            )
    return hits


def extract_text_markdown(pptx_path, check_placeholders=False):
    prs = Presentation(str(pptx_path))
    out = []
    placeholders = []

    for idx, slide in enumerate(prs.slides, 1):
        title = extract_slide_title(slide)
        header = f"## Slide {idx}: {title}" if title else f"## Slide {idx}"
        out.append(header)

        shapes = list(iter_all_shapes(slide.shapes))
        # Sort top-to-bottom, then left-to-right for natural reading order.
        shapes.sort(key=lambda s: (round(emu_to_in(getattr(s, "top", 0)), 1), emu_to_in(getattr(s, "left", 0))))

        for sh in shapes:
            if getattr(sh, "has_table", False):
                rows = []
                for row in sh.table.rows:
                    cells = [" ".join(c.text.split()).replace("|", "\\|") for c in row.cells]
                    rows.append(cells)
                if rows:
                    out.append("")
                    out.append("| " + " | ".join(rows[0]) + " |")
                    out.append("| " + " | ".join(["---"] * len(rows[0])) + " |")
                    for r in rows[1:]:
                        out.append("| " + " | ".join(r) + " |")
                    if check_placeholders:
                        flat = " ".join(" ".join(r) for r in rows)
                        placeholders.extend(scan_placeholders_in_text(idx, flat, "table"))
            elif getattr(sh, "has_chart", False):
                summary = extract_chart_summary(sh)
                if summary:
                    c_title = summary["title"] or "(untitled chart)"
                    out.append(f"[Chart: {c_title}]")
                    for s in summary["series"]:
                        pairs = []
                        for ci, val in enumerate(s["values"]):
                            cat = s["categories"][ci] if ci < len(s["categories"]) else str(ci)
                            pairs.append(f"{cat}={val}")
                        out.append(f"  - {s['name'] or 'Series'}: " + ", ".join(pairs))
                    if check_placeholders:
                        placeholders.extend(scan_placeholders_in_text(idx, c_title, "chart"))
            elif getattr(sh, "shape_type", None) == 13:
                alt = get_shape_alt_text(sh)
                if alt:
                    out.append(f"[Image alt: {alt}]")
            elif getattr(sh, "has_text_frame", False):
                paras = []
                for p in sh.text_frame.paragraphs:
                    txt = " ".join(p.text.split())
                    if txt:
                        paras.append(txt)
                if paras:
                    block = "\n".join(paras)
                    out.append(block)
                    if check_placeholders:
                        placeholders.extend(scan_placeholders_in_text(idx, block, sh.name or "text"))

        notes = get_notes_text(slide)
        if notes:
            out.append("")
            out.append(f"> Notes: {notes}")
            if check_placeholders:
                placeholders.extend(scan_placeholders_in_text(idx, notes, "notes"))
        out.append("")

    return "\n".join(out).rstrip() + "\n", placeholders
