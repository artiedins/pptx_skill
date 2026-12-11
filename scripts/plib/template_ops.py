import contextlib
import io
import json
import math
import posixpath
import re
import shutil
import sys
import tempfile
import zipfile
from dataclasses import asdict, dataclass, field
from pathlib import Path

from lxml import etree
from PIL import Image
from pptx import Presentation

_SCRIPTS_DIR = Path(__file__).resolve().parent.parent
_OFFICE_DIR = _SCRIPTS_DIR / "office"
for _p in (str(_SCRIPTS_DIR), str(_OFFICE_DIR)):
    if _p not in sys.path:
        sys.path.insert(0, _p)

from office.add_slide import create_slide_from_layout
from office.clean import clean_unused_files
from office.helpers import opc_target, rels_source_part, safe_extract
from office.validators import PPTXSchemaValidator
from plib.audit import SAFE_FONTS
from plib.inspect_text import emu_to_in
from plib.package_ops import (
    THEME_COLOR_ORDER,
    pack_pptx,
    resolve_palette_cfg,
)

NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
NS_CT = "http://schemas.openxmlformats.org/package/2006/content-types"
NS_EP = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"
NS_VT = "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"

SLIDE_LAYOUT_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout"
SLIDE_MASTER_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster"
SLIDE_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide"
THEME_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme"
IMAGE_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"

POTX_MAIN_CT = "application/vnd.openxmlformats-officedocument.presentationml.template.main+xml"
PPTX_MAIN_CT = "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"

HEX6_RE = re.compile(r"^[0-9A-Fa-f]{6}$")

COMPLIANCE_KEYWORDS = [
    ("proprietary", re.compile(r"\bproprietary\b", re.I)),
    ("confidential", re.compile(r"\bconfidential\b", re.I)),
    ("copyright", re.compile(r"(?:\u00a9|\bcopyright\b|\ball rights reserved\b)", re.I)),
    ("export_control", re.compile(r"\b(?:itar|ear|export[\s\-]+control|eccn|cui|fouo)\b", re.I)),
    ("distribution", re.compile(r"\b(?:distribution\s+statement|approved\s+for|public\s+release|unlimited\s+distribution)\b", re.I)),
    ("internal_only", re.compile(r"\b(?:internal\s+use|company\s+private|restricted|non[\s\-]?public|for\s+official\s+use)\b", re.I)),
    ("classification", re.compile(r"\b(?:unclassified|controlled\s+unclassified|sensitive\s+but\s+unclassified)\b", re.I)),
    ("legal", re.compile(r"\b(?:trade\s+secret|disclaimer|trademark|do\s+not\s+distribute|unauthorized\s+disclosure)\b", re.I)),
]

INSTRUCTIONAL_RE = re.compile(
    r"\b(?:how\s+to\s+use|template\s+(?:guide|instructions|overview)|color\s+palette|typography\s+guide|" r"brand\s+guidelines|using\s+this\s+template|sample\s+slide|icon\s+library|instructions)\b",
    re.I,
)

SAFE_XML_PARSER = etree.XMLParser(resolve_entities=False, no_network=True, remove_blank_text=False)

CANONICAL_ROLE_PRIORITY = [
    "cover",
    "section",
    "content",
    "two_column",
    "title_only",
    "blank",
    "closing",
]


@dataclass
class ColorAdaptationConfig:
    mode: str = "theme-matched"
    max_delta_e: float = 6.0
    explicit_map: dict = field(default_factory=dict)
    preserve_colors: list = field(default_factory=lambda: ["FFFFFF", "000000"])
    preserve_footer_colors: bool = False


def _parse_xml_bytes(data):
    return etree.fromstring(data, parser=SAFE_XML_PARSER)


def _parse_xml_file(path):
    return _parse_xml_bytes(Path(path).read_bytes())


def _write_xml_file(path, root):
    xml_bytes = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
    Path(path).write_bytes(xml_bytes)


def _norm_hex(val):
    s = str(val or "").strip().lstrip("#").upper()
    if not HEX6_RE.match(s):
        raise ValueError(f"Expected 6-digit hex color, got {val!r}")
    return s


def _hex_to_lab(hex_str):
    h = _norm_hex(hex_str)
    rgb = [int(h[i : i + 2], 16) / 255.0 for i in (0, 2, 4)]
    lin = [c / 12.92 if c <= 0.04045 else ((c + 0.055) / 1.055) ** 2.4 for c in rgb]
    x = (0.4124564 * lin[0] + 0.3575761 * lin[1] + 0.1804375 * lin[2]) / 0.95047
    y = (0.2126729 * lin[0] + 0.7151522 * lin[1] + 0.0721750 * lin[2]) / 1.00000
    z = (0.0193339 * lin[0] + 0.1191920 * lin[1] + 0.9503041 * lin[2]) / 1.08883

    def f(t):
        return t ** (1.0 / 3.0) if t > 0.008856 else (7.787 * t + 16.0 / 116.0)

    fx, fy, fz = f(x), f(y), f(z)
    return (116.0 * fy - 16.0, 500.0 * (fx - fy), 200.0 * (fy - fz))


def _delta_e(hex_a, hex_b):
    la, aa, ba = _hex_to_lab(hex_a)
    lb, ab, bb = _hex_to_lab(hex_b)
    return math.sqrt((la - lb) ** 2 + (aa - ab) ** 2 + (ba - bb) ** 2)


def _is_dark_hex(hex_str):
    l_star, _, _ = _hex_to_lab(hex_str)
    return l_star < 45.0


def resolve_official_template_path(skill_root, path=None):
    if path:
        p = Path(path)
        if not p.exists():
            raise FileNotFoundError(f"Template file not found: {p}")
        return p
    root = Path(skill_root)
    for name in ("official.pptx", "official.potx"):
        cand = root / name
        if cand.exists():
            return cand
    raise FileNotFoundError(f"No template path supplied and neither {root / 'official.pptx'} nor " f"{root / 'official.potx'} exists. Drop your official template there or pass a path.")


def _read_rels_map_from_zip(zf, rels_part, source_part):
    out = {}
    if rels_part not in zf.namelist():
        return out
    root = _parse_xml_bytes(zf.read(rels_part))
    for rel in root.findall(f"{{{NS_REL}}}Relationship"):
        rid = rel.attrib.get("Id", "")
        rtype = rel.attrib.get("Type", "")
        target = rel.attrib.get("Target", "")
        tmode = rel.attrib.get("TargetMode", "")
        resolved = opc_target(target, source_part, tmode)
        out[rid] = {"type": rtype, "target": target, "resolved": resolved}
    return out


def _rels_part_for(part_name):
    d, base = posixpath.split(part_name)
    return f"{d}/_rels/{base}.rels" if d else f"_rels/{base}.rels"


def _parse_theme_part(xml_bytes):
    root = _parse_xml_bytes(xml_bytes)
    info = {
        "name": root.attrib.get("name"),
        "colors": {},
        "major_font": None,
        "minor_font": None,
    }
    clr_scheme = root.find(f".//{{{NS_A}}}clrScheme")
    if clr_scheme is not None:
        for child in clr_scheme:
            slot = child.tag.split("}")[-1]
            srgb = child.find(f"{{{NS_A}}}srgbClr")
            sys_clr = child.find(f"{{{NS_A}}}sysClr")
            if srgb is not None and "val" in srgb.attrib:
                info["colors"][slot] = srgb.attrib["val"].upper()
            elif sys_clr is not None:
                val = sys_clr.attrib.get("lastClr") or sys_clr.attrib.get("val")
                if val and HEX6_RE.match(val):
                    info["colors"][slot] = val.upper()
    font_scheme = root.find(f".//{{{NS_A}}}fontScheme")
    if font_scheme is not None:
        maj = font_scheme.find(f"{{{NS_A}}}majorFont/{{{NS_A}}}latin")
        min_f = font_scheme.find(f"{{{NS_A}}}minorFont/{{{NS_A}}}latin")
        if maj is not None:
            info["major_font"] = maj.attrib.get("typeface")
        if min_f is not None:
            info["minor_font"] = min_f.attrib.get("typeface")
    return info


def _shape_bbox_in(sp_elem):
    sp_pr = sp_elem.find(f"{{{NS_P}}}spPr")
    if sp_pr is None:
        return None
    xfrm = sp_pr.find(f"{{{NS_A}}}xfrm")
    if xfrm is None:
        return None
    off = xfrm.find(f"{{{NS_A}}}off")
    ext = xfrm.find(f"{{{NS_A}}}ext")
    if off is None or ext is None:
        return None
    try:
        x = emu_to_in(int(off.attrib.get("x", 0)))
        y = emu_to_in(int(off.attrib.get("y", 0)))
        w = emu_to_in(int(ext.attrib.get("cx", 0)))
        h = emu_to_in(int(ext.attrib.get("cy", 0)))
        return {"x": x, "y": y, "w": w, "h": h}
    except ValueError:
        return None


def _shape_text_and_pt(sp_elem):
    tx_body = sp_elem.find(f"{{{NS_P}}}txBody")
    if tx_body is None:
        return "", None
    paras = []
    max_pt = None
    for p in tx_body.findall(f"{{{NS_A}}}p"):
        chunks = []
        for elem in p:
            tag = elem.tag.split("}")[-1]
            if tag == "r":
                rpr = elem.find(f"{{{NS_A}}}rPr")
                if rpr is not None and "sz" in rpr.attrib:
                    try:
                        pt = int(rpr.attrib["sz"]) / 100.0
                        max_pt = pt if max_pt is None else max(max_pt, pt)
                    except ValueError:
                        pass
                t = elem.find(f"{{{NS_A}}}t")
                if t is not None and t.text:
                    chunks.append(t.text)
            elif tag == "fld":
                t = elem.find(f"{{{NS_A}}}t")
                if t is not None and t.text:
                    chunks.append(t.text)
            elif tag == "br":
                chunks.append(" ")
        line = " ".join("".join(chunks).split())
        if line:
            paras.append(line)
    return " ".join(paras).strip(), max_pt


def _match_compliance_keywords(text):
    if not text:
        return []
    return [label for label, pat in COMPLIANCE_KEYWORDS if pat.search(text)]


def _is_bare_slide_number(text):
    s = (text or "").strip()
    return bool(re.fullmatch(r"(?:\d+|‹#›|<#>|#|\d+\s*/\s*\d+|null|footer|date)", s, re.I))


def _shape_is_footer_or_compliance(sp_elem, slide_h, source_scope="layout"):
    nv = sp_elem.find(f"{{{NS_P}}}nvSpPr")
    ph_type = None
    shape_name = ""
    if nv is not None:
        cnv = nv.find(f"{{{NS_P}}}cNvPr")
        if cnv is not None:
            shape_name = cnv.attrib.get("name", "")
        nvpr = nv.find(f"{{{NS_P}}}nvPr")
        if nvpr is not None:
            ph = nvpr.find(f"{{{NS_P}}}ph")
            if ph is not None:
                ph_type = ph.attrib.get("type", "body")

    text, max_pt = _shape_text_and_pt(sp_elem)
    bbox = _shape_bbox_in(sp_elem)
    kw = _match_compliance_keywords(text)
    bottom_threshold = 0.90 if source_scope == "slide" else 0.86
    in_bottom_band = bool(bbox and slide_h > 0 and bbox["y"] >= slide_h * bottom_threshold)
    in_top_banner = bool(bbox and slide_h > 0 and bbox["y"] <= slide_h * 0.09 and bbox["h"] <= 0.48 and (max_pt is None or max_pt <= 11.5))
    name_hint = bool(re.search(r"footer|disclaimer|legal|copyright|classif|marking|proprietary", shape_name, re.I))

    if ph_type == "ftr":
        clean_text = "" if _is_bare_slide_number(text) else text
        return True, {
            "text": clean_text,
            "shape_name": shape_name,
            "ph_type": ph_type,
            "bbox": bbox,
            "font_pt": max_pt,
            "is_compliance": bool(kw),
            "matched_keywords": kw,
            "zone": "footer_placeholder",
        }
    if ph_type in ("sldNum", "dt") and not kw:
        return False, None
    if not text or _is_bare_slide_number(text):
        return False, None
    if kw:
        zone = "top_banner" if in_top_banner else ("bottom_band" if in_bottom_band else "body_legal")
        return True, {
            "text": text,
            "shape_name": shape_name,
            "ph_type": ph_type,
            "bbox": bbox,
            "font_pt": max_pt,
            "is_compliance": True,
            "matched_keywords": kw,
            "zone": zone,
        }
    if name_hint:
        return True, {
            "text": text,
            "shape_name": shape_name,
            "ph_type": ph_type,
            "bbox": bbox,
            "font_pt": max_pt,
            "is_compliance": False,
            "matched_keywords": [],
            "zone": "bottom_band" if in_bottom_band else "named_footer",
        }
    min_len = 24 if source_scope == "slide" else 3
    max_footer_pt = 10.5 if source_scope == "slide" else 11.5
    if in_bottom_band and (max_pt is None or max_pt <= max_footer_pt) and min_len <= len(text) <= 220:
        return True, {
            "text": text,
            "shape_name": shape_name,
            "ph_type": ph_type,
            "bbox": bbox,
            "font_pt": max_pt,
            "is_compliance": False,
            "matched_keywords": [],
            "zone": "bottom_band",
        }
    return False, None


def _detect_background(root, theme_colors):
    csld = root.find(f"{{{NS_P}}}cSld")
    if csld is None:
        return {"tone": "inherited", "kind": "inherited", "hex": None}
    bg = csld.find(f"{{{NS_P}}}bg")
    if bg is None:
        return {"tone": "inherited", "kind": "inherited", "hex": None}
    bg_pr = bg.find(f"{{{NS_P}}}bgPr")
    if bg_pr is not None:
        if bg_pr.find(f"{{{NS_A}}}blipFill") is not None:
            return {"tone": "image", "kind": "image", "hex": None}
        solid = bg_pr.find(f"{{{NS_A}}}solidFill")
        if solid is not None:
            srgb = solid.find(f"{{{NS_A}}}srgbClr")
            if srgb is not None and "val" in srgb.attrib:
                hv = srgb.attrib["val"].upper()
                return {"tone": "dark" if _is_dark_hex(hv) else "light", "kind": "solid_srgb", "hex": "#" + hv}
            sch = solid.find(f"{{{NS_A}}}schemeClr")
            if sch is not None and "val" in sch.attrib:
                slot = sch.attrib["val"]
                mapped_slot = {"tx1": "dk1", "tx2": "dk2", "bg1": "lt1", "bg2": "lt2"}.get(slot, slot)
                hv = theme_colors.get(mapped_slot)
                if hv:
                    return {"tone": "dark" if _is_dark_hex(hv) else "light", "kind": f"scheme:{slot}", "hex": "#" + hv}
                return {"tone": "dark" if slot in ("dk1", "dk2", "tx1") else "light", "kind": f"scheme:{slot}", "hex": None}
        if bg_pr.find(f"{{{NS_A}}}gradFill") is not None:
            return {"tone": "gradient", "kind": "gradient", "hex": None}
    bg_ref = bg.find(f"{{{NS_P}}}bgRef")
    if bg_ref is not None:
        sch = bg_ref.find(f"{{{NS_A}}}schemeClr")
        srgb = bg_ref.find(f"{{{NS_A}}}srgbClr")
        if srgb is not None and "val" in srgb.attrib:
            hv = srgb.attrib["val"].upper()
            return {"tone": "dark" if _is_dark_hex(hv) else "light", "kind": "bgRef_srgb", "hex": "#" + hv}
        if sch is not None and "val" in sch.attrib:
            slot = sch.attrib["val"]
            mapped_slot = {"tx1": "dk1", "tx2": "dk2", "bg1": "lt1", "bg2": "lt2"}.get(slot, slot)
            hv = theme_colors.get(mapped_slot)
            if hv:
                return {"tone": "dark" if _is_dark_hex(hv) else "light", "kind": f"bgRef:{slot}", "hex": "#" + hv}
    return {"tone": "inherited", "kind": "other", "hex": None}


def _classify_zone(bbox, slide_w, slide_h):
    if not bbox or slide_w <= 0 or slide_h <= 0:
        return "unknown"
    cx = bbox["x"] + bbox["w"] / 2.0
    cy = bbox["y"] + bbox["h"] / 2.0
    if bbox["w"] >= slide_w * 0.75 and bbox["h"] >= slide_h * 0.75:
        return "full-bleed"
    horiz = "left" if cx < slide_w * 0.35 else ("right" if cx > slide_w * 0.65 else "center")
    vert = "top" if cy < slide_h * 0.25 else ("bottom" if cy > slide_h * 0.75 else "middle")
    return f"{vert}-{horiz}"


def _classify_layout_role(name, ooxml_type, placeholders):
    low = (name or "").lower()
    ot = (ooxml_type or "").lower()
    ph_types = [p["type"] for p in placeholders]
    body_count = sum(1 for t in ph_types if t in ("body", "obj", "chart", "tbl", "dgm", "media"))
    pic_count = sum(1 for t in ph_types if t == "pic")
    has_title = any(t in ("title", "ctrTitle") for t in ph_types)
    has_sub = "subTitle" in ph_types

    if any(k in low for k in ("thank", "closing", "end slide", "back cover", "legal", "disclaimer", "q&a", "questions")):
        return "closing"
    if ot == "title" or "ctrTitle" in ph_types or any(k in low for k in ("cover", "title slide", "front")):
        return "cover"
    if ot == "sechead" or any(k in low for k in ("section", "divider", "chapter", "breaker", "agenda")):
        return "section"
    if ot == "blank" or low == "blank" or (not has_title and body_count == 0 and pic_count == 0):
        return "blank"
    if ot == "titleonly" or (has_title and body_count == 0 and pic_count == 0 and not has_sub):
        return "title_only"
    if ot in ("twoobj", "txandtwoobj", "twoobjandtx") or any(k in low for k in ("two col", "two content", "2 col", "2-col", "split")):
        return "two_column"
    if ot == "twotxtwoobj" or "comparison" in low:
        return "comparison"
    if pic_count > 0 or any(k in low for k in ("picture", "photo", "image")):
        return "picture"
    if "caption" in low:
        return "caption"
    if has_title and body_count >= 2:
        return "two_column"
    if has_title and (body_count >= 1 or ot in ("obj", "tx")):
        return "content"
    return "other"


def _scan_part_srgb_colors(root):
    hits = []
    for elem in root.iter(f"{{{NS_A}}}srgbClr"):
        val = (elem.attrib.get("val") or "").upper()
        if not HEX6_RE.match(val):
            continue
        parent = elem.getparent()
        gp = parent.getparent() if parent is not None else None
        p_tag = parent.tag.split("}")[-1] if parent is not None else ""
        gp_tag = gp.tag.split("}")[-1] if gp is not None else ""
        if gp_tag in ("rPr", "defRPr", "endParaRPr"):
            ctx = "text"
        elif gp_tag in ("ln", "lnL", "lnR", "lnT", "lnB"):
            ctx = "line"
        elif gp_tag in ("bgPr", "bgRef"):
            ctx = "bg"
        elif p_tag in ("solidFill", "gs"):
            ctx = "fill"
        else:
            ctx = gp_tag or p_tag or "other"
        hits.append((val, ctx))
    return hits


def _scan_part_fonts(root):
    fonts = set()
    for tag in ("latin", "ea", "cs"):
        for elem in root.iter(f"{{{NS_A}}}{tag}"):
            tf = (elem.attrib.get("typeface") or "").strip()
            if tf:
                fonts.add(tf)
    return fonts


def _extract_part_media(root, rels_map, slide_w, slide_h):
    media = []
    for pic in root.iter(f"{{{NS_P}}}pic"):
        nv = pic.find(f"{{{NS_P}}}nvPicPr")
        shape_name = ""
        descr = ""
        if nv is not None:
            cnv = nv.find(f"{{{NS_P}}}cNvPr")
            if cnv is not None:
                shape_name = cnv.attrib.get("name", "")
                descr = cnv.attrib.get("descr", "")
        blip = pic.find(f".//{{{NS_A}}}blip")
        rid = blip.attrib.get(f"{{{NS_R}}}embed") if blip is not None else None
        rel = rels_map.get(rid) if rid else None
        media_file = rel["resolved"] if rel else None
        bbox = _shape_bbox_in(pic)
        if media_file:
            media.append(
                {
                    "shape_name": shape_name,
                    "alt_text": descr,
                    "media_file": media_file,
                    "bbox": bbox,
                    "zone": _classify_zone(bbox, slide_w, slide_h),
                }
            )
    return media


def _extract_placeholders(root):
    out = []
    for sp in root.iter(f"{{{NS_P}}}sp"):
        nv = sp.find(f"{{{NS_P}}}nvSpPr")
        if nv is None:
            continue
        nvpr = nv.find(f"{{{NS_P}}}nvPr")
        if nvpr is None:
            continue
        ph = nvpr.find(f"{{{NS_P}}}ph")
        if ph is None:
            continue
        cnv = nv.find(f"{{{NS_P}}}cNvPr")
        name = cnv.attrib.get("name", "") if cnv is not None else ""
        ph_type = ph.attrib.get("type", "body")
        idx = ph.attrib.get("idx")
        bbox = _shape_bbox_in(sp)
        text, _ = _shape_text_and_pt(sp)
        out.append(
            {
                "type": ph_type,
                "idx": int(idx) if (idx and idx.isdigit()) else idx,
                "name": name,
                "bbox": bbox,
                "default_text": text,
            }
        )
    return out


def _match_hex_to_theme_slot(hex_val, old_theme_colors, new_palette_colors, max_delta_e=6.0):
    _, a_val, b_val = _hex_to_lab(hex_val)
    chroma = math.sqrt(a_val * a_val + b_val * b_val)
    # Near-neutral grays (hairline borders vs light fills) sit close in CIELAB; require tighter tolerance.
    effective_limit = min(max_delta_e, 3.5) if chroma < 10.0 else max_delta_e

    best_slot = None
    best_de = 999.0
    for slot in THEME_COLOR_ORDER:
        old_hex = old_theme_colors.get(slot)
        if not old_hex:
            continue
        de = 0.0 if old_hex == hex_val else _delta_e(hex_val, old_hex)
        if de < best_de:
            best_de = de
            best_slot = slot
    if best_slot and best_de <= effective_limit:
        return {
            "matched_slot": best_slot,
            "old_slot_hex": "#" + old_theme_colors[best_slot],
            "delta_e": round(best_de, 2),
            "suggested_hex": "#" + new_palette_colors[best_slot],
        }
    return None


def _compute_safe_content_box(slide_w, slide_h, layouts, footers, brand_assets):
    title_bottoms = []
    body_tops = []
    body_lefts = []
    body_rights = []
    footer_tops = []

    for lay in layouts:
        if lay["suggested_role"] not in ("content", "two_column", "title_only", "comparison"):
            continue
        for ph in lay["placeholders"]:
            bb = ph.get("bbox")
            if not bb or bb["w"] <= 0 or bb["h"] <= 0:
                continue
            if ph["type"] in ("title", "ctrTitle"):
                title_bottoms.append(bb["y"] + bb["h"])
                body_lefts.append(bb["x"])
                body_rights.append(slide_w - (bb["x"] + bb["w"]))
            elif ph["type"] in ("body", "obj"):
                # Skip thin top kicker placeholders when estimating the main body start Y.
                if bb["h"] >= 1.0 or bb["y"] >= 0.9:
                    body_tops.append(bb["y"])
                body_lefts.append(bb["x"])
                body_rights.append(slide_w - (bb["x"] + bb["w"]))

    for f in footers:
        bb = f.get("bbox")
        if bb and bb["y"] >= slide_h * 0.86:
            footer_tops.append(bb["y"])

    for asset in brand_assets:
        bb = asset.get("bbox")
        if bb and asset.get("zone", "").startswith("bottom-") and bb["y"] >= slide_h * 0.84:
            footer_tops.append(bb["y"])

    scale = slide_w / 13.333 if slide_w else 1.0
    margin_x = round(max(0.45 * scale, min(body_lefts) if body_lefts else 0.55 * scale), 3)
    margin_r = round(max(0.45 * scale, min(body_rights) if body_rights else margin_x), 3)
    header_bottom_y = round(
        min(body_tops) if body_tops else (max(title_bottoms) + 0.12 if title_bottoms else 1.42 * scale),
        3,
    )
    footer_top_y = round(min(footer_tops) if footer_tops else (slide_h - 0.50 * scale), 3)
    safe_y = round(max(header_bottom_y, 0.9 * scale), 3)
    safe_h = round(max(1.5, footer_top_y - safe_y - 0.12), 3)
    safe_w = round(max(2.0, slide_w - margin_x - margin_r), 3)

    return {
        "x": margin_x,
        "y": safe_y,
        "w": safe_w,
        "h": safe_h,
        "margin_x": margin_x,
        "header_bottom_y": header_bottom_y,
        "footer_top_y": footer_top_y,
        "footer_y": round(min(slide_h - 0.30 * scale, footer_top_y + 0.04), 3),
    }


def investigate_template(pptx_path, target_palette="default", skill_root=None):
    path = Path(pptx_path)
    _, new_pal = resolve_palette_cfg(target_palette, skill_root)
    new_colors = new_pal["colors"]

    with zipfile.ZipFile(path, "r") as zf:
        names = set(zf.namelist())
        pres_root = _parse_xml_bytes(zf.read("ppt/presentation.xml"))
        pres_rels = _read_rels_map_from_zip(zf, "ppt/_rels/presentation.xml.rels", "ppt/presentation.xml")

        sld_sz = pres_root.find(f"{{{NS_P}}}sldSz")
        slide_w = emu_to_in(int(sld_sz.attrib["cx"])) if sld_sz is not None else 13.333
        slide_h = emu_to_in(int(sld_sz.attrib["cy"])) if sld_sz is not None else 7.5
        aspect = round(slide_w / slide_h, 3) if slide_h else 0.0

        ct_root = _parse_xml_bytes(zf.read("[Content_Types].xml")) if "[Content_Types].xml" in names else None
        is_potx = False
        if ct_root is not None:
            for ov in ct_root.findall(f"{{{NS_CT}}}Override"):
                if ov.attrib.get("ContentType") == POTX_MAIN_CT:
                    is_potx = True

        # Parse slide masters and their linked themes + layouts.
        masters = []
        layout_to_master = {}
        master_themes = {}
        all_fonts = set()
        color_stats = {}
        footer_records = []
        brand_assets_map = {}

        def record_colors(hits, scope, master_theme_colors):
            for hv, ctx in hits:
                entry = color_stats.setdefault(
                    hv,
                    {
                        "hex": "#" + hv,
                        "raw_hex": hv,
                        "count": 0,
                        "scopes": {"master": 0, "layout": 0, "slide": 0},
                        "contexts": set(),
                        "theme_match": None,
                    },
                )
                entry["count"] += 1
                entry["scopes"][scope] += 1
                entry["contexts"].add(ctx)
                if entry["theme_match"] is None and master_theme_colors:
                    entry["theme_match"] = _match_hex_to_theme_slot(hv, master_theme_colors, new_colors)

        def record_media(items, location):
            for item in items:
                mf = item["media_file"]
                rec = brand_assets_map.setdefault(
                    mf,
                    {
                        "media_file": mf,
                        "ext": posixpath.splitext(mf)[1].lower(),
                        "pixel_size": None,
                        "shape_name": item["shape_name"],
                        "alt_text": item["alt_text"],
                        "bbox": item["bbox"],
                        "zone": item["zone"],
                        "used_in": [],
                    },
                )
                if location not in rec["used_in"]:
                    rec["used_in"].append(location)
                if rec["pixel_size"] is None and mf in names:
                    try:
                        from io import BytesIO

                        with Image.open(BytesIO(zf.read(mf))) as im:
                            rec["pixel_size"] = [im.width, im.height]
                    except Exception:
                        pass

        def record_footers(root, scope, part_file):
            found = []
            for sp in root.iter(f"{{{NS_P}}}sp"):
                is_f, info = _shape_is_footer_or_compliance(sp, slide_h, source_scope=scope)
                if not is_f or not info:
                    continue
                if info["text"]:
                    entry = dict(info)
                    entry["scope"] = scope
                    entry["part"] = part_file
                    footer_records.append(entry)
                    found.append(entry)
                elif info["ph_type"] == "ftr":
                    found.append({**info, "scope": scope, "part": part_file})
            return found

        master_id_lst = pres_root.find(f"{{{NS_P}}}sldMasterIdLst")
        master_parts = []
        if master_id_lst is not None:
            for mid in master_id_lst.findall(f"{{{NS_P}}}sldMasterId"):
                rid = mid.attrib.get(f"{{{NS_R}}}id")
                rel = pres_rels.get(rid)
                if rel and rel["resolved"] in names:
                    master_parts.append(rel["resolved"])

        layouts = []
        for mi, m_part in enumerate(master_parts):
            m_file = posixpath.basename(m_part)
            m_root = _parse_xml_bytes(zf.read(m_part))
            m_rels = _read_rels_map_from_zip(zf, _rels_part_for(m_part), m_part)

            theme_part = None
            for rel in m_rels.values():
                if rel["type"] == THEME_REL and rel["resolved"] in names:
                    theme_part = rel["resolved"]
                    break
            theme_info = (
                _parse_theme_part(zf.read(theme_part))
                if theme_part
                else {
                    "name": None,
                    "colors": {},
                    "major_font": None,
                    "minor_font": None,
                }
            )
            master_themes[m_file] = theme_info
            if theme_info["major_font"]:
                all_fonts.add(theme_info["major_font"])
            if theme_info["minor_font"]:
                all_fonts.add(theme_info["minor_font"])
            all_fonts.update(_scan_part_fonts(m_root))

            m_bg = _detect_background(m_root, theme_info["colors"])
            m_media = _extract_part_media(m_root, m_rels, slide_w, slide_h)
            record_media(m_media, m_file)
            m_footers = record_footers(m_root, "master", m_file)
            record_colors(_scan_part_srgb_colors(m_root), "master", theme_info["colors"])

            child_layout_files = []
            lay_id_lst = m_root.find(f"{{{NS_P}}}sldLayoutIdLst")
            if lay_id_lst is not None:
                for lid in lay_id_lst.findall(f"{{{NS_P}}}sldLayoutId"):
                    rid = lid.attrib.get(f"{{{NS_R}}}id")
                    rel = m_rels.get(rid)
                    if not rel or rel["resolved"] not in names:
                        continue
                    l_part = rel["resolved"]
                    l_file = posixpath.basename(l_part)
                    child_layout_files.append(l_file)
                    layout_to_master[l_file] = m_file

                    l_root = _parse_xml_bytes(zf.read(l_part))
                    l_rels = _read_rels_map_from_zip(zf, _rels_part_for(l_part), l_part)
                    csld = l_root.find(f"{{{NS_P}}}cSld")
                    l_name = csld.attrib.get("name", l_file) if csld is not None else l_file
                    l_type = l_root.attrib.get("type", "")
                    l_phs = _extract_placeholders(l_root)
                    l_bg = _detect_background(l_root, theme_info["colors"])
                    if l_bg["tone"] == "inherited":
                        l_bg = {**m_bg, "inherited": True}
                    l_media = _extract_part_media(l_root, l_rels, slide_w, slide_h)
                    record_media(l_media, l_file)
                    l_footers = record_footers(l_root, "layout", l_file)
                    l_colors = _scan_part_srgb_colors(l_root)
                    record_colors(l_colors, "layout", theme_info["colors"])
                    all_fonts.update(_scan_part_fonts(l_root))

                    color_counts = {}
                    for hv, _ in l_colors:
                        color_counts[hv] = color_counts.get(hv, 0) + 1

                    has_ftr_ph = any(p["type"] == "ftr" for p in l_phs)
                    has_master_ftr = any(f.get("text") or f.get("ph_type") == "ftr" for f in m_footers)
                    layouts.append(
                        {
                            "file": l_file,
                            "part": l_part,
                            "master": m_file,
                            "master_index": mi,
                            "name": l_name,
                            "ooxml_type": l_type,
                            "suggested_role": _classify_layout_role(l_name, l_type, l_phs),
                            "background": l_bg,
                            "placeholders": l_phs,
                            "media": l_media,
                            "has_footer_placeholder": has_ftr_ph,
                            "inherits_master_footer": has_master_ftr,
                            "footer_texts": [f["text"] for f in l_footers if f.get("text")],
                            "used_by_slides": [],
                            "hardcoded_colors": [{"hex": "#" + k, "count": v} for k, v in sorted(color_counts.items(), key=lambda kv: -kv[1])],
                        }
                    )

            masters.append(
                {
                    "index": mi,
                    "file": m_file,
                    "part": m_part,
                    "theme_file": posixpath.basename(theme_part) if theme_part else None,
                    "theme_part": theme_part,
                    "theme": {
                        "name": theme_info["name"],
                        "major_font": theme_info["major_font"],
                        "minor_font": theme_info["minor_font"],
                        "colors": {k: "#" + v for k, v in theme_info["colors"].items()},
                    },
                    "background": m_bg,
                    "media": m_media,
                    "footer_texts": [f["text"] for f in m_footers if f.get("text")],
                    "layouts": child_layout_files,
                }
            )

        # Scan existing slides.
        layout_by_file = {l["file"]: l for l in layouts}
        slides = []
        sld_id_lst = pres_root.find(f"{{{NS_P}}}sldIdLst")
        if sld_id_lst is not None:
            for idx, sid in enumerate(sld_id_lst.findall(f"{{{NS_P}}}sldId"), 1):
                rid = sid.attrib.get(f"{{{NS_R}}}id")
                rel = pres_rels.get(rid)
                if not rel or rel["resolved"] not in names:
                    continue
                s_part = rel["resolved"]
                s_file = posixpath.basename(s_part)
                s_root = _parse_xml_bytes(zf.read(s_part))
                s_rels = _read_rels_map_from_zip(zf, _rels_part_for(s_part), s_part)

                l_file = None
                for srel in s_rels.values():
                    if srel["type"] == SLIDE_LAYOUT_REL and srel["resolved"]:
                        l_file = posixpath.basename(srel["resolved"])
                        break
                m_file = layout_to_master.get(l_file)
                t_colors = master_themes.get(m_file, {}).get("colors", {})

                s_footers = record_footers(s_root, "slide", s_file)
                record_colors(_scan_part_srgb_colors(s_root), "slide", t_colors)
                all_fonts.update(_scan_part_fonts(s_root))

                if l_file and l_file in layout_by_file:
                    layout_by_file[l_file]["used_by_slides"].append(idx)

                # Extract title & word count cleanly from XML.
                all_texts = []
                title_guess = ""
                for sp in s_root.iter(f"{{{NS_P}}}sp"):
                    txt, pt = _shape_text_and_pt(sp)
                    if not txt:
                        continue
                    all_texts.append(txt)
                    nv = sp.find(f"{{{NS_P}}}nvSpPr/{{{NS_P}}}nvPr/{{{NS_P}}}ph")
                    ph_t = nv.attrib.get("type", "") if nv is not None else ""
                    if not title_guess and ph_t in ("title", "ctrTitle"):
                        title_guess = txt
                if not title_guess and all_texts:
                    title_guess = all_texts[0][:100]
                joined = " ".join(all_texts)
                words = len(joined.split())
                has_comp = any(f.get("is_compliance") for f in s_footers)
                is_instr = bool(INSTRUCTIONAL_RE.search(title_guess) or INSTRUCTIONAL_RE.search(joined[:300]))
                slides.append(
                    {
                        "slide": idx,
                        "file": s_file,
                        "layout_file": l_file,
                        "layout_name": layout_by_file[l_file]["name"] if l_file in layout_by_file else "",
                        "title": title_guess,
                        "word_count": words,
                        "has_compliance_text": has_comp,
                        "likely_instructional": is_instr,
                        "footer_texts": [f["text"] for f in s_footers if f.get("text")],
                    }
                )

    # Deduplicate footer statements by normalized text.
    dedup_footers = {}
    for rec in footer_records:
        txt = rec["text"].strip()
        if not txt:
            continue
        key = txt.lower()
        if key not in dedup_footers:
            dedup_footers[key] = {
                "text": txt,
                "is_compliance": rec["is_compliance"],
                "matched_keywords": sorted(set(rec["matched_keywords"])),
                "zone": rec["zone"],
                "bbox": rec["bbox"],
                "font_pt": rec["font_pt"],
                "locations": [f"{rec['scope']}:{rec['part']}"],
            }
        else:
            cur = dedup_footers[key]
            cur["is_compliance"] = cur["is_compliance"] or rec["is_compliance"]
            cur["matched_keywords"] = sorted(set(cur["matched_keywords"]) | set(rec["matched_keywords"]))
            loc = f"{rec['scope']}:{rec['part']}"
            if loc not in cur["locations"]:
                cur["locations"].append(loc)
            if cur["bbox"] is None and rec["bbox"] is not None:
                cur["bbox"] = rec["bbox"]

    footers_list = sorted(
        dedup_footers.values(),
        key=lambda f: (not f["is_compliance"], not any(l.startswith("master:") for l in f["locations"]), -len(f["locations"])),
    )

    hardcoded_list = []
    for hv, item in sorted(color_stats.items(), key=lambda kv: -kv[1]["count"]):
        hardcoded_list.append(
            {
                "hex": item["hex"],
                "raw_hex": hv,
                "count": item["count"],
                "scopes": item["scopes"],
                "contexts": sorted(item["contexts"]),
                "preserve_by_default": hv in ("FFFFFF", "000000"),
                "theme_match": item["theme_match"],
            }
        )

    font_audit = []
    for f in sorted(all_fonts):
        if f.startswith("+"):
            continue
        font_audit.append(
            {
                "name": f,
                "safe": f.lower() in SAFE_FONTS,
            }
        )

    brand_assets = sorted(brand_assets_map.values(), key=lambda a: (-len(a["used_in"]), a["media_file"]))
    safe_box = _compute_safe_content_box(slide_w, slide_h, layouts, footers_list, brand_assets)

    return {
        "file": str(path),
        "is_potx": is_potx,
        "canvas": {
            "width_in": slide_w,
            "height_in": slide_h,
            "aspect_ratio": aspect,
            "deck_kit_layout": "LAYOUT_16x9" if abs(slide_w - 10.0) < 0.25 else "LAYOUT_WIDE",
        },
        "target_palette": new_pal["name"],
        "master_count": len(masters),
        "layout_count": len(layouts),
        "slide_count": len(slides),
        "masters": masters,
        "layouts": layouts,
        "footers": footers_list,
        "brand_assets": brand_assets,
        "hardcoded_colors": hardcoded_list,
        "fonts": font_audit,
        "slides": slides,
        "safe_content_box": safe_box,
    }


def format_template_report(dossier):
    c = dossier["canvas"]
    lines = [
        f"Official Template: {dossier['file']}" + (" [.potx template -> will normalize to .pptx]" if dossier["is_potx"] else ""),
        f"Canvas: {c['width_in']} x {c['height_in']} in (aspect {c['aspect_ratio']}, deck_kit={c['deck_kit_layout']})",
        f"Counts: {dossier['master_count']} master(s), {dossier['layout_count']} layout(s), {dossier['slide_count']} sample slide(s)",
        "",
        "Masters & Themes:",
    ]
    for m in dossier["masters"]:
        t = m["theme"]
        clr_preview = ", ".join(f"{k}={v}" for k, v in list(t["colors"].items())[:6])
        lines.append(f"  - {m['file']} -> {m['theme_file']} ({t['name'] or 'unnamed'}) | " f"fonts: {t['major_font'] or '?'}/{t['minor_font'] or '?'} | layouts: {len(m['layouts'])}")
        if clr_preview:
            lines.append(f"      palette: {clr_preview}")

    lines.append("")
    lines.append("Fonts:")
    if dossier["fonts"]:
        parts = [f"{f['name']} ({'safe' if f['safe'] else 'NON-SAFE'})" for f in dossier["fonts"]]
        lines.append("  " + ", ".join(parts))
    else:
        lines.append("  (none detected)")

    lines.append("")
    lines.append("Approved Statements / Footers Detected:")
    if dossier["footers"]:
        for f in dossier["footers"]:
            tag = "COMPLIANCE" if f["is_compliance"] else "FOOTER"
            kw = f" [{', '.join(f['matched_keywords'])}]" if f["matched_keywords"] else ""
            locs = ", ".join(f["locations"][:4]) + (f" (+{len(f['locations']) - 4} more)" if len(f["locations"]) > 4 else "")
            bb = f["bbox"]
            pos = f" @ y={bb['y']:.2f}in" if bb else ""
            lines.append(f"  - [{tag}]{kw} \"{f['text']}\"")
            lines.append(f"      zone={f['zone']}{pos} | in: {locs}")
    else:
        lines.append("  (none detected)")

    lines.append("")
    lines.append("Brand Assets / Master & Layout Images:")
    if dossier["brand_assets"]:
        for a in dossier["brand_assets"]:
            px = f"{a['pixel_size'][0]}x{a['pixel_size'][1]}px" if a["pixel_size"] else "vector/unknown"
            bb = a["bbox"]
            dim = f" ({bb['w']:.2f}x{bb['h']:.2f}in @ {bb['x']:.2f},{bb['y']:.2f})" if bb else ""
            lines.append(f"  - {a['media_file']} [{a['zone']}] {px}{dim} | used in: {', '.join(a['used_in'][:4])}")
    else:
        lines.append("  (none detected)")

    lines.append("")
    lines.append("Slide Layouts:")
    for l in dossier["layouts"]:
        phs = ", ".join(p["type"] for p in l["placeholders"]) or "none"
        ftr_flag = "footer" if (l["has_footer_placeholder"] or l["footer_texts"] or l["inherits_master_footer"]) else "no-footer"
        used = f"slides={l['used_by_slides']}" if l["used_by_slides"] else "unused"
        lines.append(f"  - {l['file']:18s} [{l['suggested_role']:10s}] \"{l['name']}\" " f"(tone={l['background']['tone']}, {ftr_flag}, ph={phs}; {used})")

    lines.append("")
    lines.append(f"Hardcoded <a:srgbClr> Colors (target: {dossier['target_palette']}):")
    if dossier["hardcoded_colors"]:
        for hc in dossier["hardcoded_colors"][:16]:
            ctxs = "/".join(hc["contexts"])
            sc = hc["scopes"]
            sc_str = f"M:{sc['master']} L:{sc['layout']} S:{sc['slide']}"
            if hc["preserve_by_default"]:
                mapping = "preserve (neutral)"
            elif hc["theme_match"]:
                tm = hc["theme_match"]
                mapping = f"matches old {tm['matched_slot']} (dE={tm['delta_e']}) -> {tm['suggested_hex']}"
            else:
                mapping = "no theme match (keep unless mapped in explicit_map)"
            lines.append(f"  - {hc['hex']} ({hc['count']:3d}x; {sc_str}; {ctxs}) -> {mapping}")
        if len(dossier["hardcoded_colors"]) > 16:
            lines.append(f"  ... ({len(dossier['hardcoded_colors']) - 16} more in --json)")
    else:
        lines.append("  (none detected; template is cleanly scheme-linked)")

    lines.append("")
    lines.append("Sample Slides in Official File:")
    if dossier["slides"]:
        for s in dossier["slides"]:
            flags = []
            if s["likely_instructional"]:
                flags.append("INSTRUCTIONAL")
            if s["has_compliance_text"]:
                flags.append("COMPLIANCE")
            flag_str = f" [{', '.join(flags)}]" if flags else ""
            title = s["title"][:68] + ("..." if len(s["title"]) > 68 else "")
            lines.append(f"  {s['slide']:02d}. {s['file']} ({s['layout_file']}: {s['layout_name']}) \"{title}\" ({s['word_count']}w){flag_str}")
    else:
        lines.append("  (0 slides)")

    sb = dossier["safe_content_box"]
    lines.append("")
    lines.append(f"Recommended Safe Content Zone: x={sb['x']}in, y={sb['y']}in, w={sb['w']}in, h={sb['h']}in " f"(header_bottom={sb['header_bottom_y']}in, footer_top={sb['footer_top_y']}in)")
    return "\n".join(lines)


def build_default_plan(dossier, palette_name="default", skill_root=None):
    pal_key, _ = resolve_palette_cfg(palette_name, skill_root)
    layouts = dossier["layouts"]

    # Choose one strong representative for each canonical role, plus any layout with unique compliance text.
    chosen = []
    chosen_files = set()

    for role in CANONICAL_ROLE_PRIORITY:
        cands = [l for l in layouts if l["suggested_role"] == role]
        if not cands:
            continue
        # Prefer layouts from master 0, with footer support for content roles, and higher usage.
        cands.sort(
            key=lambda l: (
                l["master_index"],
                not (l["has_footer_placeholder"] or l["inherits_master_footer"]) if role in ("content", "two_column") else False,
                -len(l["used_by_slides"]),
                l["file"],
            )
        )
        pick = cands[0]
        chosen.append({"file": pick["file"], "role": role, "name": pick["name"]})
        chosen_files.add(pick["file"])

    # Also keep any layout carrying unique compliance statements directly.
    for l in layouts:
        if l["file"] in chosen_files:
            continue
        if any(_match_compliance_keywords(t) for t in l.get("footer_texts", [])):
            chosen.append({"file": l["file"], "role": l["suggested_role"], "name": l["name"]})
            chosen_files.add(l["file"])

    # Fallback: if heuristics picked nothing (unusual template), keep all layouts.
    if not chosen:
        chosen = [{"file": l["file"], "role": l["suggested_role"], "name": l["name"]} for l in layouts]

    compliance_texts = [f["text"] for f in dossier["footers"] if f["is_compliance"]]
    all_footer_texts = [f["text"] for f in dossier["footers"]]
    required_statements = compliance_texts if compliance_texts else all_footer_texts[:2]
    canonical_footer = required_statements[0] if required_statements else ""

    non_safe_fonts = [f["name"] for f in dossier["fonts"] if not f["safe"]]
    font_mode = "palette" if non_safe_fonts else "keep"

    return {
        "source": dossier["file"],
        "palette": pal_key,
        "fonts": font_mode,
        "keep_layouts": chosen,
        "prune_unlisted_layouts": len(layouts) > len(chosen),
        "keep_slides": [],
        "create_starter_slides": True,
        "color_adaptation": asdict(ColorAdaptationConfig()),
        "footers": {
            "preserve_detected": True,
            "required_statements": required_statements,
            "canonical_footer": canonical_footer,
            "stamp_missing_on_roles": [],
            "exclude_roles": ["cover", "section", "closing"],
        },
        "notes": (
            "Review and edit before running template-adapt: add/remove keep_layouts, set keep_slides "
            "if retaining cover/legal slides from official.pptx, add explicit_map hex overrides for "
            "non-theme brand colors, and verify required_statements lists every approved footer."
        ),
    }


def _sync_app_xml_slides(stage_dir, slide_count):
    app_path = stage_dir / "docProps" / "app.xml"
    if not app_path.exists():
        return
    try:
        root = _parse_xml_file(app_path)
    except Exception:
        return
    slides_el = root.find(f"{{{NS_EP}}}Slides")
    if slides_el is not None:
        slides_el.text = str(slide_count)

    # Keep HeadingPairs / TitlesOfParts consistent so XSD and add_slide stay valid.
    hp = root.find(f"{{{NS_EP}}}HeadingPairs")
    tp = root.find(f"{{{NS_EP}}}TitlesOfParts")
    if hp is not None and tp is not None:
        hp_vec = hp.find(f"{{{NS_VT}}}vector")
        tp_vec = tp.find(f"{{{NS_VT}}}vector")
        if hp_vec is not None and tp_vec is not None:
            variants = list(hp_vec.findall(f"{{{NS_VT}}}variant"))
            if len(variants) % 2 == 0:
                groups = []
                for i in range(0, len(variants), 2):
                    lbl_el = variants[i].find(f"{{{NS_VT}}}lpstr")
                    cnt_el = variants[i + 1].find(f"{{{NS_VT}}}i4")
                    if lbl_el is not None and cnt_el is not None and cnt_el.text and cnt_el.text.isdigit():
                        groups.append((lbl_el.text or "", int(cnt_el.text), variants[i], variants[i + 1], cnt_el))
                lpstrs = list(tp_vec.findall(f"{{{NS_VT}}}lpstr"))
                if sum(g[1] for g in groups) == len(lpstrs):
                    offset = 0
                    new_lpstrs = []
                    new_variants = []
                    slide_group_found = False
                    for lbl, cnt, v_lbl, v_cnt, cnt_el in groups:
                        chunk = lpstrs[offset : offset + cnt]
                        offset += cnt
                        if lbl == "Slide Titles":
                            slide_group_found = True
                            if slide_count > 0:
                                cnt_el.text = str(slide_count)
                                new_variants.extend([v_lbl, v_cnt])
                                for si in range(slide_count):
                                    if si < len(chunk):
                                        new_lpstrs.append(chunk[si])
                                    else:
                                        el = etree.Element(f"{{{NS_VT}}}lpstr")
                                        el.text = f"Slide {si + 1}"
                                        new_lpstrs.append(el)
                        else:
                            new_variants.extend([v_lbl, v_cnt])
                            new_lpstrs.extend(chunk)
                    if slide_group_found:
                        for c in list(hp_vec):
                            hp_vec.remove(c)
                        for v in new_variants:
                            hp_vec.append(v)
                        hp_vec.attrib["size"] = str(len(new_variants))
                        for c in list(tp_vec):
                            tp_vec.remove(c)
                        for l_el in new_lpstrs:
                            tp_vec.append(l_el)
                        tp_vec.attrib["size"] = str(len(new_lpstrs))

    _write_xml_file(app_path, root)


def _prune_slides(stage_dir, keep_slides):
    pres_path = stage_dir / "ppt" / "presentation.xml"
    pres_rels_path = stage_dir / "ppt" / "_rels" / "presentation.xml.rels"
    pres_root = _parse_xml_file(pres_path)
    rels_root = _parse_xml_file(pres_rels_path)

    keep_indices = set()
    keep_names = set()
    for item in keep_slides or []:
        if isinstance(item, int) or (isinstance(item, str) and item.isdigit()):
            keep_indices.add(int(item))
        else:
            keep_names.add(posixpath.basename(str(item)))

    rid_to_rel = {}
    rid_to_file = {}
    for rel in rels_root.findall(f"{{{NS_REL}}}Relationship"):
        if rel.attrib.get("Type") != SLIDE_REL:
            continue
        rid = rel.attrib.get("Id", "")
        target = opc_target(rel.attrib.get("Target", ""), "ppt/presentation.xml", rel.attrib.get("TargetMode", ""))
        if target:
            rid_to_rel[rid] = rel
            rid_to_file[rid] = posixpath.basename(target)

    sld_id_lst = pres_root.find(f"{{{NS_P}}}sldIdLst")
    kept_layout_files = set()
    kept_count = 0
    if sld_id_lst is not None:
        for idx, sld_id in enumerate(list(sld_id_lst.findall(f"{{{NS_P}}}sldId")), 1):
            rid = sld_id.attrib.get(f"{{{NS_R}}}id", "")
            s_file = rid_to_file.get(rid, "")
            if idx in keep_indices or s_file in keep_names:
                kept_count += 1
                s_rels_path = stage_dir / "ppt" / "slides" / "_rels" / f"{s_file}.rels"
                if s_rels_path.exists():
                    s_rels = _parse_xml_file(s_rels_path)
                    for srel in s_rels.findall(f"{{{NS_REL}}}Relationship"):
                        if srel.attrib.get("Type") == SLIDE_LAYOUT_REL:
                            lt = opc_target(srel.attrib.get("Target", ""), f"ppt/slides/{s_file}")
                            if lt:
                                kept_layout_files.add(posixpath.basename(lt))
            else:
                sld_id_lst.remove(sld_id)
                if rid in rid_to_rel and rid_to_rel[rid].getparent() is not None:
                    rels_root.remove(rid_to_rel[rid])

        # OOXML CT_SlideIdList requires >= 1 child, so remove empty sldIdLst completely.
        if len(sld_id_lst.findall(f"{{{NS_P}}}sldId")) == 0:
            pres_root.remove(sld_id_lst)

    _write_xml_file(pres_path, pres_root)
    _write_xml_file(pres_rels_path, rels_root)
    _sync_app_xml_slides(stage_dir, kept_count)
    return kept_layout_files


def _remove_content_type_overrides(stage_dir, part_names):
    ct_path = stage_dir / "[Content_Types].xml"
    if not ct_path.exists() or not part_names:
        return
    remove_set = {p.lstrip("/") for p in part_names}
    root = _parse_xml_file(ct_path)
    changed = False
    for ov in list(root.findall(f"{{{NS_CT}}}Override")):
        pn = ov.attrib.get("PartName", "").lstrip("/")
        if pn in remove_set:
            root.remove(ov)
            changed = True
    if changed:
        _write_xml_file(ct_path, root)


def _prune_layouts_and_masters(stage_dir, keep_layout_entries, forced_keep_files):
    pres_path = stage_dir / "ppt" / "presentation.xml"
    pres_rels_path = stage_dir / "ppt" / "_rels" / "presentation.xml.rels"
    pres_root = _parse_xml_file(pres_path)
    pres_rels_root = _parse_xml_file(pres_rels_path)

    # Resolve requested layout filenames or names against layouts present on disk.
    layouts_dir = stage_dir / "ppt" / "slideLayouts"
    name_to_file = {}
    all_layout_files = set()
    for lp in sorted(layouts_dir.glob("slideLayout*.xml")):
        all_layout_files.add(lp.name)
        l_root = _parse_xml_file(lp)
        csld = l_root.find(f"{{{NS_P}}}cSld")
        lname = csld.attrib.get("name", "") if csld is not None else ""
        if lname:
            name_to_file.setdefault(lname.lower(), lp.name)

    keep_files = set(forced_keep_files)
    rename_map = {}
    for entry in keep_layout_entries:
        if isinstance(entry, str):
            f = entry if entry in all_layout_files else name_to_file.get(entry.lower())
            if f:
                keep_files.add(f)
        elif isinstance(entry, dict):
            f = entry.get("file")
            if f not in all_layout_files and entry.get("name"):
                f = name_to_file.get(entry["name"].lower())
            if f and f in all_layout_files:
                keep_files.add(f)
                if entry.get("rename"):
                    rename_map[f] = str(entry["rename"])

    if not keep_files:
        keep_files = set(all_layout_files)

    # Apply optional renames first.
    for l_file, new_name in rename_map.items():
        lp = layouts_dir / l_file
        if lp.exists():
            l_root = _parse_xml_file(lp)
            csld = l_root.find(f"{{{NS_P}}}cSld")
            if csld is not None:
                csld.attrib["name"] = new_name
                _write_xml_file(lp, l_root)

    # Inspect each master's layouts and prune unkept layouts (and empty masters if others remain).
    master_id_lst = pres_root.find(f"{{{NS_P}}}sldMasterIdLst")
    pres_rel_by_id = {rel.attrib.get("Id", ""): rel for rel in pres_rels_root.findall(f"{{{NS_REL}}}Relationship")}
    masters_info = []
    if master_id_lst is not None:
        for mid in list(master_id_lst.findall(f"{{{NS_P}}}sldMasterId")):
            rid = mid.attrib.get(f"{{{NS_R}}}id", "")
            rel = pres_rel_by_id.get(rid)
            if rel is None:
                continue
            m_part = opc_target(rel.attrib.get("Target", ""), "ppt/presentation.xml")
            if not m_part or not (stage_dir / m_part).exists():
                continue
            m_path = stage_dir / m_part
            m_root = _parse_xml_file(m_path)
            m_rels_path = stage_dir / _rels_part_for(m_part)
            m_rels_root = _parse_xml_file(m_rels_path)
            m_rel_by_id = {r.attrib.get("Id", ""): r for r in m_rels_root.findall(f"{{{NS_REL}}}Relationship")}
            kept_in_master = []
            lay_id_lst = m_root.find(f"{{{NS_P}}}sldLayoutIdLst")
            if lay_id_lst is not None:
                for lid in lay_id_lst.findall(f"{{{NS_P}}}sldLayoutId"):
                    lrid = lid.attrib.get(f"{{{NS_R}}}id", "")
                    lrel = m_rel_by_id.get(lrid)
                    if lrel is None:
                        continue
                    l_part = opc_target(lrel.attrib.get("Target", ""), m_part)
                    if l_part and posixpath.basename(l_part) in keep_files:
                        kept_in_master.append(posixpath.basename(l_part))
            masters_info.append(
                {
                    "mid": mid,
                    "pres_rel": rel,
                    "m_part": m_part,
                    "m_path": m_path,
                    "m_root": m_root,
                    "m_rels_path": m_rels_path,
                    "m_rels_root": m_rels_root,
                    "m_rel_by_id": m_rel_by_id,
                    "kept_layouts": kept_in_master,
                }
            )

    any_master_has_kept = any(mi["kept_layouts"] for mi in masters_info)
    removed_parts = []

    for mi in masters_info:
        if any_master_has_kept and not mi["kept_layouts"]:
            # Drop the entire unreferenced master and all its layouts.
            master_id_lst.remove(mi["mid"])
            if mi["pres_rel"].getparent() is not None:
                pres_rels_root.remove(mi["pres_rel"])
            for r in mi["m_rels_root"].findall(f"{{{NS_REL}}}Relationship"):
                if r.attrib.get("Type") == SLIDE_LAYOUT_REL:
                    lp = opc_target(r.attrib.get("Target", ""), mi["m_part"])
                    if lp:
                        lf = stage_dir / lp
                        if lf.exists():
                            lf.unlink()
                            removed_parts.append(lp)
                        lrf = stage_dir / _rels_part_for(lp)
                        if lrf.exists():
                            lrf.unlink()
            if mi["m_path"].exists():
                mi["m_path"].unlink()
                removed_parts.append(mi["m_part"])
            if mi["m_rels_path"].exists():
                mi["m_rels_path"].unlink()
            continue

        lay_id_lst = mi["m_root"].find(f"{{{NS_P}}}sldLayoutIdLst")
        if lay_id_lst is None:
            continue
        for lid in list(lay_id_lst.findall(f"{{{NS_P}}}sldLayoutId")):
            lrid = lid.attrib.get(f"{{{NS_R}}}id", "")
            lrel = mi["m_rel_by_id"].get(lrid)
            if lrel is None:
                continue
            l_part = opc_target(lrel.attrib.get("Target", ""), mi["m_part"])
            if not l_part:
                continue
            if posixpath.basename(l_part) not in keep_files:
                lay_id_lst.remove(lid)
                if lrel.getparent() is not None:
                    mi["m_rels_root"].remove(lrel)
                lf = stage_dir / l_part
                if lf.exists():
                    lf.unlink()
                    removed_parts.append(l_part)
                lrf = stage_dir / _rels_part_for(l_part)
                if lrf.exists():
                    lrf.unlink()
        _write_xml_file(mi["m_path"], mi["m_root"])
        _write_xml_file(mi["m_rels_path"], mi["m_rels_root"])

    _write_xml_file(pres_path, pres_root)
    _write_xml_file(pres_rels_path, pres_rels_root)
    _remove_content_type_overrides(stage_dir, removed_parts)
    return sorted(keep_files)


def _normalize_potx_content_type(stage_dir):
    ct_path = stage_dir / "[Content_Types].xml"
    if not ct_path.exists():
        return False
    txt = ct_path.read_text(encoding="utf-8")
    if POTX_MAIN_CT in txt:
        ct_path.write_text(txt.replace(POTX_MAIN_CT, PPTX_MAIN_CT), encoding="utf-8")
        return True
    return False


def _apply_palette_to_all_themes(stage_dir, pal_cfg, font_mode="keep"):
    theme_dir = stage_dir / "ppt" / "theme"
    if not theme_dir.exists():
        return []
    colors = {slot: _norm_hex(pal_cfg["colors"][slot]) for slot in THEME_COLOR_ORDER}
    name = pal_cfg.get("name", "Swiss Graphite")
    major_font = None
    minor_font = None
    if font_mode == "palette":
        major_font = pal_cfg.get("headFontFace", "Arial")
        minor_font = pal_cfg.get("bodyFontFace", "Arial")
    elif isinstance(font_mode, dict):
        major_font = font_mode.get("major")
        minor_font = font_mode.get("minor")

    updated = []
    for tf in sorted(theme_dir.glob("theme*.xml")):
        root = _parse_xml_file(tf)
        root.attrib["name"] = name
        clr_scheme = root.find(f".//{{{NS_A}}}clrScheme")
        if clr_scheme is not None:
            clr_scheme.attrib["name"] = name
            for child in list(clr_scheme):
                clr_scheme.remove(child)
            for slot in THEME_COLOR_ORDER:
                slot_el = etree.SubElement(clr_scheme, f"{{{NS_A}}}{slot}")
                etree.SubElement(slot_el, f"{{{NS_A}}}srgbClr", val=colors[slot])
        font_scheme = root.find(f".//{{{NS_A}}}fontScheme")
        if font_scheme is not None:
            font_scheme.attrib["name"] = name
            if major_font:
                maj = font_scheme.find(f"{{{NS_A}}}majorFont/{{{NS_A}}}latin")
                if maj is not None:
                    maj.attrib["typeface"] = major_font
            if minor_font:
                min_f = font_scheme.find(f"{{{NS_A}}}minorFont/{{{NS_A}}}latin")
                if min_f is not None:
                    min_f.attrib["typeface"] = minor_font
        _write_xml_file(tf, root)
        updated.append(tf.name)
    return updated


def _remap_part_hardcoded_colors(
    xml_path,
    old_theme_colors,
    new_colors,
    color_cfg,
    slide_h,
    stats,
):
    mode = color_cfg.get("mode", "theme-matched")
    if mode == "theme-only":
        return
    max_de = float(color_cfg.get("max_delta_e", 10.0))
    explicit_map = {_norm_hex(k): _norm_hex(v) for k, v in (color_cfg.get("explicit_map") or {}).items()}
    preserve_set = {_norm_hex(c) for c in (color_cfg.get("preserve_colors") or ["FFFFFF", "000000"])}
    preserve_footer = bool(color_cfg.get("preserve_footer_colors", False))

    root = _parse_xml_file(xml_path)

    # Identify protected footer shapes if preserve_footer_colors is enabled.
    protected_nodes = set()
    if preserve_footer:
        for sp in root.iter(f"{{{NS_P}}}sp"):
            is_f, _ = _shape_is_footer_or_compliance(sp, slide_h)
            if is_f:
                for sub in sp.iter(f"{{{NS_A}}}srgbClr"):
                    protected_nodes.add(sub)

    changed = False
    for elem in root.iter(f"{{{NS_A}}}srgbClr"):
        if elem in protected_nodes:
            continue
        raw = (elem.attrib.get("val") or "").upper()
        if not HEX6_RE.match(raw):
            continue
        target = None
        if raw in explicit_map:
            target = explicit_map[raw]
        elif mode == "theme-matched" and raw not in preserve_set and old_theme_colors:
            match = _match_hex_to_theme_slot(raw, old_theme_colors, new_colors, max_delta_e=max_de)
            if match:
                target = _norm_hex(match["suggested_hex"])

        if target and target != raw:
            elem.attrib["val"] = target
            changed = True
            pair_key = f"#{raw} -> #{target}"
            stats["remapped_total"] += 1
            stats["pairs"][pair_key] = stats["pairs"].get(pair_key, 0) + 1

    if changed:
        _write_xml_file(xml_path, root)


def _next_shape_id(root):
    max_id = 1
    for cnv in root.iter(f"{{{NS_P}}}cNvPr"):
        raw = cnv.attrib.get("id", "")
        if raw.isdigit():
            max_id = max(max_id, int(raw))
    return max_id + 1


def _stamp_footer_on_layout(layout_path, footer_text, safe_box, font_pt=8.5):
    root = _parse_xml_file(layout_path)
    sp_tree = root.find(f"{{{NS_P}}}cSld/{{{NS_P}}}spTree")
    if sp_tree is None:
        return False

    # Avoid duplicating if the footer text is already present on this layout.
    for sp in sp_tree.findall(f"{{{NS_P}}}sp"):
        txt, _ = _shape_text_and_pt(sp)
        if footer_text.lower() in txt.lower():
            return False

    x_emu = str(int(round(safe_box["margin_x"] * 914400)))
    y_emu = str(int(round(safe_box["footer_y"] * 914400)))
    w_emu = str(int(round(max(2.0, safe_box["w"] - 1.0) * 914400)))
    h_emu = str(int(round(0.28 * 914400)))
    sz_hundredths = str(int(round(font_pt * 100)))
    new_id = str(_next_shape_id(root))

    sp = etree.SubElement(sp_tree, f"{{{NS_P}}}sp")
    nv = etree.SubElement(sp, f"{{{NS_P}}}nvSpPr")
    etree.SubElement(nv, f"{{{NS_P}}}cNvPr", id=new_id, name="ApprovedFooter")
    etree.SubElement(nv, f"{{{NS_P}}}cNvSpPr", txBox="1")
    etree.SubElement(nv, f"{{{NS_P}}}nvPr")

    sp_pr = etree.SubElement(sp, f"{{{NS_P}}}spPr")
    xfrm = etree.SubElement(sp_pr, f"{{{NS_A}}}xfrm")
    etree.SubElement(xfrm, f"{{{NS_A}}}off", x=x_emu, y=y_emu)
    etree.SubElement(xfrm, f"{{{NS_A}}}ext", cx=w_emu, cy=h_emu)
    prst = etree.SubElement(sp_pr, f"{{{NS_A}}}prstGeom", prst="rect")
    etree.SubElement(prst, f"{{{NS_A}}}avLst")
    etree.SubElement(sp_pr, f"{{{NS_A}}}noFill")

    tx_body = etree.SubElement(sp, f"{{{NS_P}}}txBody")
    etree.SubElement(tx_body, f"{{{NS_A}}}bodyPr", wrap="square", lIns="0", tIns="0", rIns="0", bIns="0", anchor="ctr")
    etree.SubElement(tx_body, f"{{{NS_A}}}lstStyle")
    p = etree.SubElement(tx_body, f"{{{NS_A}}}p")
    etree.SubElement(p, f"{{{NS_A}}}pPr", algn="l")
    r = etree.SubElement(p, f"{{{NS_A}}}r")
    rpr = etree.SubElement(r, f"{{{NS_A}}}rPr", lang="en-US", sz=sz_hundredths, dirty="0")
    sf = etree.SubElement(rpr, f"{{{NS_A}}}solidFill")
    etree.SubElement(sf, f"{{{NS_A}}}schemeClr", val="tx2")
    t = etree.SubElement(r, f"{{{NS_A}}}t")
    t.text = footer_text

    _write_xml_file(layout_path, root)
    return True


def _verify_required_footers(pptx_path, required_statements):
    if not required_statements:
        return {"passed": True, "verified": [], "missing": []}
    all_texts = []
    with zipfile.ZipFile(pptx_path, "r") as zf:
        for name in zf.namelist():
            if not name.endswith(".xml"):
                continue
            if not (name.startswith("ppt/slideMasters/") or name.startswith("ppt/slideLayouts/") or name.startswith("ppt/slides/")):
                continue
            root = _parse_xml_bytes(zf.read(name))
            for sp in root.iter(f"{{{NS_P}}}sp"):
                txt, _ = _shape_text_and_pt(sp)
                if txt:
                    all_texts.append(txt)
    corpus = "\n".join(all_texts).lower()
    verified = []
    missing = []
    for stmt in required_statements:
        if stmt.strip().lower() in corpus:
            verified.append(stmt)
        else:
            missing.append(stmt)
    return {"passed": len(missing) == 0, "verified": verified, "missing": missing}


def _export_brand_assets(stage_dir, dossier_after, export_dir):
    out_dir = Path(export_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    exported = []
    for asset in dossier_after.get("brand_assets", []):
        if asset.get("zone") == "full-bleed":
            continue
        mf = asset["media_file"]
        src = stage_dir / mf
        if not src.exists():
            continue
        dst = out_dir / posixpath.basename(mf)
        shutil.copy2(src, dst)
        exported.append({**asset, "exported_path": str(dst)})
    return exported


def adapt_template(
    official_path,
    out_pptx,
    plan=None,
    skill_root=None,
    profile_out=None,
    export_assets_dir=None,
    validate=True,
):
    src = Path(official_path)
    out = Path(out_pptx)
    dossier_before = investigate_template(src, target_palette=(plan or {}).get("palette", "default"), skill_root=skill_root)

    if plan is None:
        plan = build_default_plan(dossier_before, palette_name="default", skill_root=skill_root)

    pal_source = plan.get("palette", "default")
    pal_path = Path(pal_source) if pal_source else None
    if pal_path and pal_path.exists() and pal_path.is_file():
        pal_cfg = json.loads(pal_path.read_text(encoding="utf-8"))
        pal_key = pal_cfg.get("name", pal_path.stem)
    else:
        pal_key, pal_cfg = resolve_palette_cfg(pal_source, skill_root)

    new_colors = {slot: _norm_hex(pal_cfg["colors"][slot]) for slot in THEME_COLOR_ORDER}
    slide_h = dossier_before["canvas"]["height_in"]
    color_cfg = plan.get("color_adaptation") or asdict(ColorAdaptationConfig())
    footer_cfg = plan.get("footers") or {}
    font_mode = plan.get("fonts", "keep")

    # Map original theme colors per master before mutating theme XMLs.
    orig_master_colors = {m["file"]: {k: v.lstrip("#").upper() for k, v in m["theme"]["colors"].items()} for m in dossier_before["masters"]}
    orig_layout_to_master = {l["file"]: l["master"] for l in dossier_before["layouts"]}

    remap_stats = {"remapped_total": 0, "pairs": {}}

    with tempfile.TemporaryDirectory(prefix="pptx_adapt_") as tmp:
        stage = Path(tmp) / "pkg"
        with zipfile.ZipFile(src, "r") as zf:
            safe_extract(zf, stage)

        normalized_potx = _normalize_potx_content_type(stage)

        # 1. Prune sample slides unless explicitly retained in keep_slides.
        keep_slides = plan.get("keep_slides") or []
        forced_layouts = _prune_slides(stage, keep_slides)

        # 2. Prune unwanted layouts (and any master left with 0 kept layouts).
        keep_layout_entries = plan.get("keep_layouts") or []
        if plan.get("prune_unlisted_layouts", True) and keep_layout_entries:
            kept_layout_files = _prune_layouts_and_masters(stage, keep_layout_entries, forced_layouts)
        else:
            # Apply optional renames even when not pruning.
            layouts_dir = stage / "ppt" / "slideLayouts"
            kept_layout_files = sorted(p.name for p in layouts_dir.glob("slideLayout*.xml"))
            for entry in keep_layout_entries:
                if isinstance(entry, dict) and entry.get("file") and entry.get("rename"):
                    lp = layouts_dir / entry["file"]
                    if lp.exists():
                        lr = _parse_xml_file(lp)
                        csld = lr.find(f"{{{NS_P}}}cSld")
                        if csld is not None:
                            csld.attrib["name"] = str(entry["rename"])
                            _write_xml_file(lp, lr)

        # 3. Clean orphaned slides/media/themes before creating starter slides.
        with contextlib.redirect_stdout(io.StringIO()):
            clean_unused_files(stage)

        # 4. Optionally create one clean starter slide per kept layout (in plan order).
        ordered_kept = []
        for entry in keep_layout_entries:
            f = entry if isinstance(entry, str) else entry.get("file")
            if f and f in kept_layout_files and f not in ordered_kept:
                ordered_kept.append(f)
        for f in kept_layout_files:
            if f not in ordered_kept:
                ordered_kept.append(f)

        if plan.get("create_starter_slides", False) and not keep_slides:
            with contextlib.redirect_stdout(io.StringIO()):
                for l_file in ordered_kept:
                    create_slide_from_layout(stage, l_file)

        # 5. Optionally stamp canonical approved footer on kept layouts missing it.
        stamp_roles = set(footer_cfg.get("stamp_missing_on_roles") or [])
        exclude_roles = set(footer_cfg.get("exclude_roles") or ["cover", "section", "closing"])
        canonical_footer = (footer_cfg.get("canonical_footer") or "").strip()
        role_by_file = {}
        for l in dossier_before["layouts"]:
            role_by_file[l["file"]] = l["suggested_role"]
        for entry in keep_layout_entries:
            if isinstance(entry, dict) and entry.get("file") and entry.get("role"):
                role_by_file[entry["file"]] = entry["role"]

        stamped_layouts = []
        if canonical_footer and stamp_roles:
            master_has_canonical = any(canonical_footer.lower() in t.lower() for m in dossier_before["masters"] for t in m.get("footer_texts", []))
            if not master_has_canonical:
                for l_file in kept_layout_files:
                    role = role_by_file.get(l_file, "other")
                    if role in stamp_roles and role not in exclude_roles:
                        lp = stage / "ppt" / "slideLayouts" / l_file
                        if lp.exists() and _stamp_footer_on_layout(lp, canonical_footer, dossier_before["safe_content_box"]):
                            stamped_layouts.append(l_file)

        # 6. Apply chosen color system to all remaining theme*.xml parts.
        themes_updated = _apply_palette_to_all_themes(stage, pal_cfg, font_mode=font_mode)

        # 7. Remap hardcoded <a:srgbClr> colors in kept masters, layouts, and slides.
        masters_dir = stage / "ppt" / "slideMasters"
        if masters_dir.exists():
            for mp in sorted(masters_dir.glob("slideMaster*.xml")):
                _remap_part_hardcoded_colors(
                    mp,
                    orig_master_colors.get(mp.name, {}),
                    new_colors,
                    color_cfg,
                    slide_h,
                    remap_stats,
                )

        layouts_dir = stage / "ppt" / "slideLayouts"
        if layouts_dir.exists():
            for lp in sorted(layouts_dir.glob("slideLayout*.xml")):
                m_name = orig_layout_to_master.get(lp.name)
                _remap_part_hardcoded_colors(
                    lp,
                    orig_master_colors.get(m_name, {}),
                    new_colors,
                    color_cfg,
                    slide_h,
                    remap_stats,
                )

        slides_dir = stage / "ppt" / "slides"
        if slides_dir.exists():
            for sp in sorted(slides_dir.glob("slide*.xml")):
                s_rels_path = slides_dir / "_rels" / f"{sp.name}.rels"
                m_colors = next(iter(orig_master_colors.values()), {})
                if s_rels_path.exists():
                    s_rels = _parse_xml_file(s_rels_path)
                    for r in s_rels.findall(f"{{{NS_REL}}}Relationship"):
                        if r.attrib.get("Type") == SLIDE_LAYOUT_REL:
                            lt = opc_target(r.attrib.get("Target", ""), f"ppt/slides/{sp.name}")
                            if lt:
                                mn = orig_layout_to_master.get(posixpath.basename(lt))
                                if mn in orig_master_colors:
                                    m_colors = orig_master_colors[mn]
                _remap_part_hardcoded_colors(
                    sp,
                    m_colors,
                    new_colors,
                    color_cfg,
                    slide_h,
                    remap_stats,
                )

        # 8. Final clean & pack.
        with contextlib.redirect_stdout(io.StringIO()):
            clean_unused_files(stage)
        pack_pptx(stage, out, compact=True)

        dossier_after = investigate_template(out, target_palette=pal_source, skill_root=skill_root)
        exported_assets = _export_brand_assets(stage, dossier_after, export_assets_dir) if export_assets_dir else []

    # 9. Verify required approved footer statements survived.
    required_stmts = footer_cfg.get("required_statements") or []
    footer_check = _verify_required_footers(out, required_stmts)

    # 10. Validate OOXML compliance against ISO/IEC 29500 XSD schemas.
    validation_passed = None
    if validate:
        with tempfile.TemporaryDirectory(prefix="pptx_val_") as vtmp:
            vstage = Path(vtmp) / "pkg"
            with zipfile.ZipFile(out, "r") as zf:
                safe_extract(zf, vstage)
            validator = PPTXSchemaValidator(vstage, original_file=src, verbose=False)
            validation_passed = bool(validator.validate())

    # Assemble companion template_profile.json for both Python/OOXML and deck_kit.js workflows.
    after_layouts = []
    for l in dossier_after["layouts"]:
        role = role_by_file.get(l["file"], l["suggested_role"])
        after_layouts.append(
            {
                "file": l["file"],
                "name": l["name"],
                "role": role,
                "tone": l["background"]["tone"],
                "has_footer": bool(l["has_footer_placeholder"] or l["footer_texts"] or l["inherits_master_footer"]),
                "placeholders": l["placeholders"],
            }
        )

    primary_footer = footer_cfg.get("canonical_footer") or (dossier_after["footers"][0]["text"] if dossier_after["footers"] else "")
    brand_assets_profile = exported_assets if exported_assets else dossier_after["brand_assets"]
    primary_logo = None
    for a in brand_assets_profile:
        if a.get("zone") != "full-bleed":
            primary_logo = a
            break

    profile = {
        "template_file": str(out),
        "source_official": str(src),
        "normalized_from_potx": normalized_potx,
        "palette_key": pal_key,
        "theme": {
            "name": pal_cfg.get("name", "Swiss Graphite"),
            "headFontFace": dossier_after["masters"][0]["theme"]["major_font"] if dossier_after["masters"] else pal_cfg.get("headFontFace", "Arial"),
            "bodyFontFace": dossier_after["masters"][0]["theme"]["minor_font"] if dossier_after["masters"] else pal_cfg.get("bodyFontFace", "Arial"),
            "border": pal_cfg.get("border", "DCE0E6"),
            "amber": pal_cfg.get("amber", "B45309"),
            "colors": new_colors,
            "colorCycle": pal_cfg.get("colorCycle", [new_colors[f"accent{i}"] for i in range(1, 7)]),
            "focusCycle": pal_cfg.get("focusCycle", [new_colors["accent2"], new_colors["accent6"], new_colors["accent3"], new_colors["accent5"], new_colors["accent4"]]),
        },
        "canvas": dossier_after["canvas"],
        "safe_content_box": dossier_after["safe_content_box"],
        "approved_footers": {
            "primary_footer": primary_footer,
            "all_detected": dossier_after["footers"],
            "stamped_layouts": stamped_layouts,
            "verification": footer_check,
        },
        "layouts": after_layouts,
        "brand_assets": brand_assets_profile,
        "primary_logo": primary_logo,
        "adaptation_summary": {
            "layouts_before": dossier_before["layout_count"],
            "layouts_after": dossier_after["layout_count"],
            "slides_before": dossier_before["slide_count"],
            "slides_after": dossier_after["slide_count"],
            "themes_updated": themes_updated,
            "hardcoded_colors_remapped": remap_stats["remapped_total"],
            "remapped_pairs": remap_stats["pairs"],
            "xsd_validated": validation_passed,
        },
    }

    profile_path = Path(profile_out) if profile_out else out.with_name(f"{out.stem}_profile.json")
    profile_path.parent.mkdir(parents=True, exist_ok=True)
    profile_path.write_text(json.dumps(profile, indent=2) + "\n", encoding="utf-8")

    return {
        "output": str(out),
        "profile_path": str(profile_path),
        "profile": profile,
    }


def build_layout_preview_deck(official_path, out_pptx):
    src = Path(official_path)
    out = Path(out_pptx)
    dossier = investigate_template(src)

    with tempfile.TemporaryDirectory(prefix="pptx_preview_") as tmp:
        stage = Path(tmp) / "pkg"
        with zipfile.ZipFile(src, "r") as zf:
            safe_extract(zf, stage)
        _normalize_potx_content_type(stage)
        _prune_slides(stage, [])
        with contextlib.redirect_stdout(io.StringIO()):
            clean_unused_files(stage)

        for l in dossier["layouts"]:
            with contextlib.redirect_stdout(io.StringIO()):
                dest_slide = create_slide_from_layout(stage, l["file"])
            # Add a subtle corner identification pill so visual review knows which layout is shown.
            sp_path = stage / "ppt" / "slides" / dest_slide
            s_root = _parse_xml_file(sp_path)
            sp_tree = s_root.find(f"{{{NS_P}}}cSld/{{{NS_P}}}spTree")
            if sp_tree is not None:
                label = f"{l['file']} | {l['name']} [{l['suggested_role']}]"
                new_id = str(_next_shape_id(s_root))
                sp = etree.SubElement(sp_tree, f"{{{NS_P}}}sp")
                nv = etree.SubElement(sp, f"{{{NS_P}}}nvSpPr")
                etree.SubElement(nv, f"{{{NS_P}}}cNvPr", id=new_id, name="LayoutPreviewBadge")
                etree.SubElement(nv, f"{{{NS_P}}}cNvSpPr")
                etree.SubElement(nv, f"{{{NS_P}}}nvPr")

                sp_pr = etree.SubElement(sp, f"{{{NS_P}}}spPr")
                xfrm = etree.SubElement(sp_pr, f"{{{NS_A}}}xfrm")
                etree.SubElement(xfrm, f"{{{NS_A}}}off", x=str(int(0.25 * 914400)), y=str(int(0.15 * 914400)))
                etree.SubElement(xfrm, f"{{{NS_A}}}ext", cx=str(int(5.6 * 914400)), cy=str(int(0.32 * 914400)))
                prst = etree.SubElement(sp_pr, f"{{{NS_A}}}prstGeom", prst="rect")
                etree.SubElement(prst, f"{{{NS_A}}}avLst")
                sf = etree.SubElement(sp_pr, f"{{{NS_A}}}solidFill")
                etree.SubElement(sf, f"{{{NS_A}}}srgbClr", val="14171C")

                tx = etree.SubElement(sp, f"{{{NS_P}}}txBody")
                etree.SubElement(tx, f"{{{NS_A}}}bodyPr", lIns="72000", tIns="24000", rIns="72000", bIns="24000", anchor="ctr")
                etree.SubElement(tx, f"{{{NS_A}}}lstStyle")
                p = etree.SubElement(tx, f"{{{NS_A}}}p")
                r = etree.SubElement(p, f"{{{NS_A}}}r")
                rpr = etree.SubElement(r, f"{{{NS_A}}}rPr", lang="en-US", sz="1000", b="1", dirty="0")
                rsf = etree.SubElement(rpr, f"{{{NS_A}}}solidFill")
                etree.SubElement(rsf, f"{{{NS_A}}}srgbClr", val="FFFFFF")
                t = etree.SubElement(r, f"{{{NS_A}}}t")
                t.text = label
                _write_xml_file(sp_path, s_root)

        pack_pptx(stage, out, compact=True)
    return {"output": str(out), "layouts_previewed": len(dossier["layouts"])}


def open_adapted_template(template_pptx, profile_path=None):
    tpl = Path(template_pptx)
    prof_path = Path(profile_path) if profile_path else tpl.with_name(f"{tpl.stem}_profile.json")
    prs = Presentation(str(tpl))
    profile = json.loads(prof_path.read_text(encoding="utf-8")) if prof_path.exists() else None
    return prs, profile


def add_slide_by_role(prs, profile, role_or_name):
    target_name = None
    if profile and profile.get("layouts"):
        for lay in profile["layouts"]:
            if lay.get("role") == role_or_name or lay.get("name", "").lower() == str(role_or_name).lower():
                target_name = lay["name"]
                break
    for master in prs.slide_masters:
        for layout in master.slide_layouts:
            if target_name and layout.name == target_name:
                return prs.slides.add_slide(layout)
            if layout.name.lower() == str(role_or_name).lower():
                return prs.slides.add_slide(layout)
    raise ValueError(f"No layout matching role or name {role_or_name!r} found in template")
