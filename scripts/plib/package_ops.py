import importlib.util
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

import defusedxml.minidom

from office.helpers import rezip, safe_extract
from office.soffice import find_soffice

THEME_COLOR_ORDER = [
    "dk1",
    "lt1",
    "dk2",
    "lt2",
    "accent1",
    "accent2",
    "accent3",
    "accent4",
    "accent5",
    "accent6",
    "hlink",
    "folHlink",
]
HEX6_RE = re.compile(r"^[0-9A-Fa-f]{6}$")
COLOR_SYSTEM_PATH = Path(__file__).resolve().parents[2] / "assets" / "color_system.json"


def load_color_system(skill_root=None):
    path = (Path(skill_root) / "assets" / "color_system.json") if skill_root else COLOR_SYSTEM_PATH
    return json.loads(path.read_text(encoding="utf-8"))


def resolve_palette_cfg(name="default", skill_root=None):
    cs = load_color_system(skill_root)
    palettes = cs["palettes"]
    default_key = cs["defaultPalette"]
    if not name or name == "default":
        return default_key, palettes[default_key]
    if name in palettes:
        return name, palettes[name]
    norm = re.sub(r"[^a-z0-9]", "", str(name).lower())
    for key, pal in palettes.items():
        k_low = key.lower()
        n_low = re.sub(r"[^a-z0-9]", "", pal["name"].lower())
        if k_low == norm or n_low == norm or k_low.startswith(norm):
            return key, pal
    raise ValueError(f"Unknown palette {name!r}. Available: {', '.join(palettes.keys())}")


def format_palettes_text(cs):
    default_key = cs["defaultPalette"]
    lines = [
        f"Default palette: {default_key} ({cs['palettes'][default_key]['name']}) | Highlight: #{cs['highlight']}",
        f"Selection rationale: {cs.get('selectionRationale', '')}",
        "",
    ]
    for key, pal in cs["palettes"].items():
        marker = " [DEFAULT]" if key == default_key else ""
        cc = " ".join(f"#{c}" for c in pal["colorCycle"])
        fc = " ".join(f"#{c}" for c in pal["focusCycle"])
        c = pal["colors"]
        lines.append(f"- {key} ({pal['name']}){marker}: {pal.get('tagline', '')}")
        lines.append(f"    Neutrals: dk1=#{c['dk1']} dk2=#{c['dk2']} lt1=#{c['lt1']} lt2=#{c['lt2']} border=#{pal['border']}")
        lines.append(f"    CC (6):   {cc}")
        lines.append(f"    Focus CC: {fc} (+ #{c['accent1']} focal)")
    return "\n".join(lines)


def check_status(skill_root):
    root = Path(skill_root)
    py_mods = {}
    for mod in ("lxml", "PIL", "defusedxml", "pptx"):
        py_mods[mod] = importlib.util.find_spec(mod) is not None

    node_bin = shutil.which("node")
    node_ver = None
    if node_bin:
        res = subprocess.run([node_bin, "--version"], capture_output=True, text=True)
        if res.returncode == 0:
            node_ver = res.stdout.strip()

    node_mods = {}
    nm_dir = root / "node_modules"
    for pkg in ("pptxgenjs", "jszip", "react-icons", "sharp"):
        node_mods[pkg] = (nm_dir / pkg).exists()

    soffice_bin = find_soffice()
    pdftoppm_bin = shutil.which("pdftoppm")
    fc_list_bin = shutil.which("fc-list")

    fonts_found = []
    if fc_list_bin:
        res = subprocess.run([fc_list_bin, ":", "family"], capture_output=True, text=True)
        if res.returncode == 0:
            families = {line.strip().lower() for line in res.stdout.splitlines() if line.strip()}
            for want in ("Liberation Sans", "Liberation Serif", "Liberation Mono", "Carlito", "Caladea", "DejaVu Sans", "Arial"):
                if any(want.lower() in f for f in families):
                    fonts_found.append(want)

    vision_candidates = [
        root.parent / "vision_skill" / "scripts" / "vision.py",
        Path.cwd() / "skills" / "vision_skill" / "scripts" / "vision.py",
    ]
    vision_path = None
    for c in vision_candidates:
        if c.exists():
            vision_path = str(c)
            break

    return {
        "skill_root": str(root),
        "python": sys.version.split()[0],
        "python_modules": py_mods,
        "node": node_ver,
        "node_modules": node_mods,
        "soffice": soffice_bin,
        "pdftoppm": pdftoppm_bin,
        "safe_fonts_installed": fonts_found,
        "vision_skill": vision_path,
        "ready_for_build": bool(node_ver and all(node_mods.values()) and py_mods["lxml"] and py_mods["defusedxml"]),
        "ready_for_audit": bool(py_mods["pptx"] and py_mods["PIL"] and py_mods["lxml"]),
        "ready_for_render": bool(soffice_bin and pdftoppm_bin),
    }


def format_status(st):
    lines = [
        f"pptx_skill root: {st['skill_root']}",
        f"Python: {st['python']} | " + ", ".join(f"{k}={'ok' if v else 'MISSING'}" for k, v in st["python_modules"].items()),
        f"Node: {st['node'] or 'MISSING'} | " + ", ".join(f"{k}={'ok' if v else 'MISSING'}" for k, v in st["node_modules"].items()),
        f"LibreOffice (soffice): {st['soffice'] or 'MISSING (set PPTX_SOFFICE or install portable AppImage)'}",
        f"pdftoppm: {st['pdftoppm'] or 'MISSING'}",
        f"Installed safe fonts: {', '.join(st['safe_fonts_installed']) or 'none detected'}",
        f"vision_skill: {st['vision_skill'] or 'not found in sibling skills/'}",
        f"Capabilities: build={'YES' if st['ready_for_build'] else 'NO'}, audit={'YES' if st['ready_for_audit'] else 'NO'}, render={'YES' if st['ready_for_render'] else 'NO'}",
    ]
    return "\n".join(lines)


def _pretty_print_xml(path):
    raw = path.read_text(encoding="utf-8")
    dom = defusedxml.minidom.parseString(raw.encode("utf-8"))
    pretty = dom.toprettyxml(indent="  ", encoding="utf-8").decode("utf-8")
    # Remove blank lines introduced by toprettyxml on already-indented docs.
    cleaned = "\n".join(line for line in pretty.splitlines() if line.strip()) + "\n"
    path.write_text(cleaned, encoding="utf-8")


def _compact_xml(path):
    raw = path.read_text(encoding="utf-8")
    dom = defusedxml.minidom.parseString(raw.encode("utf-8"))

    def strip_ws(node):
        if node.nodeType == node.ELEMENT_NODE and node.tagName.endswith(":t"):
            return
        to_remove = []
        for child in list(node.childNodes):
            if child.nodeType == child.TEXT_NODE and not child.data.strip():
                to_remove.append(child)
            elif child.nodeType == child.ELEMENT_NODE:
                strip_ws(child)
        for child in to_remove:
            node.removeChild(child)

    strip_ws(dom.documentElement)
    compact = dom.toxml(encoding="utf-8").decode("utf-8")
    path.write_text(compact, encoding="utf-8")


def unpack_pptx(pptx_path, dest_dir, pretty=True):
    src = Path(pptx_path)
    dst = Path(dest_dir)
    if dst.exists():
        shutil.rmtree(dst)
    dst.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(src, "r") as zf:
        safe_extract(zf, dst)
    xml_count = 0
    if pretty:
        for p in dst.rglob("*"):
            if p.is_file() and p.suffix.lower() in (".xml", ".rels"):
                try:
                    _pretty_print_xml(p)
                    xml_count += 1
                except Exception:
                    pass
    return {"dest": str(dst), "xml_pretty_printed": xml_count}


def pack_pptx(src_dir, out_pptx, compact=True):
    src = Path(src_dir)
    out = Path(out_pptx)
    with tempfile.TemporaryDirectory(prefix="pptx_pack_") as tmp:
        stage = Path(tmp) / "pkg"
        shutil.copytree(src, stage)
        if compact:
            for p in stage.rglob("*"):
                if p.is_file() and p.suffix.lower() in (".xml", ".rels"):
                    try:
                        _compact_xml(p)
                    except Exception:
                        pass
        out.parent.mkdir(parents=True, exist_ok=True)
        rezip(stage, out)
    return str(out)


def _norm_hex(val):
    s = str(val).strip().lstrip("#").upper()
    if not HEX6_RE.match(s):
        raise ValueError(f"Expected 6-digit hex color, got {val!r}")
    return s


def apply_theme_python(pptx_path, theme_cfg, out_path=None):
    src = Path(pptx_path)
    dst = Path(out_path) if out_path else src
    _, default_pal = resolve_palette_cfg("default")
    colors = theme_cfg.get("colors") or {}
    name = theme_cfg.get("name") or default_pal["name"]
    fonts = theme_cfg.get("fonts") or {}
    major_font = fonts.get("major") or theme_cfg.get("majorFont") or theme_cfg.get("headFontFace") or default_pal.get("headFontFace", "Arial")
    minor_font = fonts.get("minor") or theme_cfg.get("minorFont") or theme_cfg.get("bodyFontFace") or default_pal.get("bodyFontFace", "Arial")

    defaults = default_pal["colors"]
    resolved = {slot: _norm_hex(colors.get(slot, defaults[slot])) for slot in THEME_COLOR_ORDER}

    with tempfile.TemporaryDirectory(prefix="pptx_theme_") as tmp:
        stage = Path(tmp) / "pkg"
        with zipfile.ZipFile(src, "r") as zf:
            safe_extract(zf, stage)

        theme_files = sorted((stage / "ppt" / "theme").glob("theme*.xml"))
        if not theme_files:
            raise FileNotFoundError("No ppt/theme/theme*.xml found in deck")
        theme_xml_path = theme_files[0]
        xml_text = theme_xml_path.read_text(encoding="utf-8")

        clr_inner = "".join(f'<a:{slot}><a:srgbClr val="{resolved[slot]}"/></a:{slot}>' for slot in THEME_COLOR_ORDER)
        clr_block = f'<a:clrScheme name="{name}">{clr_inner}</a:clrScheme>'
        xml_text = re.sub(r"<a:clrScheme\b[^>]*>.*?</a:clrScheme>", clr_block, xml_text, flags=re.S)
        xml_text = re.sub(r'(<a:theme\b[^>]*\bname=")[^"]*(")', rf"\g<1>{name}\g<2>", xml_text, count=1)
        xml_text = re.sub(r'(<a:fontScheme\b[^>]*\bname=")[^"]*(")', rf"\g<1>{name}\g<2>", xml_text, count=1)

        def replace_latin(block_tag, typeface):
            nonlocal xml_text
            pattern = rf"(<a:{block_tag}\b[^>]*>.*?<a:latin\b[^>]*\btypeface=\")[^\"]*(\".*?</a:{block_tag}>)"
            xml_text = re.sub(pattern, rf"\g<1>{typeface}\g<2>", xml_text, count=1, flags=re.S)

        replace_latin("majorFont", major_font)
        replace_latin("minorFont", minor_font)
        theme_xml_path.write_text(xml_text, encoding="utf-8")

        # Repair pptxgenjs chart crossesAt bug if present.
        charts_dir = stage / "ppt" / "charts"
        if charts_dir.exists():
            for chart_xml in charts_dir.glob("chart*.xml"):
                ctxt = chart_xml.read_text(encoding="utf-8")
                fixed = ctxt.replace('<c:crossesAt val="autoZero"/>', '<c:crosses val="autoZero"/>')
                if fixed != ctxt:
                    chart_xml.write_text(fixed, encoding="utf-8")

        dst.parent.mkdir(parents=True, exist_ok=True)
        rezip(stage, dst)
    return str(dst)


def apply_theme_cli(skill_root, pptx_path, theme_source="default", out_path=None):
    src_path = Path(theme_source) if theme_source else None
    temp_theme_file = None
    if src_path and src_path.exists() and src_path.is_file():
        theme_cfg = json.loads(src_path.read_text(encoding="utf-8"))
        theme_json_arg = str(src_path)
    else:
        _, theme_cfg = resolve_palette_cfg(theme_source or "default", skill_root)
        tf = tempfile.NamedTemporaryFile("w", suffix=".json", prefix="pptx_theme_cfg_", delete=False, encoding="utf-8")
        json.dump(theme_cfg, tf)
        tf.close()
        temp_theme_file = Path(tf.name)
        theme_json_arg = str(temp_theme_file)

    try:
        js_script = Path(skill_root) / "scripts" / "js" / "apply_theme.js"
        node_bin = shutil.which("node")
        nm_jszip = Path(skill_root) / "node_modules" / "jszip"
        has_custom_fonts = bool(theme_cfg.get("fonts") or theme_cfg.get("majorFont") or theme_cfg.get("minorFont") or theme_cfg.get("headFontFace") or theme_cfg.get("bodyFontFace"))
        # Note: apply_theme.js writes clrScheme and theme/fontScheme names; apply_theme_python also
        # updates <a:latin typeface="..."/> when fonts are specified. Use Node when no font swap is
        # requested or follow up with font alignment via Python when needed.
        if node_bin and js_script.exists() and nm_jszip.exists() and not has_custom_fonts:
            cmd = [node_bin, str(js_script), str(pptx_path), theme_json_arg]
            if out_path:
                cmd.append(str(out_path))
            res = subprocess.run(cmd, capture_output=True, text=True)
            if res.returncode == 0:
                return {"backend": "node", "output": str(out_path or pptx_path), "stdout": res.stdout.strip()}
        if node_bin and js_script.exists() and nm_jszip.exists():
            cmd = [node_bin, str(js_script), str(pptx_path), theme_json_arg]
            if out_path:
                cmd.append(str(out_path))
            res = subprocess.run(cmd, capture_output=True, text=True)
            if res.returncode == 0:
                target = out_path or pptx_path
                apply_theme_python(target, theme_cfg, target)
                return {"backend": "node", "output": str(target), "stdout": res.stdout.strip()}
        out = apply_theme_python(pptx_path, theme_cfg, out_path)
        return {"backend": "python", "output": out, "stdout": ""}
    finally:
        if temp_theme_file and temp_theme_file.exists():
            temp_theme_file.unlink()
