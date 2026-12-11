#!/usr/bin/env python3
import json
import subprocess
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

from lxml import etree
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Inches, Pt

SKILL_ROOT = Path(__file__).resolve().parent.parent
SCRIPTS_DIR = SKILL_ROOT / "scripts"
CLI = SCRIPTS_DIR / "pptx_tool.py"
DEMO_JS = SKILL_ROOT / "examples" / "demo_deck.js"
NEUTRAL_TEMPLATE = SKILL_ROOT / "assets" / "neutral-template.pptx"

if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from plib.audit import audit_deck
from plib.inspect_text import inspect_deck
from plib.package_ops import apply_theme_python
from plib.render_review import build_montage
from plib.template_ops import (
    POTX_MAIN_CT,
    PPTX_MAIN_CT,
    add_slide_by_role,
    open_adapted_template,
)


def run_cli(*args):
    return subprocess.run(
        [sys.executable, str(CLI)] + list(args),
        capture_output=True,
        text=True,
    )


def make_flawed_deck(path):
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]
    slide = prs.slides.add_slide(blank)

    # 1. Title with trailing period + unsafe font.
    tb_title = slide.shapes.add_textbox(Inches(0.6), Inches(0.4), Inches(10.0), Inches(0.7))
    p = tb_title.text_frame.paragraphs[0]
    r = p.add_run()
    r.text = "Bad slide title ends with a period."
    r.font.size = Pt(22)
    r.font.name = "Papyrus"

    # 2. Intentional vertical overflow box.
    tb_ov = slide.shapes.add_textbox(Inches(0.6), Inches(1.4), Inches(3.0), Inches(0.4))
    tf_ov = tb_ov.text_frame
    tf_ov.word_wrap = True
    p_ov = tf_ov.paragraphs[0]
    r_ov = p_ov.add_run()
    r_ov.text = "This intentionally long paragraph contains far too many words for a tiny " "0.4 inch box and must trigger a deterministic TEXT_OVERFLOW error during audit."
    r_ov.font.size = Pt(14)
    r_ov.font.name = "Arial"

    # 3. Two overlapping foreground text boxes + placeholder text.
    tb_a = slide.shapes.add_textbox(Inches(4.5), Inches(1.5), Inches(3.2), Inches(1.0))
    pa = tb_a.text_frame.paragraphs[0]
    ra = pa.add_run()
    ra.text = "Foreground Box A with TBD marker"
    ra.font.size = Pt(14)
    ra.font.name = "Arial"

    tb_b = slide.shapes.add_textbox(Inches(5.5), Inches(1.8), Inches(3.2), Inches(1.0))
    pb = tb_b.text_frame.paragraphs[0]
    rb = pb.add_run()
    rb.text = "Foreground Box B colliding with A"
    rb.font.size = Pt(14)
    rb.font.name = "Arial"

    # 4. Out-of-bounds shape.
    tb_oob = slide.shapes.add_textbox(Inches(12.2), Inches(3.5), Inches(2.2), Inches(0.8))
    po = tb_oob.text_frame.paragraphs[0]
    ro = po.add_run()
    ro.text = "Extends off right edge"
    ro.font.size = Pt(12)
    ro.font.name = "Arial"

    # 5. Double bullet (OOXML buChar + literal bullet glyph) + small font.
    tb_bul = slide.shapes.add_textbox(Inches(0.6), Inches(4.5), Inches(5.0), Inches(1.2))
    p_bul = tb_bul.text_frame.paragraphs[0]
    ppr = p_bul._p.get_or_add_pPr()
    etree.SubElement(ppr, "{http://schemas.openxmlformats.org/drawingml/2006/main}buChar", char="\u2022")
    r_bul = p_bul.add_run()
    r_bul.text = "\u2022 Duplicate bullet text in tiny font"
    r_bul.font.size = Pt(7.5)
    r_bul.font.name = "Arial"
    r_bul.font.color.rgb = RGBColor(0x11, 0x18, 0x27)

    prs.save(str(path))
    return path


class TestPptxSkill(unittest.TestCase):
    def test_status_json(self):
        res = run_cli("status", "--json")
        self.assertEqual(res.returncode, 0, res.stderr)
        data = json.loads(res.stdout)
        self.assertTrue(data["ready_for_build"])
        self.assertTrue(data["ready_for_audit"])
        self.assertTrue(data["python_modules"]["pptx"])
        self.assertTrue(data["node_modules"]["pptxgenjs"])

    def test_demo_deck_end_to_end(self):
        with tempfile.TemporaryDirectory(prefix="pptx_skill_test_") as tmp:
            out_pptx = Path(tmp) / "demo.pptx"
            node_res = subprocess.run(
                ["node", str(DEMO_JS), str(out_pptx)],
                capture_output=True,
                text=True,
            )
            self.assertEqual(node_res.returncode, 0, node_res.stderr)
            self.assertTrue(out_pptx.exists())

            # ISO/IEC 29500 XSD validation.
            val_res = run_cli("validate", str(out_pptx))
            self.assertEqual(val_res.returncode, 0, val_res.stdout + val_res.stderr)

            # Inspect metadata and theme injection.
            ins_res = run_cli("inspect", str(out_pptx), "--json")
            self.assertEqual(ins_res.returncode, 0, ins_res.stderr)
            info = json.loads(ins_res.stdout)
            self.assertEqual(info["slide_count"], 6)
            self.assertEqual(info["theme"]["name"], "Swiss Graphite")
            self.assertEqual(info["theme"]["major_font"], "Arial")
            self.assertEqual(info["theme"]["colors"]["dk1"], "#14171C")
            self.assertEqual(info["theme"]["colors"]["accent1"], "#FF4400")
            self.assertEqual(info["theme"]["colors"]["accent2"], "#1B365D")
            self.assertEqual(info["theme"]["colors"]["accent3"], "#0D7A7E")
            self.assertEqual(info["theme"]["colors"]["accent4"], "#E2A832")
            self.assertEqual(info["theme"]["colors"]["accent5"], "#5C85B8")
            self.assertEqual(info["theme"]["colors"]["accent6"], "#8792A0")
            self.assertIn("Reliability Priorities", info["slides"][0]["title"])
            self.assertIn("Three platform investments", info["slides"][1]["title"])

            # Verify Focus Mode chart XML colors: 2025=Prussian Navy (#1B365D), 2026=#FF4400.
            with zipfile.ZipFile(out_pptx, "r") as zf:
                chart_xml = zf.read("ppt/charts/chart1.xml").decode("utf-8")
            self.assertIn('val="1B365D"', chart_xml)
            self.assertIn('val="FF4400"', chart_xml)

            # Text extraction + clean placeholder scan.
            txt_res = run_cli("text", str(out_pptx), "--check-placeholders")
            self.assertEqual(txt_res.returncode, 0, txt_res.stderr)
            self.assertIn("Edge API", txt_res.stdout)
            self.assertIn("Notes:", txt_res.stdout)

            # Strict audit passes with zero errors and zero warnings.
            aud_res = run_cli("audit", str(out_pptx), "--strict", "--json")
            self.assertEqual(aud_res.returncode, 0, aud_res.stdout + aud_res.stderr)
            aud = json.loads(aud_res.stdout)
            self.assertEqual(aud["counts"]["ERROR"], 0)
            self.assertEqual(aud["counts"]["WARN"], 0)

    def test_audit_catches_intentional_defects(self):
        with tempfile.TemporaryDirectory(prefix="pptx_audit_test_") as tmp:
            bad = make_flawed_deck(Path(tmp) / "bad.pptx")
            report = audit_deck(bad)
            codes = {f["code"] for f in report["findings"]}
            self.assertFalse(report["passed"])
            for expected in (
                "TITLE_TRAILING_PERIOD",
                "UNSAFE_FONT",
                "TEXT_OVERFLOW",
                "SHAPE_OVERLAP",
                "PLACEHOLDER_TEXT",
                "OUT_OF_BOUNDS",
                "DOUBLE_BULLET",
                "SMALL_FONT",
            ):
                self.assertIn(expected, codes, f"Missing expected audit code {expected}; got {codes}")

            # Verify CLI text --check-placeholders returns non-zero on TBD.
            txt_res = run_cli("text", str(bad), "--check-placeholders")
            self.assertNotEqual(txt_res.returncode, 0)

    def test_theme_injection_node_and_python(self):
        with tempfile.TemporaryDirectory(prefix="pptx_theme_test_") as tmp:
            tmp_dir = Path(tmp)
            theme_json = tmp_dir / "custom_theme.json"
            cfg = {
                "name": "Forest Custom",
                "majorFont": "Georgia",
                "minorFont": "Arial",
                "colors": {
                    "dk1": "1A2E1A",
                    "lt1": "FFFFFF",
                    "dk2": "3F5742",
                    "lt2": "F3F6F2",
                    "accent1": "2C5F2D",
                    "accent2": "5F8D4E",
                    "accent3": "A4BE7B",
                    "accent4": "B45309",
                    "accent5": "991B1B",
                    "accent6": "64748B",
                    "hlink": "2C5F2D",
                    "folHlink": "3F5742",
                },
            }
            theme_json.write_text(json.dumps(cfg), encoding="utf-8")

            # Node backend via CLI on bundled neutral template.
            out_node = tmp_dir / "themed_node.pptx"
            res = run_cli("theme", str(NEUTRAL_TEMPLATE), str(theme_json), "-o", str(out_node))
            self.assertEqual(res.returncode, 0, res.stderr)
            info_node = inspect_deck(out_node)
            self.assertEqual(info_node["theme"]["name"], "Forest Custom")
            self.assertEqual(info_node["theme"]["colors"]["accent1"], "#2C5F2D")
            self.assertEqual(run_cli("validate", str(out_node)).returncode, 0)

            # Pure-Python backend directly with custom config.
            out_py = tmp_dir / "themed_py.pptx"
            apply_theme_python(NEUTRAL_TEMPLATE, cfg, out_py)
            info_py = inspect_deck(out_py)
            self.assertEqual(info_py["theme"]["name"], "Forest Custom")
            self.assertEqual(info_py["theme"]["major_font"], "Georgia")
            self.assertEqual(info_py["theme"]["colors"]["dk1"], "#1A2E1A")
            self.assertEqual(run_cli("validate", str(out_py)).returncode, 0)

            # Verify pure-Python fallback defaults match Swiss Graphite (#FF4400).
            out_def = tmp_dir / "themed_default_py.pptx"
            apply_theme_python(NEUTRAL_TEMPLATE, {}, out_def)
            info_def = inspect_deck(out_def)
            self.assertEqual(info_def["theme"]["name"], "Swiss Graphite")
            self.assertEqual(info_def["theme"]["colors"]["dk1"], "#14171C")
            self.assertEqual(info_def["theme"]["colors"]["accent1"], "#FF4400")
            self.assertEqual(run_cli("validate", str(out_def)).returncode, 0)

    def test_color_system_and_cc(self):
        # 1. CLI palettes reports Swiss Graphite as default and all 5 palettes use #FF4400 highlight.
        res = run_cli("palettes", "--json")
        self.assertEqual(res.returncode, 0, res.stderr)
        cs = json.loads(res.stdout)
        self.assertEqual(cs["defaultPalette"], "swissGraphite")
        self.assertEqual(cs["highlight"], "FF4400")
        self.assertEqual(len(cs["palettes"]), 5)
        for key, pal in cs["palettes"].items():
            self.assertEqual(pal["colors"]["accent1"], "FF4400", f"{key} accent1 must be FF4400")
            self.assertEqual(pal["colorCycle"][0], "FF4400", f"{key} CC[0] must be FF4400")
            self.assertEqual(len(pal["colorCycle"]), 6)

        # 2. Bundled neutral-template.pptx ships pre-themed with Swiss Graphite and passes XSD.
        info_tpl = inspect_deck(NEUTRAL_TEMPLATE)
        self.assertEqual(info_tpl["theme"]["name"], "Swiss Graphite")
        self.assertEqual(info_tpl["theme"]["colors"]["accent1"], "#FF4400")
        self.assertEqual(info_tpl["theme"]["colors"]["dk1"], "#14171C")
        self.assertEqual(run_cli("validate", str(NEUTRAL_TEMPLATE)).returncode, 0)

        # 3. Node deck_kit exposes matching default palette, CC, focusCycle, and resolves all 5 palettes.
        probe = (
            "const k = require('./scripts/js/deck_kit.js');"
            "const keys = Object.keys(k.PALETTES);"
            "const d = k.createDeck();"
            "console.log(JSON.stringify({"
            "def: k.DEFAULT_PALETTE, name: d.theme.name, cc: d.CC, "
            "focus2: d.resolveSeriesColors(2, {focusSeries: 'last'}), "
            "keys}));"
        )
        node_res = subprocess.run(
            ["node", "-e", probe],
            cwd=str(SKILL_ROOT),
            capture_output=True,
            text=True,
        )
        self.assertEqual(node_res.returncode, 0, node_res.stderr)
        out = json.loads(node_res.stdout)
        self.assertEqual(out["def"], "swissGraphite")
        self.assertEqual(out["name"], "Swiss Graphite")
        self.assertEqual(out["cc"], ["FF4400", "1B365D", "0D7A7E", "E2A832", "5C85B8", "8792A0"])
        self.assertEqual(out["focus2"], ["1B365D", "FF4400"])
        self.assertEqual(len(out["keys"]), 5)

    def test_unpack_add_slide_clean_pack_roundtrip(self):
        with tempfile.TemporaryDirectory(prefix="pptx_pkg_test_") as tmp:
            tmp_dir = Path(tmp)
            unpacked = tmp_dir / "unpacked"
            repacked = tmp_dir / "repacked.pptx"

            orig_slides = inspect_deck(NEUTRAL_TEMPLATE)["slide_count"]

            r_unp = run_cli("unpack", str(NEUTRAL_TEMPLATE), str(unpacked))
            self.assertEqual(r_unp.returncode, 0, r_unp.stderr)
            self.assertTrue((unpacked / "ppt" / "presentation.xml").exists())

            r_add = run_cli("add-slide", str(unpacked), "slide1.xml", "--after", "slide1.xml")
            self.assertEqual(r_add.returncode, 0, r_add.stdout + r_add.stderr)

            r_cln = run_cli("clean", str(unpacked))
            self.assertEqual(r_cln.returncode, 0, r_cln.stdout + r_cln.stderr)

            r_pck = run_cli("pack", str(unpacked), str(repacked), "--validate", "--original", str(NEUTRAL_TEMPLATE))
            self.assertEqual(r_pck.returncode, 0, r_pck.stdout + r_pck.stderr)
            self.assertEqual(inspect_deck(repacked)["slide_count"], orig_slides + 1)

    def test_montage_and_review_prepare_only(self):
        with tempfile.TemporaryDirectory(prefix="pptx_vis_test_") as tmp:
            tmp_dir = Path(tmp)
            slides_dir = tmp_dir / "slides"
            slides_dir.mkdir()
            for i in range(1, 5):
                im = Image.new("RGB", (640, 360), (20 * i, 40 * i, 80 + 25 * i))
                im.save(slides_dir / f"slide-{i:02d}.png")

            montage_out = tmp_dir / "montage.png"
            build_montage(sorted(slides_dir.glob("slide-*.png")), montage_out, cols=2, thumb_w=320)
            self.assertTrue(montage_out.exists())
            with Image.open(montage_out) as m:
                self.assertGreater(m.width, 640)
                self.assertGreater(m.height, 360)

            review_dir = tmp_dir / "review"
            r_rev = run_cli(
                "review",
                str(NEUTRAL_TEMPLATE),
                "-o",
                str(review_dir),
                "--slides-dir",
                str(slides_dir),
            )
            self.assertEqual(r_rev.returncode, 0, r_rev.stderr)
            meta = json.loads(r_rev.stdout)
            self.assertEqual(meta["slides_found"], 4)
            self.assertFalse(meta["executed"])
            self.assertTrue((review_dir / "vision_batch.json").exists())
            self.assertTrue((review_dir / "montage.png").exists())
            batch = json.loads((review_dir / "vision_batch.json").read_text(encoding="utf-8"))
            self.assertEqual(len(batch), 4)
            self.assertEqual(batch[0]["id"], "slide_01")

    def _build_corporate_official(self, out_path, as_potx=False):
        out_path = Path(out_path)
        tmp_dir = out_path.parent
        logo_png = tmp_dir / "corp_logo.png"
        slide_img = tmp_dir / "disposable_sample.png"
        Image.new("RGBA", (240, 80), (0, 51, 102, 255)).save(logo_png)
        Image.new("RGB", (320, 180), (180, 180, 180)).save(slide_img)

        prs = Presentation()
        prs.slide_width = Inches(13.333)
        prs.slide_height = Inches(7.5)

        content_layout = prs.slide_layouts[1]

        # Sample slides: cover, instructional guidelines slide (with disposable image), content sample.
        s1 = prs.slides.add_slide(prs.slide_layouts[0])
        if s1.shapes.title:
            s1.shapes.title.text = "Acme Annual Template"

        s2 = prs.slides.add_slide(content_layout)
        if s2.shapes.title:
            s2.shapes.title.text = "How to use this template: Color Palette & Guidelines"
        s2.shapes.add_picture(str(slide_img), Inches(1.0), Inches(2.0), width=Inches(3.2), height=Inches(1.8))

        s3 = prs.slides.add_slide(content_layout)
        if s3.shapes.title:
            s3.shapes.title.text = "Sample Content Slide"

        raw_path = tmp_dir / "raw_official.pptx"
        prs.save(str(raw_path))

        # Apply legacy corporate blue theme + proprietary non-safe font to theme1.xml.
        legacy_cfg = {
            "name": "Acme Legacy Blue",
            "headFontFace": "Acme Corporate Sans",
            "bodyFontFace": "Acme Corporate Sans",
            "colors": {
                "dk1": "122030",
                "lt1": "FFFFFF",
                "dk2": "4A5568",
                "lt2": "EDF2F7",
                "accent1": "003366",
                "accent2": "0077AA",
                "accent3": "2E8540",
                "accent4": "D97706",
                "accent5": "6B46C1",
                "accent6": "718096",
                "hlink": "0077AA",
                "folHlink": "4A5568",
            },
        }
        themed_path = tmp_dir / "themed_official.pptx"
        apply_theme_python(raw_path, legacy_cfg, themed_path)

        # Inject authentic corporate master footer, master logo, and layout hardcoded brand shapes into OOXML.
        ns_p = "http://schemas.openxmlformats.org/presentationml/2006/main"
        ns_a = "http://schemas.openxmlformats.org/drawingml/2006/main"
        ns_r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        ns_rel = "http://schemas.openxmlformats.org/package/2006/relationships"
        ns_ct = "http://schemas.openxmlformats.org/package/2006/content-types"

        footer_sp_xml = (
            f'<p:sp xmlns:p="{ns_p}" xmlns:a="{ns_a}">'
            "  <p:nvSpPr>"
            '    <p:cNvPr id="901" name="ApprovedComplianceFooter"/>'
            '    <p:cNvSpPr txBox="1"/>'
            "    <p:nvPr/>"
            "  </p:nvSpPr>"
            "  <p:spPr>"
            '    <a:xfrm><a:off x="502920" y="6446520"/><a:ext cx="9601200" cy="292608"/></a:xfrm>'
            '    <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
            "    <a:noFill/>"
            "  </p:spPr>"
            "  <p:txBody>"
            '    <a:bodyPr wrap="square"/>'
            "    <a:lstStyle/>"
            "    <a:p><a:r>"
            '      <a:rPr lang="en-US" sz="850" dirty="0">'
            '        <a:solidFill><a:srgbClr val="4A5568"/></a:solidFill>'
            '        <a:latin typeface="Acme Corporate Sans"/>'
            "      </a:rPr>"
            "      <a:t>© 2026 Acme Corp. Proprietary - Export Controlled (EAR99)</a:t>"
            "    </a:r></a:p>"
            "  </p:txBody>"
            "</p:sp>"
        )

        logo_pic_xml = (
            f'<p:pic xmlns:p="{ns_p}" xmlns:a="{ns_a}" xmlns:r="{ns_r}">'
            "  <p:nvPicPr>"
            '    <p:cNvPr id="902" name="CorpMasterLogo"/>'
            '    <p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr>'
            "    <p:nvPr/>"
            "  </p:nvPicPr>"
            "  <p:blipFill>"
            '    <a:blip r:embed="rId99"/>'
            "    <a:stretch><a:fillRect/></a:stretch>"
            "  </p:blipFill>"
            "  <p:spPr>"
            '    <a:xfrm><a:off x="10744200" y="201168"/><a:ext cx="960120" cy="320040"/></a:xfrm>'
            '    <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
            "  </p:spPr>"
            "</p:pic>"
        )

        brand_bar_xml = (
            f'<p:sp xmlns:p="{ns_p}" xmlns:a="{ns_a}">'
            "  <p:nvSpPr>"
            '    <p:cNvPr id="903" name="LegacyBrandRule"/>'
            "    <p:cNvSpPr/>"
            "    <p:nvPr/>"
            "  </p:nvSpPr>"
            "  <p:spPr>"
            '    <a:xfrm><a:off x="502920" y="1207008"/><a:ext cx="11155680" cy="45720"/></a:xfrm>'
            '    <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
            '    <a:solidFill><a:srgbClr val="003366"/></a:solidFill>'
            "    <a:ln><a:noFill/></a:ln>"
            "  </p:spPr>"
            "</p:sp>"
        )

        protected_dot_xml = (
            f'<p:sp xmlns:p="{ns_p}" xmlns:a="{ns_a}">'
            "  <p:nvSpPr>"
            '    <p:cNvPr id="904" name="ProtectedTrademarkDot"/>'
            "    <p:cNvSpPr/>"
            "    <p:nvPr/>"
            "  </p:nvSpPr>"
            "  <p:spPr>"
            '    <a:xfrm><a:off x="502920" y="228600"/><a:ext cx="164592" cy="164592"/></a:xfrm>'
            '    <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
            '    <a:solidFill><a:srgbClr val="CC1122"/></a:solidFill>'
            "    <a:ln><a:noFill/></a:ln>"
            "  </p:spPr>"
            "</p:sp>"
        )

        with zipfile.ZipFile(themed_path, "r") as zin, zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as zout:
            existing_names = set(zin.namelist())
            for info in zin.infolist():
                data = zin.read(info.filename)
                if info.filename == "ppt/slideMasters/slideMaster1.xml":
                    root = etree.fromstring(data)
                    sp_tree = root.find(f"{{{ns_p}}}cSld/{{{ns_p}}}spTree")
                    sp_tree.append(etree.fromstring(footer_sp_xml.encode("utf-8")))
                    sp_tree.append(etree.fromstring(logo_pic_xml.encode("utf-8")))
                    data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
                elif info.filename == "ppt/slideMasters/_rels/slideMaster1.xml.rels":
                    root = etree.fromstring(data)
                    etree.SubElement(
                        root,
                        f"{{{ns_rel}}}Relationship",
                        Id="rId99",
                        Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
                        Target="../media/corp_logo.png",
                    )
                    data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
                elif info.filename == "ppt/slideLayouts/slideLayout2.xml":
                    root = etree.fromstring(data)
                    sp_tree = root.find(f"{{{ns_p}}}cSld/{{{ns_p}}}spTree")
                    sp_tree.append(etree.fromstring(brand_bar_xml.encode("utf-8")))
                    sp_tree.append(etree.fromstring(protected_dot_xml.encode("utf-8")))
                    data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
                elif info.filename == "[Content_Types].xml":
                    root = etree.fromstring(data)
                    has_png = any(e.attrib.get("Extension", "").lower() == "png" for e in root.findall(f"{{{ns_ct}}}Default"))
                    if not has_png:
                        etree.SubElement(root, f"{{{ns_ct}}}Default", Extension="png", ContentType="image/png")
                    data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
                    if as_potx:
                        data = data.replace(PPTX_MAIN_CT.encode("utf-8"), POTX_MAIN_CT.encode("utf-8"))
                zout.writestr(info, data)
            if "ppt/media/corp_logo.png" not in existing_names:
                zout.writestr("ppt/media/corp_logo.png", logo_png.read_bytes())

        return out_path

    def test_official_template_inspect_adapt_and_python_authoring(self):
        with tempfile.TemporaryDirectory(prefix="pptx_official_test_") as tmp:
            tmp_dir = Path(tmp)
            official = self._build_corporate_official(tmp_dir / "official.pptx")
            plan_path = tmp_dir / "template_plan.json"
            adapted = tmp_dir / "template.pptx"
            profile_path = tmp_dir / "template_profile.json"
            assets_dir = tmp_dir / "template_assets"

            # 1. Inspect official.pptx and emit starter plan.
            r_ins = run_cli("template-inspect", str(official), "--json", "--init-plan", str(plan_path))
            self.assertEqual(r_ins.returncode, 0, r_ins.stderr)
            dossier = json.loads(r_ins.stdout)
            self.assertEqual(dossier["canvas"]["deck_kit_layout"], "LAYOUT_WIDE")
            self.assertEqual(dossier["layout_count"], 11)
            self.assertEqual(dossier["slide_count"], 3)
            self.assertTrue(any(not f["safe"] and f["name"] == "Acme Corporate Sans" for f in dossier["fonts"]))
            self.assertTrue(any(f["is_compliance"] and "EAR99" in f["text"] for f in dossier["footers"]))
            self.assertTrue(any(a["zone"] == "top-right" for a in dossier["brand_assets"]))
            self.assertTrue(dossier["slides"][1]["likely_instructional"])
            hard_map = {c["hex"]: c for c in dossier["hardcoded_colors"]}
            self.assertIn("#003366", hard_map)
            self.assertEqual(hard_map["#003366"]["theme_match"]["suggested_hex"], "#FF4400")
            self.assertTrue(plan_path.exists())

            # 2. Customize plan: keep 5 layouts, rename content layout, preserve #CC1122 trademark dot, switch unsafe font to palette.
            plan = json.loads(plan_path.read_text(encoding="utf-8"))
            self.assertEqual(plan["fonts"], "palette")
            keep_roles = {"cover", "section", "content", "two_column", "blank"}
            plan["keep_layouts"] = [e for e in plan["keep_layouts"] if e["role"] in keep_roles]
            for entry in plan["keep_layouts"]:
                if entry["role"] == "content":
                    entry["rename"] = "Executive Content"
            plan["color_adaptation"]["preserve_colors"].append("CC1122")
            plan_path.write_text(json.dumps(plan, indent=2), encoding="utf-8")

            # 3. Adapt official.pptx -> template.pptx + template_profile.json + exported logo.
            r_adp = run_cli(
                "template-adapt",
                str(official),
                "--plan",
                str(plan_path),
                "-o",
                str(adapted),
                "--profile",
                str(profile_path),
                "--export-assets",
                str(assets_dir),
                "--json",
            )
            self.assertEqual(r_adp.returncode, 0, r_adp.stdout + r_adp.stderr)
            adp_res = json.loads(r_adp.stdout)
            prof = adp_res["profile"]
            self.assertTrue(prof["adaptation_summary"]["xsd_validated"])
            self.assertTrue(prof["approved_footers"]["verification"]["passed"])
            self.assertEqual(prof["adaptation_summary"]["layouts_before"], 11)
            self.assertEqual(prof["adaptation_summary"]["layouts_after"], 5)
            self.assertEqual(prof["adaptation_summary"]["slides_after"], 5)
            self.assertEqual(prof["theme"]["colors"]["accent1"], "FF4400")
            self.assertEqual(prof["theme"]["colors"]["dk1"], "14171C")
            self.assertEqual(prof["theme"]["headFontFace"], "Arial")
            self.assertIsNotNone(prof["primary_logo"])
            self.assertTrue(Path(prof["primary_logo"]["exported_path"]).exists())

            # Verify hardcoded #003366 remapped to #FF4400 while protected #CC1122 survived, and disposable slide image was cleaned.
            with zipfile.ZipFile(adapted, "r") as zf:
                layout_xmls = [zf.read(n).decode("utf-8") for n in zf.namelist() if n.startswith("ppt/slideLayouts/slideLayout") and n.endswith(".xml")]
                joined_layouts = "\n".join(layout_xmls)
                self.assertIn('val="FF4400"', joined_layouts)
                self.assertNotIn('val="003366"', joined_layouts)
                self.assertIn('val="CC1122"', joined_layouts)
                media_files = [n for n in zf.namelist() if n.startswith("ppt/media/")]
                self.assertEqual(len(media_files), 1, f"Expected only master logo to remain, got {media_files}")

            # 4. Also test zero-slide layout-only template + Python open_adapted_template / add_slide_by_role.
            zero_tpl = tmp_dir / "zero_template.pptx"
            zero_prof = tmp_dir / "zero_profile.json"
            r_zero = run_cli(
                "template-adapt",
                str(official),
                "--plan",
                str(plan_path),
                "--no-starter-slides",
                "--keep-slides",
                "none",
                "-o",
                str(zero_tpl),
                "--profile",
                str(zero_prof),
            )
            self.assertEqual(r_zero.returncode, 0, r_zero.stdout + r_zero.stderr)
            self.assertEqual(inspect_deck(zero_tpl)["slide_count"], 0)

            prs, loaded_prof = open_adapted_template(zero_tpl, zero_prof)
            s_cov = add_slide_by_role(prs, loaded_prof, "cover")
            if s_cov.shapes.title:
                s_cov.shapes.title.text = "Board Strategy Review"
            s_cnt = add_slide_by_role(prs, loaded_prof, "content")
            if s_cnt.shapes.title:
                s_cnt.shapes.title.text = "Executive Content Slide"
            authored = tmp_dir / "authored_from_template.pptx"
            prs.save(str(authored))
            self.assertEqual(run_cli("validate", str(authored), "--original", str(zero_tpl)).returncode, 0)
            self.assertEqual(inspect_deck(authored)["slide_count"], 2)

    def test_official_potx_preview_and_deck_kit_profile(self):
        with tempfile.TemporaryDirectory(prefix="pptx_potx_test_") as tmp:
            tmp_dir = Path(tmp)
            potx = self._build_corporate_official(tmp_dir / "official.potx", as_potx=True)
            adapted = tmp_dir / "from_potx.pptx"
            profile_path = tmp_dir / "from_potx_profile.json"
            assets_dir = tmp_dir / "potx_assets"
            preview = tmp_dir / "preview.pptx"

            # 1. Inspect and adapt .potx -> valid .pptx.
            r_adp = run_cli(
                "template-adapt",
                str(potx),
                "-o",
                str(adapted),
                "--profile",
                str(profile_path),
                "--export-assets",
                str(assets_dir),
                "--json",
            )
            self.assertEqual(r_adp.returncode, 0, r_adp.stdout + r_adp.stderr)
            res = json.loads(r_adp.stdout)
            self.assertTrue(res["profile"]["normalized_from_potx"])
            self.assertTrue(res["profile"]["adaptation_summary"]["xsd_validated"])
            with zipfile.ZipFile(adapted, "r") as zf:
                ct = zf.read("[Content_Types].xml").decode("utf-8")
                self.assertIn(PPTX_MAIN_CT, ct)
                self.assertNotIn(POTX_MAIN_CT, ct)

            # 2. Layout preview deck contains 1 labeled slide per layout and passes XSD validation.
            r_prev = run_cli("template-preview", str(potx), "-o", str(preview))
            self.assertEqual(r_prev.returncode, 0, r_prev.stdout + r_prev.stderr)
            self.assertEqual(inspect_deck(preview)["slide_count"], 11)
            self.assertEqual(run_cli("validate", str(preview), "--original", str(potx)).returncode, 0)

            # 3. deck_kit.js consumes templateProfile to inherit compliance footer, canvas, Swiss Graphite, and exported logo.
            dk_out = tmp_dir / "deck_kit_with_profile.pptx"
            node_script = (
                "const kit = require('./scripts/js/deck_kit.js');"
                "async function run() {"
                f"  const deck = kit.createDeck({{ templateProfile: {json.dumps(str(profile_path))}, title: 'Q2 Review' }});"
                "  deck.addCoverSlide({ kicker: 'BRIEF', title: 'Corporate Deck', subtitle: 'Powered by templateProfile' });"
                "  const s1 = deck.addContentSlide({ kicker: 'SECTION', title: 'Light slide keeps footer and logo', section: '01 Main' });"
                "  deck.addKpiStrip(s1, [{ value: '$42M', label: 'Target', accent: true }, { value: '99%', label: 'Compliance' }], { y: 1.6, h: 1.4 });"
                "  const s2 = deck.addContentSlide({ kicker: 'DARK', title: 'Dark slide keeps compliance footer', dark: true, section: '02 Dark' });"
                "  deck.addBulletList(s2, [{ lead: 'Protected', text: 'Approved compliance footer carried onto dark master' }], { x: 0.6, y: 1.7, w: 11.5, h: 1.8, dark: true });"
                f"  await deck.save({json.dumps(str(dk_out))});"
                "}"
                "run().catch((e) => { console.error(e); process.exit(1); });"
            )
            r_node = subprocess.run(["node", "-e", node_script], cwd=str(SKILL_ROOT), capture_output=True, text=True)
            self.assertEqual(r_node.returncode, 0, r_node.stdout + r_node.stderr)
            self.assertTrue(dk_out.exists())
            self.assertEqual(run_cli("validate", str(dk_out)).returncode, 0)
            rep = audit_deck(dk_out)
            self.assertTrue(rep["passed"], f"deck_kit templateProfile deck failed audit: {rep['findings']}")
            info = inspect_deck(dk_out)
            self.assertEqual(info["theme"]["colors"]["accent1"], "#FF4400")
            with zipfile.ZipFile(dk_out, "r") as zf:
                master_xml = "\n".join(zf.read(n).decode("utf-8") for n in zf.namelist() if (n.startswith("ppt/slideMasters/") or n.startswith("ppt/slideLayouts/")) and n.endswith(".xml"))
                self.assertIn("Export Controlled (EAR99)", master_xml)
                media_files = [n for n in zf.namelist() if n.startswith("ppt/media/")]
                self.assertGreaterEqual(len(media_files), 1, "Expected exported corporate logo on CONTENT_LIGHT master")


def main():
    unittest.main(verbosity=2)


if __name__ == "__main__":
    main()
