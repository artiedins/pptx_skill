import json
import math
import shutil
import subprocess
import sys
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont

from office.soffice import find_soffice, run_soffice

PER_SLIDE_RUBRIC_PROMPT = (
    "You are an exacting executive presentation designer reviewing a rendered slide image. "
    "Evaluate the slide strictly on visual craft and readability. Check for: "
    "(1) text clipping, truncation, or overflow outside boxes/cards/margins; "
    "(2) overlapping shapes, colliding labels, or cramped spacing; "
    "(3) contrast and legibility (light-on-light, dark-on-dark, tiny text); "
    "(4) clear visual hierarchy, scannability, and whitespace balance; "
    "(5) alignment, chart/table legibility, and visual polish (avoid generic boxed card clutter). "
    "Return ONLY valid JSON with keys: "
    '{"score": <1-10 number>, "verdict": "pass"|"revise", '
    '"issues": [{"severity": "high"|"medium"|"low", "area": "<location>", "problem": "<specific defect>", "fix": "<concrete fix>"}], '
    '"strengths": ["<short strength>"]}. '
    "Score 8.5+ only if publication-ready with zero clipping, zero overlap, and crisp hierarchy."
)

MONTAGE_RUBRIC_PROMPT = (
    "You are an executive design director reviewing a full-deck contact sheet montage. "
    "Audit deck-level coherence across all slides: "
    "(1) narrative pacing and visual variety (flag consecutive identical templates or repetitive grey-box card fatigue); "
    "(2) palette discipline (60-30-10 balance, consistent accent meaning, clean dark/light rhythm); "
    "(3) typography and header/footer alignment consistency across slides; "
    "(4) top 3 highest-leverage improvements to lift the entire deck above 9/10. "
    "Return concise structured findings with specific slide numbers and an overall deck score out of 10."
)


def _load_label_font(px=20):
    for path in (
        "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
    ):
        if Path(path).exists():
            try:
                return ImageFont.truetype(path, px)
            except Exception:
                pass
    return ImageFont.load_default()


def build_montage(image_paths, out_path, cols=4, thumb_w=480, bg=(244, 245, 247)):
    imgs = sorted(Path(p) for p in image_paths)
    if not imgs:
        raise ValueError("No slide images provided for montage")

    sample = Image.open(imgs[0])
    aspect = sample.height / float(sample.width)
    sample.close()

    thumb_h = int(round(thumb_w * aspect))
    pad = 20
    label_h = 30
    cols = max(1, min(cols, len(imgs)))
    rows = math.ceil(len(imgs) / cols)

    canvas_w = pad + cols * (thumb_w + pad)
    canvas_h = pad + rows * (thumb_h + label_h + pad)
    sheet = Image.new("RGB", (canvas_w, canvas_h), bg)
    draw = ImageDraw.Draw(sheet)
    font = _load_label_font(18)

    for idx, img_path in enumerate(imgs):
        r = idx // cols
        c = idx % cols
        x = pad + c * (thumb_w + pad)
        y = pad + r * (thumb_h + label_h + pad)

        with Image.open(img_path) as im:
            resized = im.convert("RGB").resize((thumb_w, thumb_h), Image.Resampling.LANCZOS)
            sheet.paste(resized, (x, y))

        draw.rectangle([x - 1, y - 1, x + thumb_w, y + thumb_h], outline=(220, 224, 230), width=1)
        label = f"Slide {idx + 1:02d}"
        draw.text((x + 4, y + thumb_h + 6), label, fill=(20, 23, 28), font=font)

    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    sheet.save(out)
    return str(out)


def render_deck(pptx_path, out_dir, dpi=150, fmt="png", montage=False, cols=4, soffice_bin=None):
    src = Path(pptx_path).resolve()
    out = Path(out_dir).resolve()
    out.mkdir(parents=True, exist_ok=True)

    lo_bin = find_soffice(soffice_bin)
    if not lo_bin:
        raise RuntimeError("LibreOffice (soffice) not found. Install LibreOffice, set PPTX_SOFFICE, " "or see references/visual-qa.md for the portable Linux AppImage setup.")
    pdftoppm = shutil.which("pdftoppm")
    if not pdftoppm:
        raise RuntimeError("pdftoppm not found on PATH (install poppler-utils).")

    res = run_soffice(
        ["--headless", "--convert-to", "pdf", "--outdir", str(out), str(src)],
        soffice_bin=lo_bin,
        capture_output=True,
        text=True,
    )
    if res.returncode != 0:
        raise RuntimeError(f"LibreOffice PDF conversion failed ({res.returncode}): {res.stderr.strip()}")

    pdf_path = out / f"{src.stem}.pdf"
    if not pdf_path.exists():
        pdfs = sorted(out.glob("*.pdf"))
        if not pdfs:
            raise RuntimeError("LibreOffice exited 0 but produced no PDF.")
        pdf_path = pdfs[0]

    flag = "-png" if fmt.lower() == "png" else "-jpeg"
    prefix = out / "slide"
    ppm = subprocess.run(
        [pdftoppm, flag, "-r", str(dpi), str(pdf_path), str(prefix)],
        capture_output=True,
        text=True,
    )
    if ppm.returncode != 0:
        raise RuntimeError(f"pdftoppm failed ({ppm.returncode}): {ppm.stderr.strip()}")

    ext = "png" if fmt.lower() == "png" else "jpg"
    slide_imgs = sorted(out.glob(f"slide-*.{ext}"))
    result = {
        "pdf": str(pdf_path),
        "slides": [str(p) for p in slide_imgs],
        "montage": None,
    }
    if montage and slide_imgs:
        montage_path = out / f"montage.{ext}"
        result["montage"] = build_montage(slide_imgs, montage_path, cols=cols)
    return result


def find_vision_cli(skill_root):
    root = Path(skill_root)
    candidates = [
        root.parent / "vision_skill" / "scripts" / "vision.py",
        Path.cwd() / "skills" / "vision_skill" / "scripts" / "vision.py",
    ]
    for c in candidates:
        if c.exists():
            return str(c)
    return None


def prepare_review(
    skill_root,
    pptx_path,
    out_dir,
    slides_dir=None,
    model="openai/gpt-5.4-mini",
    montage_model="anthropic/claude-sonnet-4.6",
    max_spend=0.50,
    dpi=150,
    cols=4,
    soffice_bin=None,
    execute=False,
):
    out = Path(out_dir).resolve()
    out.mkdir(parents=True, exist_ok=True)
    vision_cli = find_vision_cli(skill_root)

    slide_imgs = []
    montage_path = None
    if slides_dir:
        sdir = Path(slides_dir).resolve()
        slide_imgs = sorted(list(sdir.glob("slide-*.png")) + list(sdir.glob("slide-*.jpg")))
        if not slide_imgs:
            slide_imgs = sorted(list(sdir.glob("*.png")) + list(sdir.glob("*.jpg")))
        slide_imgs = [p for p in slide_imgs if "montage" not in p.name.lower()]
        if slide_imgs:
            montage_path = build_montage(slide_imgs, out / "montage.png", cols=cols)
    else:
        lo_bin = find_soffice(soffice_bin)
        if lo_bin and shutil.which("pdftoppm"):
            rendered = render_deck(pptx_path, out / "renders", dpi=dpi, fmt="png", montage=True, cols=cols, soffice_bin=lo_bin)
            slide_imgs = [Path(p) for p in rendered["slides"]]
            montage_path = rendered["montage"]

    batch_jobs = []
    for idx, img in enumerate(slide_imgs, 1):
        batch_jobs.append(
            {
                "id": f"slide_{idx:02d}",
                "image": str(img),
                "question": f"Slide {idx:02d}. {PER_SLIDE_RUBRIC_PROMPT}",
                "model": model,
                "json": True,
            }
        )

    batch_path = out / "vision_batch.json"
    batch_path.write_text(json.dumps(batch_jobs, indent=2) + "\n", encoding="utf-8")

    rubric_meta = {
        "deck": str(Path(pptx_path).resolve()),
        "slides_found": len(slide_imgs),
        "montage": montage_path,
        "batch_file": str(batch_path),
        "per_slide_model": model,
        "montage_model": montage_model,
        "max_spend": max_spend,
        "vision_cli": vision_cli,
        "commands": {
            "batch": (f"python3 {vision_cli or 'skills/vision_skill/scripts/vision.py'} batch " f"{batch_path} --max-spend {max_spend:.2f} --out {out / 'per_slide_scores.json'}"),
            "montage": (
                f"python3 {vision_cli or 'skills/vision_skill/scripts/vision.py'} ask " f"{montage_path or (out / 'montage.png')} --model {montage_model} " f"-q {json.dumps(MONTAGE_RUBRIC_PROMPT)}"
            ),
        },
        "executed": False,
    }

    if execute:
        if not vision_cli:
            raise RuntimeError("vision_skill not found; cannot execute visual review.")
        if not slide_imgs:
            raise RuntimeError("No rendered slide images available; install/configure soffice or pass --slides-dir.")
        b_res = subprocess.run(
            [sys.executable, vision_cli, "batch", str(batch_path), "--max-spend", f"{max_spend:.2f}", "--out", str(out / "per_slide_scores.json")],
            capture_output=True,
            text=True,
        )
        rubric_meta["batch_exit"] = b_res.returncode
        rubric_meta["batch_stdout"] = b_res.stdout.strip()
        if montage_path:
            m_res = subprocess.run(
                [sys.executable, vision_cli, "ask", str(montage_path), "--model", montage_model, "-q", MONTAGE_RUBRIC_PROMPT],
                capture_output=True,
                text=True,
            )
            (out / "montage_review.txt").write_text(m_res.stdout, encoding="utf-8")
            rubric_meta["montage_exit"] = m_res.returncode
        rubric_meta["executed"] = True

    spec_path = out / "review_spec.json"
    spec_path.write_text(json.dumps(rubric_meta, indent=2) + "\n", encoding="utf-8")
    return rubric_meta
