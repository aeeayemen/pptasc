"""Extract slide images and dimensions from an input PPTX file."""

from __future__ import annotations

from io import BytesIO
from pathlib import Path

from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE


def _extract_slide_bg_rgb(slide) -> tuple[int, int, int]:
    """Best-effort extraction of solid slide background RGB, defaulting to white."""
    try:
        fill = slide.background.fill
        if fill.type is not None and fill.fore_color and fill.fore_color.rgb:
            rgb = fill.fore_color.rgb
            return (rgb[0], rgb[1], rgb[2])
    except Exception:
        pass
    return (255, 255, 255)


def extract_pptx_slides(
    pptx_path: str | Path,
    work_dir: str | Path,
) -> tuple[int, int, list[str]]:
    """Extract each slide of a PPTX as a PNG image in exact slide order.

    Returns:
        (width_emu, height_emu, list_of_slide_image_paths)
    """
    src = Path(pptx_path)
    if not src.exists():
        raise FileNotFoundError(f"Input PPTX not found: {src}")

    out_dir = Path(work_dir) / "slides"
    out_dir.mkdir(parents=True, exist_ok=True)

    prs = Presentation(str(src))
    width_emu = int(prs.slide_width)
    height_emu = int(prs.slide_height)
    slide_area = max(1, width_emu * height_emu)

    canvas_w = 1920
    canvas_h = max(1, round(canvas_w * (height_emu / max(1, width_emu))))

    image_paths: list[str] = []

    for idx, slide in enumerate(prs.slides, start=1):
        out_path = out_dir / f"slide_{idx:03d}.png"
        pictures = [
            sh for sh in slide.shapes if sh.shape_type == MSO_SHAPE_TYPE.PICTURE
        ]

        if len(pictures) == 1 and (pictures[0].width * pictures[0].height) >= 0.80 * slide_area:
            blob = pictures[0].image.blob
            with Image.open(BytesIO(blob)) as img:
                img.convert("RGB").save(out_path, format="PNG")
            image_paths.append(str(out_path))
            continue

        # Composite multiple pictures or fallback to slide background canvas
        bg_rgb = _extract_slide_bg_rgb(slide)
        canvas = Image.new("RGBA", (canvas_w, canvas_h), (*bg_rgb, 255))

        for pic in pictures:
            try:
                blob = pic.image.blob
                px_x = round((pic.left / width_emu) * canvas_w)
                px_y = round((pic.top / height_emu) * canvas_h)
                px_w = max(1, round((pic.width / width_emu) * canvas_w))
                px_h = max(1, round((pic.height / height_emu) * canvas_h))
                with Image.open(BytesIO(blob)) as im:
                    resized = im.convert("RGBA").resize((px_w, px_h), Image.Resampling.LANCZOS)
                    canvas.alpha_composite(resized, dest=(px_x, px_y))
            except Exception:
                continue

        canvas.convert("RGB").save(out_path, format="PNG")
        image_paths.append(str(out_path))

    return width_emu, height_emu, image_paths
