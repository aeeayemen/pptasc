"""Build an editable PPTX presentation from SlideSpec objects."""

from __future__ import annotations

from pathlib import Path

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Pt

from .schema import SlideSpec

_ALIGN_MAP = {
    "left": PP_ALIGN.LEFT,
    "center": PP_ALIGN.CENTER,
    "right": PP_ALIGN.RIGHT,
}
_ALIGN_TO_XML = {
    PP_ALIGN.LEFT: "l",
    PP_ALIGN.CENTER: "ctr",
    PP_ALIGN.RIGHT: "r",
}


def _rgb(hex_color: str) -> RGBColor:
    cleaned = hex_color.strip().lstrip("#")
    if len(cleaned) != 6:
        return RGBColor(0x1E, 0x29, 0x3B)
    return RGBColor.from_string(cleaned.upper())


def _set_uniform_font(run, font_name: str) -> None:
    """Apply font_name uniformly across a:latin, a:cs, and a:ea XML elements."""
    rPr = run._r.get_or_add_rPr()
    for tag in ("a:latin", "a:cs", "a:ea"):
        el = rPr.find(qn(tag))
        if el is None:
            el = etree.SubElement(rPr, qn(tag))
        el.set("typeface", font_name)


def _configure_paragraph_rtl(
    paragraph,
    align: PP_ALIGN,
    rtl: bool,
) -> None:
    paragraph.alignment = align
    paragraph.line_spacing = 1.15
    paragraph.space_before = Pt(0)
    paragraph.space_after = Pt(2)
    pPr = paragraph._p.get_or_add_pPr()
    pPr.set("rtl", "1" if rtl else "0")
    if align in _ALIGN_TO_XML:
        pPr.set("algn", _ALIGN_TO_XML[align])


def build_editable_pptx(
    slide_specs: list[SlideSpec],
    width_emu: int,
    height_emu: int,
    output_path: str | Path,
    font_name: str = "Arial",
    rtl: bool = True,
) -> str:
    """Build an editable PPTX file from analyzed SlideSpec entries."""
    prs = Presentation()
    prs.slide_width = Emu(width_emu)
    prs.slide_height = Emu(height_emu)
    blank_layout = prs.slide_layouts[6]

    chosen_font = (font_name or "Arial").strip()

    for spec in slide_specs:
        slide = prs.slides.add_slide(blank_layout)

        # Slide background
        bg_fill = slide.background.fill
        bg_fill.solid()
        bg_fill.fore_color.rgb = _rgb(spec.background_hex)

        # Native shapes (cards, dividers)
        for sh in spec.shapes:
            left = Emu(int(sh.x * width_emu))
            top = Emu(int(sh.y * height_emu))
            w = Emu(max(12700, int(sh.w * width_emu)))
            h = Emu(max(12700, int(sh.h * height_emu)))
            shape_type = (
                MSO_SHAPE.ROUNDED_RECTANGLE
                if sh.kind == "round_rect"
                else MSO_SHAPE.RECTANGLE
            )
            shape = slide.shapes.add_shape(shape_type, left, top, w, h)
            if sh.kind == "round_rect" and len(shape.adjustments) > 0:
                shape.adjustments[0] = max(0.0, min(0.5, sh.corner_radius))

            if sh.fill_hex:
                shape.fill.solid()
                shape.fill.fore_color.rgb = _rgb(sh.fill_hex)
            else:
                shape.fill.background()

            if sh.border_hex:
                shape.line.color.rgb = _rgb(sh.border_hex)
                shape.line.width = Pt(sh.border_pt)
            else:
                shape.line.fill.background()

        # Cropped visual assets (logos, icons, illustrations)
        for img in spec.images:
            img_file = Path(img.image_path)
            if not img_file.exists():
                continue
            left = Emu(int(img.x * width_emu))
            top = Emu(int(img.y * height_emu))
            w = Emu(max(12700, int(img.w * width_emu)))
            h = Emu(max(12700, int(img.h * height_emu)))
            slide.shapes.add_picture(str(img_file), left, top, w, h)

        # Editable text boxes
        for tb in spec.text_blocks:
            left = Emu(int(tb.x * width_emu))
            top = Emu(int(tb.y * height_emu))
            w = Emu(max(91440, int(tb.w * width_emu)))
            h = Emu(max(91440, int(tb.h * height_emu)))

            box = slide.shapes.add_textbox(left, top, w, h)
            tf = box.text_frame
            tf.word_wrap = True
            tf.vertical_anchor = MSO_ANCHOR.TOP
            tf.margin_left = Emu(19050)
            tf.margin_right = Emu(19050)
            tf.margin_top = Emu(12700)
            tf.margin_bottom = Emu(12700)

            pp_align = _ALIGN_MAP.get(tb.align, PP_ALIGN.RIGHT if rtl else PP_ALIGN.LEFT)
            lines = tb.text.splitlines() or [tb.text]
            for idx, line_text in enumerate(lines):
                p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
                _configure_paragraph_rtl(p, align=pp_align, rtl=rtl)
                run = p.add_run()
                run.text = line_text
                run.font.name = chosen_font
                run.font.size = Pt(tb.font_size_pt)
                run.font.bold = bool(tb.is_heading)
                run.font.color.rgb = _rgb(tb.color_hex)
                _set_uniform_font(run, chosen_font)

    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out))
    return str(out)
