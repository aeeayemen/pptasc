"""Shared utilities and constants for building Arabic/bilingual PPTX slides."""

from __future__ import annotations

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt
from lxml import etree

# Exact slide dimensions from original PPTX (13.3333" x 7.5" widescreen 16:9)
SLIDE_WIDTH_EMU = 12192000
SLIDE_HEIGHT_EMU = 6858000
SLIDE_WIDTH = Emu(SLIDE_WIDTH_EMU)
SLIDE_HEIGHT = Emu(SLIDE_HEIGHT_EMU)
SLIDE_WIDTH_IN = SLIDE_WIDTH_EMU / 914400.0
SLIDE_HEIGHT_IN = SLIDE_HEIGHT_EMU / 914400.0

FONT_NAME = "Cairo"
DEFAULT_TEXT_COLOR = RGBColor(0x1E, 0x29, 0x3B)

_ALIGN_TO_XML = {
    PP_ALIGN.LEFT: "l",
    PP_ALIGN.CENTER: "ctr",
    PP_ALIGN.RIGHT: "r",
    PP_ALIGN.JUSTIFY: "just",
}


def rgb(hex_color: str) -> RGBColor:
    """Convert a '#RRGGBB' or 'RRGGBB' hex string to RGBColor."""
    cleaned = hex_color.strip().lstrip("#")
    if len(cleaned) != 6:
        raise ValueError(f"Expected 6-digit hex color, got {hex_color!r}")
    return RGBColor.from_string(cleaned.upper())


def create_presentation() -> Presentation:
    """Create a new Presentation sized to match the original 16:9 deck."""
    prs = Presentation()
    prs.slide_width = SLIDE_WIDTH
    prs.slide_height = SLIDE_HEIGHT
    return prs


def add_blank_slide(prs: Presentation):
    """Add a blank slide (layout index 6) to the presentation."""
    return prs.slides.add_slide(prs.slide_layouts[6])


def set_slide_background(slide, color: RGBColor) -> None:
    """Set a solid background fill color on a slide."""
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def _set_complex_script_font(run, font_name: str) -> None:
    """Ensure PowerPoint uses font_name for both Latin and Complex Script (Arabic)."""
    rPr = run._r.get_or_add_rPr()
    for tag in ("a:latin", "a:cs", "a:ea"):
        el = rPr.find(qn(tag))
        if el is None:
            el = etree.SubElement(rPr, qn(tag))
        el.set("typeface", font_name)


def set_rtl_paragraph(
    paragraph,
    rtl: bool = True,
    align: PP_ALIGN = PP_ALIGN.RIGHT,
    line_spacing: float = 1.2,
    space_before=Pt(0),
    space_after=Pt(0),
) -> None:
    """Configure paragraph alignment, line spacing, and RTL XML direction."""
    paragraph.alignment = align
    paragraph.line_spacing = line_spacing
    paragraph.space_before = space_before
    paragraph.space_after = space_after

    pPr = paragraph._p.get_or_add_pPr()
    pPr.set("rtl", "1" if rtl else "0")
    if align in _ALIGN_TO_XML:
        pPr.set("algn", _ALIGN_TO_XML[align])


def format_run(
    run,
    text: str,
    font_size=Pt(16),
    bold: bool = False,
    italic: bool = False,
    color: RGBColor = DEFAULT_TEXT_COLOR,
    font_name: str = FONT_NAME,
) -> None:
    """Apply font family (Latin + CS), size, weight, and color to a text run."""
    run.text = text
    run.font.name = font_name
    run.font.size = font_size
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    _set_complex_script_font(run, font_name)


def configure_text_frame(
    tf,
    word_wrap: bool = True,
    margins=0,
    vertical_anchor: MSO_ANCHOR = MSO_ANCHOR.TOP,
) -> None:
    """Configure word wrap, uniform margins (default 0), and vertical anchor."""
    tf.word_wrap = word_wrap
    tf.vertical_anchor = vertical_anchor
    margin_val = Emu(margins) if isinstance(margins, int) else margins
    tf.margin_left = margin_val
    tf.margin_right = margin_val
    tf.margin_top = margin_val
    tf.margin_bottom = margin_val


def _populate_text_frame(
    tf,
    text: str,
    font_size=Pt(16),
    bold: bool = False,
    italic: bool = False,
    color: RGBColor = DEFAULT_TEXT_COLOR,
    align: PP_ALIGN = PP_ALIGN.RIGHT,
    rtl: bool = True,
    line_spacing: float = 1.2,
    space_before=Pt(0),
    space_after=Pt(0),
    font_name: str = FONT_NAME,
) -> None:
    """Populate a text frame with one or more newline-separated RTL/LTR paragraphs."""
    lines = text.split("\n") if text else [""]
    for idx, line in enumerate(lines):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        set_rtl_paragraph(
            p,
            rtl=rtl,
            align=align,
            line_spacing=line_spacing,
            space_before=space_before,
            space_after=space_after,
        )
        run = p.add_run()
        format_run(
            run,
            line,
            font_size=font_size,
            bold=bold,
            italic=italic,
            color=color,
            font_name=font_name,
        )


def add_textbox(
    slide,
    left,
    top,
    width,
    height,
    text: str = "",
    font_size=Pt(16),
    bold: bool = False,
    italic: bool = False,
    color: RGBColor = DEFAULT_TEXT_COLOR,
    align: PP_ALIGN = PP_ALIGN.RIGHT,
    rtl: bool = True,
    line_spacing: float = 1.2,
    space_before=Pt(0),
    space_after=Pt(0),
    word_wrap: bool = True,
    margins=0,
    vertical_anchor: MSO_ANCHOR = MSO_ANCHOR.TOP,
    font_name: str = FONT_NAME,
):
    """Add a formatted RTL/LTR text box to a slide."""
    tb = slide.shapes.add_textbox(left, top, width, height)
    tf = tb.text_frame
    configure_text_frame(
        tf, word_wrap=word_wrap, margins=margins, vertical_anchor=vertical_anchor
    )
    _populate_text_frame(
        tf,
        text=text,
        font_size=font_size,
        bold=bold,
        italic=italic,
        color=color,
        align=align,
        rtl=rtl,
        line_spacing=line_spacing,
        space_before=space_before,
        space_after=space_after,
        font_name=font_name,
    )
    return tb


def add_heading(
    slide,
    left,
    top,
    width,
    height,
    text: str,
    font_size=Pt(28),
    color: RGBColor = DEFAULT_TEXT_COLOR,
    align: PP_ALIGN = PP_ALIGN.RIGHT,
    rtl: bool = True,
    line_spacing: float = 1.15,
    margins=0,
    vertical_anchor: MSO_ANCHOR = MSO_ANCHOR.TOP,
    font_name: str = FONT_NAME,
):
    """Add a Bold heading text box."""
    return add_textbox(
        slide,
        left,
        top,
        width,
        height,
        text=text,
        font_size=font_size,
        bold=True,
        color=color,
        align=align,
        rtl=rtl,
        line_spacing=line_spacing,
        margins=margins,
        vertical_anchor=vertical_anchor,
        font_name=font_name,
    )


def add_body(
    slide,
    left,
    top,
    width,
    height,
    text: str,
    font_size=Pt(16),
    color: RGBColor = DEFAULT_TEXT_COLOR,
    align: PP_ALIGN = PP_ALIGN.RIGHT,
    rtl: bool = True,
    line_spacing: float = 1.25,
    space_after=Pt(4),
    margins=0,
    vertical_anchor: MSO_ANCHOR = MSO_ANCHOR.TOP,
    font_name: str = FONT_NAME,
):
    """Add a Regular body text box."""
    return add_textbox(
        slide,
        left,
        top,
        width,
        height,
        text=text,
        font_size=font_size,
        bold=False,
        color=color,
        align=align,
        rtl=rtl,
        line_spacing=line_spacing,
        space_after=space_after,
        margins=margins,
        vertical_anchor=vertical_anchor,
        font_name=font_name,
    )


def add_bullets(
    slide,
    left,
    top,
    width,
    height,
    items: list[str | tuple[str, str]],
    font_size=Pt(15),
    color: RGBColor = DEFAULT_TEXT_COLOR,
    title_color: RGBColor | None = None,
    align: PP_ALIGN = PP_ALIGN.RIGHT,
    rtl: bool = True,
    line_spacing: float = 1.25,
    space_after=Pt(6),
    bullet_char: str = "• ",
    margins=0,
    vertical_anchor: MSO_ANCHOR = MSO_ANCHOR.TOP,
    font_name: str = FONT_NAME,
):
    """Add a bulleted list text box. Items may be strings or (bold_prefix, body) tuples."""
    tb = slide.shapes.add_textbox(left, top, width, height)
    tf = tb.text_frame
    configure_text_frame(
        tf, word_wrap=True, margins=margins, vertical_anchor=vertical_anchor
    )
    for idx, item in enumerate(items):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        set_rtl_paragraph(
            p,
            rtl=rtl,
            align=align,
            line_spacing=line_spacing,
            space_after=space_after,
        )
        if isinstance(item, tuple):
            lead, rest = item
            r1 = p.add_run()
            format_run(
                r1,
                f"{bullet_char}{lead}",
                font_size=font_size,
                bold=True,
                color=title_color or color,
                font_name=font_name,
            )
            if rest:
                r2 = p.add_run()
                format_run(
                    r2,
                    rest,
                    font_size=font_size,
                    bold=False,
                    color=color,
                    font_name=font_name,
                )
        else:
            r = p.add_run()
            format_run(
                r,
                f"{bullet_char}{item}",
                font_size=font_size,
                bold=False,
                color=color,
                font_name=font_name,
            )
    return tb


def add_rect(
    slide,
    left,
    top,
    width,
    height,
    fill_color: RGBColor | None = None,
    line_color: RGBColor | None = None,
    line_width=Pt(1),
    rounded: bool = False,
    corner_radius: float | None = None,
):
    """Add a rectangle or rounded rectangle shape."""
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    shape = slide.shapes.add_shape(shape_type, left, top, width, height)
    if fill_color is not None:
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill_color
    else:
        shape.fill.background()

    if line_color is not None:
        shape.line.color.rgb = line_color
        shape.line.width = line_width
    else:
        shape.line.fill.background()

    if rounded and corner_radius is not None:
        shape.adjustments[0] = corner_radius
    return shape


def add_oval(
    slide,
    left,
    top,
    width,
    height,
    fill_color: RGBColor | None = None,
    line_color: RGBColor | None = None,
    line_width=Pt(1),
):
    """Add an oval/circle shape."""
    shape = slide.shapes.add_shape(MSO_SHAPE.OVAL, left, top, width, height)
    if fill_color is not None:
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill_color
    else:
        shape.fill.background()

    if line_color is not None:
        shape.line.color.rgb = line_color
        shape.line.width = line_width
    else:
        shape.line.fill.background()
    return shape


def add_line(slide, x1, y1, x2, y2, color: RGBColor, width=Pt(1)):
    """Add a straight line connector between (x1, y1) and (x2, y2)."""
    from pptx.enum.shapes import MSO_CONNECTOR

    conn = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, x1, y1, x2, y2)
    conn.line.color.rgb = color
    conn.line.width = width
    return conn


def add_shape_with_text(
    slide,
    left,
    top,
    width,
    height,
    text: str = "",
    fill_color: RGBColor | None = None,
    line_color: RGBColor | None = None,
    line_width=Pt(1),
    rounded: bool = False,
    corner_radius: float | None = None,
    font_size=Pt(16),
    bold: bool = False,
    text_color: RGBColor = DEFAULT_TEXT_COLOR,
    align: PP_ALIGN = PP_ALIGN.CENTER,
    rtl: bool = True,
    line_spacing: float = 1.2,
    margins=0,
    vertical_anchor: MSO_ANCHOR = MSO_ANCHOR.MIDDLE,
    font_name: str = FONT_NAME,
):
    """Add a rectangle/rounded rectangle containing formatted RTL/LTR text."""
    shape = add_rect(
        slide,
        left,
        top,
        width,
        height,
        fill_color=fill_color,
        line_color=line_color,
        line_width=line_width,
        rounded=rounded,
        corner_radius=corner_radius,
    )
    tf = shape.text_frame
    configure_text_frame(
        tf, word_wrap=True, margins=margins, vertical_anchor=vertical_anchor
    )
    _populate_text_frame(
        tf,
        text=text,
        font_size=font_size,
        bold=bold,
        color=text_color,
        align=align,
        rtl=rtl,
        line_spacing=line_spacing,
        font_name=font_name,
    )
    return shape


def add_image(slide, image_path: str, left, top, width=None, height=None):
    """Add an image to a slide."""
    return slide.shapes.add_picture(image_path, left, top, width=width, height=height)
