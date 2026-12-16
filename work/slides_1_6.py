"""Slides 1-6 builder for ACS Business Solutions bilingual profile deck."""

from __future__ import annotations

import os
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt
from lxml import etree

from work.common import (
    FONT_NAME,
    SLIDE_HEIGHT_IN,
    SLIDE_WIDTH_IN,
    add_blank_slide,
    add_body,
    add_heading,
    add_image,
    add_line,
    add_oval,
    add_rect,
    add_textbox,
    configure_text_frame,
    format_run,
    rgb,
    set_rtl_paragraph,
    set_slide_background,
)

ASSETS_DIR = os.path.join(os.path.dirname(__file__), "assets")

# Core palette sampled from original slides
BG_LIGHT = rgb("#F3F6FB")
NAVY = rgb("#033257")
NAVY_DARK = rgb("#0E2F53")
BURGUNDY = rgb("#7A202D")
BURGUNDY_MUTED = rgb("#9B7382")
SLATE_BLUE = rgb("#7D8FA9")
BODY_DARK = rgb("#1E293B")
BODY_GREY = rgb("#475569")
MUTED_GREY = rgb("#60626C")
CARD_BG = rgb("#F8FAFC")
CARD_BG_ALT = rgb("#F1F5FA")
CARD_BORDER = rgb("#D7E0EC")
DIVIDER_GREY = rgb("#CBD5E1")
RIBBON_BLUE = rgb("#DCE6F3")
RIBBON_BURGUNDY = rgb("#E5CFD7")
BADGE_TRAIL = rgb("#EDE4E9")
WHITE = rgb("#FFFFFF")
GLOW_BORDER = rgb("#F5D0B5")
GLOW_FILL = rgb("#FFF7F0")


def _asset(filename: str) -> str:
    """Return absolute path to a cropped asset image."""
    return os.path.join(ASSETS_DIR, filename)


def _set_shape_alpha(shape, alpha_pct: int) -> None:
    """Set fill transparency on a shape (alpha_pct 0..100, where 100 is opaque)."""
    spPr = shape._element.spPr
    solidFill = spPr.find(qn("a:solidFill"))
    if solidFill is None:
        return
    color_el = solidFill[0]
    for old in color_el.findall(qn("a:alpha")):
        color_el.remove(old)
    alpha = etree.SubElement(color_el, qn("a:alpha"))
    alpha.set("val", str(alpha_pct * 1000))


def _add_parallelogram(
    slide,
    left,
    top,
    width,
    height,
    fill_color,
    line_color=None,
    line_width=Pt(1),
    skew: float = 0.16,
    alpha_pct: int | None = None,
):
    """Add a parallelogram shape with optional border, skew, and fill alpha."""
    shape = slide.shapes.add_shape(
        MSO_SHAPE.PARALLELOGRAM, left, top, width, height
    )
    if fill_color is not None:
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill_color
        if alpha_pct is not None:
            _set_shape_alpha(shape, alpha_pct)
    else:
        shape.fill.background()

    if line_color is not None:
        shape.line.color.rgb = line_color
        shape.line.width = line_width
    else:
        shape.line.fill.background()

    shape.adjustments[0] = skew
    return shape


def _add_split_divider(
    slide, left_in: float, top_in: float, total_w_in: float = 0.98, rtl_order: bool = False
) -> None:
    """Add the two-tone burgundy + grey horizontal accent bar."""
    half = total_w_in / 2.0
    c1, c2 = (DIVIDER_GREY, BURGUNDY) if rtl_order else (BURGUNDY, DIVIDER_GREY)
    add_rect(slide, Inches(left_in), Inches(top_in), Inches(half), Inches(0.03), fill_color=c1)
    add_rect(slide, Inches(left_in + half), Inches(top_in), Inches(half), Inches(0.03), fill_color=c2)


def _add_bg_ribbons(slide) -> None:
    """Add subtle translucent diagonal geometric ribbons matching the deck theme."""
    # Top-center diagonal ribbons
    _add_parallelogram(
        slide, Inches(5.3), Inches(-0.2), Inches(2.5), Inches(2.9),
        RIBBON_BLUE, skew=0.35, alpha_pct=55,
    )
    _add_parallelogram(
        slide, Inches(7.1), Inches(-0.2), Inches(1.4), Inches(1.8),
        RIBBON_BURGUNDY, skew=0.35, alpha_pct=50,
    )
    # Bottom-right diagonal ribbons
    _add_parallelogram(
        slide, Inches(9.7), Inches(6.25), Inches(1.4), Inches(1.45),
        RIBBON_BLUE, skew=0.35, alpha_pct=65,
    )
    _add_parallelogram(
        slide, Inches(10.5), Inches(4.9), Inches(2.9), Inches(2.8),
        RIBBON_BURGUNDY, skew=0.35, alpha_pct=55,
    )


def _add_page_badge(
    slide, label: str, left_in: float = 0.40, top_in: float = 6.85, width_in: float = 0.84, height_in: float = 0.30
) -> None:
    """Add the bottom-left burgundy parallelogram badge with trailing accent."""
    _add_parallelogram(
        slide, Inches(left_in + width_in - 0.12), Inches(top_in),
        Inches(0.42), Inches(height_in), BADGE_TRAIL, skew=0.28,
    )
    badge = _add_parallelogram(
        slide, Inches(left_in), Inches(top_in),
        Inches(width_in), Inches(height_in), BURGUNDY, skew=0.28,
    )
    tf = badge.text_frame
    configure_text_frame(tf, word_wrap=False, margins=0, vertical_anchor=MSO_ANCHOR.MIDDLE)
    p = tf.paragraphs[0]
    set_rtl_paragraph(p, rtl=False, align=PP_ALIGN.CENTER, line_spacing=1.0)
    run = p.add_run()
    format_run(run, label, font_size=Pt(13), bold=True, color=WHITE)


def _add_standard_chrome(slide, page_num: str | None) -> None:
    """Apply standard background, ribbons, top-left logo, and optional bottom-left page badge."""
    set_slide_background(slide, BG_LIGHT)
    _add_bg_ribbons(slide)
    add_image(
        slide, _asset("slide_01_logo.png"),
        Inches(0.68), Inches(0.42), width=Inches(1.22), height=Inches(1.01),
    )
    _add_split_divider(slide, left_in=0.68, top_in=1.67, total_w_in=0.96, rtl_order=False)
    if page_num is not None:
        _add_page_badge(slide, page_num)


def _add_bilingual_lines(
    slide,
    left_in: float,
    top_in: float,
    width_in: float,
    height_in: float,
    lines: list[tuple[str, float, bool, object, bool]],
    align: PP_ALIGN = PP_ALIGN.CENTER,
    line_spacing: float = 1.15,
    space_after_pt: float = 2,
    vertical_anchor: MSO_ANCHOR = MSO_ANCHOR.TOP,
):
    """Add a textbox with multiple styled RTL/LTR paragraphs."""
    tb = slide.shapes.add_textbox(Inches(left_in), Inches(top_in), Inches(width_in), Inches(height_in))
    tf = tb.text_frame
    configure_text_frame(tf, word_wrap=True, margins=0, vertical_anchor=vertical_anchor)
    for idx, (text, size_pt, is_bold, color, is_rtl) in enumerate(lines):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        set_rtl_paragraph(
            p, rtl=is_rtl, align=align,
            line_spacing=line_spacing, space_after=Pt(space_after_pt),
        )
        run = p.add_run()
        format_run(run, text, font_size=Pt(size_pt), bold=is_bold, color=color)
    return tb


# ---------------------------------------------------------------------------
# Slide 01: Cover
# ---------------------------------------------------------------------------
def _build_slide_01(prs) -> None:
    slide = add_blank_slide(prs)
    set_slide_background(slide, BG_LIGHT)
    _add_bg_ribbons(slide)

    # Right skyline visual
    add_image(
        slide, _asset("slide_01_skyline.png"),
        Inches(7.65), Inches(2.07), width=Inches(5.68), height=Inches(3.99),
    )

    # Top-left logo + divider
    add_image(
        slide, _asset("slide_01_logo.png"),
        Inches(0.95), Inches(0.72), width=Inches(1.93), height=Inches(1.60),
    )
    _add_split_divider(slide, left_in=0.77, top_in=2.85, total_w_in=1.50, rtl_order=False)

    # Main bilingual cover titles (left-aligned per original design)
    add_heading(
        slide, Inches(0.70), Inches(3.15), Inches(7.20), Inches(0.85),
        "الملف التعريفي للشركة",
        font_size=Pt(40), color=NAVY, align=PP_ALIGN.LEFT, rtl=True,
    )
    add_textbox(
        slide, Inches(0.70), Inches(4.10), Inches(6.80), Inches(0.55),
        "ACS Business Solutions",
        font_size=Pt(27), bold=False, color=NAVY, align=PP_ALIGN.LEFT, rtl=False,
    )
    add_body(
        slide, Inches(0.70), Inches(4.85), Inches(7.20), Inches(0.50),
        "حلول أعمال ذكية للتحول الرقمي، التشغيل، والبيانات",
        font_size=Pt(18.5), color=MUTED_GREY, align=PP_ALIGN.LEFT, rtl=True,
    )
    add_body(
        slide, Inches(0.70), Inches(5.42), Inches(7.50), Inches(0.40),
        "Business Solutions • Digital Transformation • Intelligent Operations",
        font_size=Pt(13), color=MUTED_GREY, align=PP_ALIGN.LEFT, rtl=False,
    )

    # Year badge
    _add_page_badge(slide, "2026", left_in=0.65, top_in=6.26, width_in=1.35, height_in=0.36)


# ---------------------------------------------------------------------------
# Slide 02: Profile Guide
# ---------------------------------------------------------------------------
def _build_slide_02(prs) -> None:
    slide = add_blank_slide(prs)
    _add_standard_chrome(slide, "02")

    # Upper-left skyline
    add_image(
        slide, _asset("slide_02_skyline.png"),
        Inches(0.59), Inches(1.23), width=Inches(5.59), height=Inches(2.30),
    )

    # Top-right header
    _add_split_divider(slide, left_in=11.29, top_in=1.25, total_w_in=1.38, rtl_order=True)
    add_heading(
        slide, Inches(7.20), Inches(1.38), Inches(5.47), Inches(0.72),
        "دليل الملف", font_size=Pt(38), color=NAVY, align=PP_ALIGN.RIGHT, rtl=True,
    )
    add_heading(
        slide, Inches(7.20), Inches(2.15), Inches(5.47), Inches(0.52),
        "PROFILE GUIDE", font_size=Pt(25), color=NAVY, align=PP_ALIGN.RIGHT, rtl=False,
    )
    add_body(
        slide, Inches(6.50), Inches(2.75), Inches(6.17), Inches(0.35),
        "رحلة واضحة من سؤال العمل إلى الأثر.",
        font_size=Pt(15), color=BODY_GREY, align=PP_ALIGN.RIGHT, rtl=True,
    )
    add_body(
        slide, Inches(6.50), Inches(3.10), Inches(6.17), Inches(0.35),
        "A clear journey from business inquiry to impact.",
        font_size=Pt(13.5), color=BODY_GREY, align=PP_ALIGN.RIGHT, rtl=False,
    )

    # 6 slanted journey cards (01 on right -> 06 on left)
    cards = [
        ("01", "هويتنا\nوقيمتنا", "Identity &\nValues"),
        ("02", "قدراتنا\nوخدماتنا", "Capabilities &\nServices"),
        ("03", "الحلول\nوالمنتجات", "Solutions &\nProducts"),
        ("04", "القطاعات\nوالتطبيقات", "Sectors &\nApplications"),
        ("05", "منهجية التعاون\nالتعاون والتنفيذ", "Collaboration\n& Execution\nMethodology"),
        ("06", "قصص\nالنجاح", "Success\nStories"),
    ]
    card_w = 1.92
    card_h = 2.42
    top_y = 3.70
    start_x = 10.65

    for idx, (num, ar_title, en_title) in enumerate(cards):
        cx = start_x - idx * 1.97
        _add_parallelogram(
            slide, Inches(cx), Inches(top_y), Inches(card_w), Inches(card_h),
            CARD_BG, line_color=CARD_BORDER, line_width=Pt(1), skew=0.14, alpha_pct=92,
        )
        # Number at top-right
        add_heading(
            slide, Inches(cx + 0.35), Inches(top_y + 0.14), Inches(1.30), Inches(0.35),
            num, font_size=Pt(17), color=BURGUNDY, align=PP_ALIGN.RIGHT, rtl=False,
        )
        # Small grey divider
        add_line(
            slide, Inches(cx + 0.65), Inches(top_y + 0.54),
            Inches(cx + 1.25), Inches(top_y + 0.54), DIVIDER_GREY, width=Pt(1.2),
        )
        # Arabic + English titles
        add_heading(
            slide, Inches(cx + 0.16), Inches(top_y + 0.70), Inches(card_w - 0.32), Inches(0.75),
            ar_title, font_size=Pt(15.5), color=NAVY, align=PP_ALIGN.CENTER, rtl=True, line_spacing=1.15,
        )
        add_body(
            slide, Inches(cx + 0.14), Inches(top_y + 1.46), Inches(card_w - 0.28), Inches(0.78),
            en_title, font_size=Pt(11.5), color=BODY_DARK, align=PP_ALIGN.CENTER, rtl=False, line_spacing=1.15,
        )
        # Glowing node on bottom edge
        add_oval(
            slide, Inches(cx + 0.72), Inches(top_y + card_h - 0.10),
            Inches(0.20), Inches(0.20), fill_color=GLOW_FILL, line_color=GLOW_BORDER, line_width=Pt(1.2),
        )


# ---------------------------------------------------------------------------
# Slide 03: Challenge & Opportunity
# ---------------------------------------------------------------------------
def _build_slide_03(prs) -> None:
    slide = add_blank_slide(prs)
    _add_standard_chrome(slide, "03")

    # Top-right header
    add_heading(
        slide, Inches(2.80), Inches(0.30), Inches(10.05), Inches(0.50),
        "هل يعمل النظام... أم يعمل الناس حوله؟",
        font_size=Pt(27), color=NAVY, align=PP_ALIGN.RIGHT, rtl=True,
    )
    add_heading(
        slide, Inches(2.80), Inches(0.80), Inches(10.05), Inches(0.42),
        "Does the system work... or do people work around it?",
        font_size=Pt(20), color=NAVY, align=PP_ALIGN.RIGHT, rtl=False,
    )
    _add_split_divider(slide, left_in=11.45, top_in=1.28, total_w_in=1.40, rtl_order=True)
    add_body(
        slide, Inches(2.80), Inches(1.40), Inches(10.05), Inches(0.32),
        "عندما تتشتت البيانات والمسؤوليات، تصبح الصورة التشغيلية ناقصة، وتضيع لحظة القرار.",
        font_size=Pt(14), color=BODY_DARK, align=PP_ALIGN.RIGHT, rtl=True,
    )
    add_body(
        slide, Inches(2.80), Inches(1.73), Inches(10.05), Inches(0.30),
        "When data and responsibilities are scattered, the operational picture becomes incomplete, and the moment of decision is lost.",
        font_size=Pt(12), color=BODY_GREY, align=PP_ALIGN.RIGHT, rtl=False,
    )

    # Left hero visual
    add_image(
        slide, _asset("slide_03_hero.png"),
        Inches(0.25), Inches(2.15), width=Inches(7.20), height=Inches(3.63),
    )

    # Right 3 stacked challenge cards
    challenges = [
        (
            "تشتت المعلومات",
            "Information Fragmentation",
            "مصادر متعددة وصورة غير مكتملة من البيانات.",
            "Multiple sources and an incomplete picture of data.",
            BURGUNDY_MUTED,
            "slide_03_icon_1.png",
        ),
        (
            "تعقيد الإجراءات",
            "Procedural Complexity",
            "مسارات وموافقات غير واضحة.",
            "Unclear workflows and approvals.",
            SLATE_BLUE,
            "slide_03_icon_2.png",
        ),
        (
            "تأخر الرؤية",
            "Delayed Visibility",
            "مؤشرات تصل بعد الوقت المناسب لاتخاذ القرار.",
            "Indicators arriving too late for decision-making.",
            BURGUNDY_MUTED,
            "slide_03_icon_3.png",
        ),
    ]
    for idx, (ar_t, en_t, ar_b, en_b, badge_col, icon_file) in enumerate(challenges):
        cy = 2.22 + idx * 1.14
        add_rect(
            slide, Inches(7.60), Inches(cy), Inches(5.30), Inches(0.88),
            fill_color=CARD_BG, line_color=CARD_BORDER, line_width=Pt(1), rounded=True, corner_radius=0.14,
        )
        add_rect(
            slide, Inches(11.80), Inches(cy + 0.04), Inches(1.06), Inches(0.80),
            fill_color=badge_col, rounded=True, corner_radius=0.16,
        )
        add_image(
            slide, _asset(icon_file),
            Inches(12.10), Inches(cy + 0.21), width=Inches(0.46), height=Inches(0.46),
        )
        _add_bilingual_lines(
            slide, 7.75, cy + 0.05, 3.92, 0.78,
            [
                (ar_t, 15, True, NAVY, True),
                (en_t, 11.5, True, BODY_DARK, False),
                (ar_b, 10.5, False, BODY_GREY, True),
                (en_b, 9.5, False, BODY_GREY, False),
            ],
            align=PP_ALIGN.RIGHT, line_spacing=1.05, space_after_pt=0,
        )

    # Bottom summary bar
    _add_parallelogram(
        slide, Inches(2.05), Inches(5.65), Inches(9.20), Inches(0.72),
        CARD_BG_ALT, line_color=CARD_BORDER, line_width=Pt(1), skew=0.08, alpha_pct=92,
    )
    summary_items = [
        (8.25, "عملية واضحة", "Clear Process"),
        (5.30, "بيانات موثوقة", "Reliable Data"),
        (2.35, "قرار وإجراء", "Decision & Action"),
    ]
    for sx, ar_s, en_s in summary_items:
        _add_bilingual_lines(
            slide, sx, 5.71, 2.70, 0.60,
            [(ar_s, 14.5, True, NAVY, True), (en_s, 11.5, True, BODY_DARK, False)],
            align=PP_ALIGN.CENTER, line_spacing=1.05, space_after_pt=0,
        )
    add_oval(slide, Inches(8.02), Inches(5.96), Inches(0.10), Inches(0.10), fill_color=BURGUNDY)
    add_oval(slide, Inches(5.08), Inches(5.96), Inches(0.10), Inches(0.10), fill_color=BURGUNDY)

    # Bottom footer quote
    add_line(slide, Inches(1.40), Inches(6.72), Inches(2.60), Inches(6.72), DIVIDER_GREY, width=Pt(1))
    add_line(slide, Inches(10.70), Inches(6.72), Inches(11.90), Inches(6.72), DIVIDER_GREY, width=Pt(1))
    _add_bilingual_lines(
        slide, 2.55, 6.52, 8.20, 0.72,
        [
            ("القيمة ليست في امتلاك نظام جديد فقط، بل في تحسين الطريقة التي تعمل بها المؤسسة.", 13.5, True, BODY_DARK, True),
            ("Value is not just in having a new system, but in improving the way the organization operates.", 11.5, False, BODY_GREY, False),
        ],
        align=PP_ALIGN.CENTER, line_spacing=1.15, space_after_pt=1,
    )


# ---------------------------------------------------------------------------
# Slide 04: Who We Are
# ---------------------------------------------------------------------------
def _build_slide_04(prs) -> None:
    slide = add_blank_slide(prs)
    _add_standard_chrome(slide, None)

    # Bottom-left skyline
    add_image(
        slide, _asset("slide_04_skyline.png"),
        Inches(0.0), Inches(5.00), width=Inches(2.99), height=Inches(2.50),
    )
    # Bottom-right page badge (matches original slide_04.png)
    _add_page_badge(slide, "04", left_in=12.09, top_in=6.85)

    # Top-right header
    add_heading(
        slide, Inches(8.00), Inches(0.32), Inches(4.67), Inches(0.55),
        "من نحن؟", font_size=Pt(32), color=NAVY, align=PP_ALIGN.RIGHT, rtl=True,
    )
    add_heading(
        slide, Inches(8.00), Inches(0.88), Inches(4.67), Inches(0.42),
        "WHO WE ARE?", font_size=Pt(21), color=NAVY, align=PP_ALIGN.RIGHT, rtl=False,
    )
    _add_split_divider(slide, left_in=11.10, top_in=1.35, total_w_in=1.55, rtl_order=True)

    # Center intro
    _add_bilingual_lines(
        slide, 0.90, 1.48, 11.53, 1.55,
        [
            ("شركة تربط بين الإدارة والعمليات والتقنية لبناء قيمة تشغيلية قابلة للقياس.", 17.5, True, NAVY, True),
            ("Connecting management, operations, and technology to build measurable operational value.", 15, True, NAVY, False),
            (
                "ACS Business Solutions شركة متخصصة في حلول الأعمال والتحول الرقمي والخدمات التشغيلية، (لولخدمات التشغيلية، تساعد المؤسسات على تبسيط عملياتها، وتوحيد بياناتها، ورفع جودة القرار من خلال حلول عملية قابلة للاستخدام والقياس.",
                12, False, BODY_DARK, True,
            ),
            (
                "ACS Business Solutions specializes in business solutions, digital transformation, and operational services, helping organizations simplify processes, unify data, and enhance decision quality through practical, usable, and measurable solutions.",
                11, False, BODY_GREY, False,
            ),
        ],
        align=PP_ALIGN.CENTER, line_spacing=1.15, space_after_pt=2,
    )

    # 3 slanted pillar cards (Management right, Operations center, Tech & Data left)
    pillars = [
        ("slide_04_icon_1.png", "الإدارة", "Management", "الأهداف والقرارات", "Goals & Decisions"),
        ("slide_04_icon_2.png", "العمليات", "Operations", "الإجراءات والمسؤوليات والجودة", "Processes, Responsibilities & Quality"),
        ("slide_04_icon_3.png", "التقنية والبيانات", "Technology & Data", "الأنظمة والتكامل والذكاء", "Systems, Integration & Intelligence"),
    ]
    for idx, (icon_f, ar_t, en_t, ar_s, en_s) in enumerate(pillars):
        px = 8.55 - idx * 3.65
        _add_parallelogram(
            slide, Inches(px), Inches(3.15), Inches(3.45), Inches(1.58),
            CARD_BG, line_color=CARD_BORDER, line_width=Pt(1), skew=0.10, alpha_pct=92,
        )
        add_image(
            slide, _asset(icon_f),
            Inches(px + 1.48), Inches(3.26), width=Inches(0.48), height=Inches(0.42),
        )
        _add_bilingual_lines(
            slide, px + 0.18, 3.72, 3.09, 0.96,
            [
                (ar_t, 15, True, NAVY, True),
                (en_t, 12, True, BODY_DARK, False),
                (ar_s, 10.5, False, BODY_GREY, True),
                (en_s, 9.5, False, BODY_GREY, False),
            ],
            align=PP_ALIGN.CENTER, line_spacing=1.08, space_after_pt=0,
        )

    # Converging connector lines
    add_line(slide, Inches(3.25), Inches(4.73), Inches(3.25), Inches(5.05), SLATE_BLUE, width=Pt(1.2))
    add_line(slide, Inches(10.05), Inches(4.73), Inches(10.05), Inches(5.05), SLATE_BLUE, width=Pt(1.2))
    add_line(slide, Inches(3.25), Inches(5.05), Inches(10.05), Inches(5.05), SLATE_BLUE, width=Pt(1.2))
    add_line(slide, Inches(6.66), Inches(4.73), Inches(6.66), Inches(5.38), BURGUNDY, width=Pt(1.5))

    # Central outcome pill
    pill = add_rect(
        slide, Inches(3.80), Inches(5.38), Inches(5.73), Inches(0.80),
        fill_color=NAVY_DARK, line_color=BURGUNDY, line_width=Pt(2), rounded=True, corner_radius=0.5,
    )
    tf = pill.text_frame
    configure_text_frame(tf, word_wrap=True, margins=0, vertical_anchor=MSO_ANCHOR.MIDDLE)
    p1 = tf.paragraphs[0]
    set_rtl_paragraph(p1, rtl=True, align=PP_ALIGN.CENTER, line_spacing=1.1)
    format_run(p1.add_run(), "قيمة تشغيلية قابلة للقياس", font_size=Pt(16.5), bold=True, color=WHITE)
    p2 = tf.add_paragraph()
    set_rtl_paragraph(p2, rtl=False, align=PP_ALIGN.CENTER, line_spacing=1.1)
    format_run(p2.add_run(), "Measurable Operational Value", font_size=Pt(13), bold=False, color=WHITE)

    # Bottom footer
    _add_split_divider(slide, left_in=5.95, top_in=6.48, total_w_in=1.40, rtl_order=False)
    _add_bilingual_lines(
        slide, 2.50, 6.56, 8.33, 0.72,
        [
            ("نفهم الهدف، نصمم الحل، ونمكّن الفريق من تشغيله وتحسينه.", 14, True, BODY_DARK, True),
            ("We understand the goal, design the solution, and empower the team to operate and improve it.", 11.5, False, BODY_GREY, False),
        ],
        align=PP_ALIGN.CENTER, line_spacing=1.15, space_after_pt=1,
    )


# ---------------------------------------------------------------------------
# Slide 05: Vision, Mission & Values
# ---------------------------------------------------------------------------
def _build_slide_05(prs) -> None:
    slide = add_blank_slide(prs)
    set_slide_background(slide, BG_LIGHT)
    _add_bg_ribbons(slide)

    # Scenic skyline upper-left (placed behind logo)
    add_image(
        slide, _asset("slide_05_skyline.png"),
        Inches(1.67), Inches(0.73), width=Inches(5.93), height=Inches(2.70),
    )

    add_image(
        slide, _asset("slide_01_logo.png"),
        Inches(0.68), Inches(0.42), width=Inches(1.22), height=Inches(1.01),
    )
    _add_split_divider(slide, left_in=0.68, top_in=1.67, total_w_in=0.96, rtl_order=False)
    _add_page_badge(slide, "05")

    # Top-right header
    add_heading(
        slide, Inches(6.50), Inches(0.40), Inches(6.28), Inches(0.70),
        "الرؤية والرسالة والقيم", font_size=Pt(35), color=NAVY, align=PP_ALIGN.RIGHT, rtl=True,
    )
    add_heading(
        slide, Inches(6.50), Inches(1.15), Inches(6.28), Inches(0.48),
        "VISION, MISSION & VALUES", font_size=Pt(22), color=NAVY, align=PP_ALIGN.RIGHT, rtl=False,
    )
    _add_split_divider(slide, left_in=11.20, top_in=1.74, total_w_in=1.58, rtl_order=True)
    add_body(
        slide, Inches(6.80), Inches(1.88), Inches(5.98), Inches(0.32),
        "مبادئ واضحة تقود الحل، وتمنح التنفيذ اتساقًا وثقة.",
        font_size=Pt(14.5), color=BODY_DARK, align=PP_ALIGN.RIGHT, rtl=True,
    )
    add_body(
        slide, Inches(6.80), Inches(2.22), Inches(5.98), Inches(0.30),
        "Clear principles guiding the solution, giving execution consistency and confidence.",
        font_size=Pt(11.5), color=BODY_GREY, align=PP_ALIGN.RIGHT, rtl=False,
    )

    # Vision (Right) & Mission (Left) cards
    vm_cards = [
        (
            7.40, 5.20, SLATE_BLUE, "slide_05_icon_vision.png",
            "الرؤية", "VISION",
            "أن نكون شريكًا موثوقًا للمؤسسات في بناء أعمال رقمية ذكية ومستدامة.",
            "To be a trusted partner for organizations in building smart, sustainable digital businesses.",
        ),
        (
            2.30, 4.90, BURGUNDY_MUTED, "slide_05_icon_mission.png",
            "الرسالة", "MISSION",
            "تقديم حلول عملية ومتكاملة تربط كفاءة التشغيل بموثوقية البيانات وجودة القرار، وتدعم التحسين المستمر.",
            "Delivering practical, integrated solutions linking operational efficiency with data reliability and decision quality, supporting continuous improvement.",
        ),
    ]
    for cx, cw, rib_col, ic_file, ar_h, en_h, ar_b, en_b in vm_cards:
        _add_parallelogram(
            slide, Inches(cx), Inches(3.05), Inches(cw), Inches(1.72),
            CARD_BG, line_color=CARD_BORDER, line_width=Pt(1), skew=0.09, alpha_pct=92,
        )
        _add_parallelogram(
            slide, Inches(cx + cw - 1.15), Inches(3.05), Inches(0.95), Inches(0.75),
            rib_col, skew=0.22, alpha_pct=90,
        )
        add_image(
            slide, _asset(ic_file),
            Inches(cx + cw - 0.90), Inches(3.18), width=Inches(0.46), height=Inches(0.46),
        )
        _add_bilingual_lines(
            slide, cx + 0.25, 3.16, cw - 1.50, 1.52,
            [
                (ar_h, 17, True, NAVY, True),
                (en_h, 11.5, True, BODY_DARK, False),
                (ar_b, 11.5, False, BODY_DARK, True),
                (en_b, 9.5, False, BODY_GREY, False),
            ],
            align=PP_ALIGN.RIGHT, line_spacing=1.12, space_after_pt=1,
        )

    # Our Values divider + heading
    add_line(slide, Inches(1.90), Inches(5.38), Inches(5.65), Inches(5.38), BURGUNDY, width=Pt(1))
    add_line(slide, Inches(7.68), Inches(5.38), Inches(11.43), Inches(5.38), BURGUNDY, width=Pt(1))
    _add_bilingual_lines(
        slide, 5.65, 5.02, 2.03, 0.65,
        [("قيمنا", 19, True, NAVY, True), ("OUR VALUES", 12.5, True, NAVY, False)],
        align=PP_ALIGN.CENTER, line_spacing=1.05, space_after_pt=0,
    )

    # 5 Value cards (right-to-left)
    values = [
        ("slide_05_val_1.png", "فهم العمل قبل\nاختيار التقنية", "Understand business before\nchoosing technology"),
        ("slide_05_val_2.png", "وضوح المسؤوليات\nوالحوكمة", "Clear responsibilities &\ngovernance"),
        ("slide_05_val_3.png", "حلول قابلة\nللتوسع والصيانة", "Scalable & maintainable\nsolutions"),
        ("slide_05_val_4.png", "قياس الأثر\nوالتحسين المستمر", "Impact measurement &\ncontinuous improvement"),
        ("slide_05_val_5.png", "شراكة وتمكين\nفرق العمل", "Partnership & team\nempowerment"),
    ]
    for idx, (ic_f, ar_v, en_v) in enumerate(values):
        vx = 10.32 - idx * 2.45
        _add_parallelogram(
            slide, Inches(vx), Inches(5.78), Inches(2.35), Inches(0.92),
            CARD_BG, line_color=CARD_BORDER, line_width=Pt(1), skew=0.10, alpha_pct=92,
        )
        add_image(
            slide, _asset(ic_f),
            Inches(vx + 1.68), Inches(5.96), width=Inches(0.48), height=Inches(0.48),
        )
        _add_bilingual_lines(
            slide, vx + 0.14, 5.84, 1.48, 0.80,
            [(ar_v, 10.5, True, NAVY, True), (en_v, 8.2, False, BODY_GREY, False)],
            align=PP_ALIGN.RIGHT, line_spacing=1.08, space_after_pt=1,
        )


# ---------------------------------------------------------------------------
# Slide 06: Our Capabilities & Services
# ---------------------------------------------------------------------------
def _build_slide_06(prs) -> None:
    slide = add_blank_slide(prs)
    _add_standard_chrome(slide, "06")

    # Top-right header
    add_heading(
        slide, Inches(6.20), Inches(0.35), Inches(6.58), Inches(0.55),
        "قدراتنا وخدماتنا", font_size=Pt(32), color=NAVY, align=PP_ALIGN.RIGHT, rtl=True,
    )
    add_heading(
        slide, Inches(6.20), Inches(0.92), Inches(6.58), Inches(0.45),
        "OUR CAPABILITIES & SERVICES", font_size=Pt(22), color=NAVY, align=PP_ALIGN.RIGHT, rtl=False,
    )
    _add_split_divider(slide, left_in=11.35, top_in=1.42, total_w_in=1.42, rtl_order=True)
    add_body(
        slide, Inches(4.50), Inches(1.56), Inches(8.28), Inches(0.32),
        "أربع قدرات تتكامل حول نتيجة واحدة: تشغيل مترابط وقرار أوضح.",
        font_size=Pt(14.5), color=BODY_DARK, align=PP_ALIGN.RIGHT, rtl=True,
    )
    add_body(
        slide, Inches(3.80), Inches(1.90), Inches(8.98), Inches(0.30),
        "Four capabilities integrated around a single outcome: interconnected operations and clearer decisions.",
        font_size=Pt(12), color=BODY_GREY, align=PP_ALIGN.RIGHT, rtl=False,
    )

    # 4 Capability cards (right-to-left)
    caps = [
        (
            "slide_06_icon_1.png",
            "استشارات الأعمال\nوالتطوير المؤسسي",
            "Business Consulting &\nCorporate Development",
            "تحليل العمليات، تحديد الفجوات،\nتصميم الإجراءات والحوكمة.",
            "Process analysis, gap identification,\nprocess design & governance.",
        ),
        (
            "slide_06_icon_2.png",
            "الحلول التقنية\nوالتحول الرقمي",
            "Technical Solutions &\nDigital Transformation",
            "أنظمة، تطبيقات، تكامل بيانات،\nواستضافة وتشغيل.",
            "Systems, applications, data\nintegration, hosting & operations.",
        ),
        (
            "slide_06_icon_3.png",
            "الذكاء الاصطناعي\nوذكاء الأعمال",
            "Artificial Intelligence &\nBusiness Intelligence",
            "لوحات مؤشرات، جودة البيانات،\nتحليل الأداء، وأتمتة ذكية منضبطة.",
            "Dashboards, data quality,\nperformance analytics &\ndisciplined smart automation.",
        ),
        (
            "slide_06_icon_4.png",
            "الخدمات التشغيلية\nوالبحثية",
            "Operational & Research\nServices",
            "مراكز الاتصال، تجربة العملاء، البحوث\nالتسويقية، والفعاليات.",
            "Contact centers, customer\nexperience, marketing research\n& events.",
        ),
    ]
    for idx, (ic_f, ar_t, en_t, ar_b, en_b) in enumerate(caps):
        cx = 9.75 - idx * 3.05
        _add_parallelogram(
            slide, Inches(cx), Inches(2.55), Inches(2.90), Inches(2.75),
            CARD_BG, line_color=CARD_BORDER, line_width=Pt(1), skew=0.12, alpha_pct=92,
        )
        add_image(
            slide, _asset(ic_f),
            Inches(cx + 1.18), Inches(2.74), width=Inches(0.56), height=Inches(0.50),
        )
        _add_bilingual_lines(
            slide, cx + 0.16, 3.30, 2.58, 1.90,
            [
                (ar_t, 13.5, True, NAVY, True),
                (en_t, 10.5, True, BODY_DARK, False),
                (ar_b, 9.5, False, BODY_GREY, True),
                (en_b, 8.8, False, BODY_GREY, False),
            ],
            align=PP_ALIGN.CENTER, line_spacing=1.10, space_after_pt=2,
        )

    # Bottom Outcome banner
    add_line(slide, Inches(2.20), Inches(6.50), Inches(3.10), Inches(6.50), BURGUNDY, width=Pt(1))
    add_line(slide, Inches(10.23), Inches(6.50), Inches(11.13), Inches(6.50), BURGUNDY, width=Pt(1))
    _add_parallelogram(
        slide, Inches(3.20), Inches(6.14), Inches(6.93), Inches(0.72),
        CARD_BG_ALT, line_color=CARD_BORDER, line_width=Pt(1), skew=0.10, alpha_pct=92,
    )
    _add_bilingual_lines(
        slide, 3.40, 6.20, 6.53, 0.60,
        [
            ("النتيجة: حلول مترابطة، تكلفة أوضح، وتجربة أفضل.", 14.5, True, NAVY, True),
            ("Outcome: Interconnected solutions, clearer costs, and better experience.", 11.5, True, BODY_DARK, False),
        ],
        align=PP_ALIGN.CENTER, line_spacing=1.12, space_after_pt=1,
    )


def build_slides(prs) -> None:
    """Append Slides 1-6 to the given Presentation."""
    _build_slide_01(prs)
    _build_slide_02(prs)
    _build_slide_03(prs)
    _build_slide_04(prs)
    _build_slide_05(prs)
    _build_slide_06(prs)
