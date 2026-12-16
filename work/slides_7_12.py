"""Slide builders for Slides 7-12 of the ACS Business Solutions deck."""

from __future__ import annotations

import os
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

import work.common as common

ASSETS_DIR = os.path.join(os.path.dirname(__file__), "assets")

# Palette sampled from slides 07-12
BG_COLOR = common.rgb("#F3F6FB")
RIBBON_BLUE = common.rgb("#E3ECF8")
RIBBON_MAUVE = common.rgb("#EADCE4")

NAVY = common.rgb("#0D2240")
SLATE = common.rgb("#334155")
MUTED = common.rgb("#475569")
BURGUNDY = common.rgb("#8E2C45")
BURGUNDY_LIGHT = common.rgb("#E6D0D8")
WHITE = common.rgb("#FFFFFF")

PANEL_BG = common.rgb("#EDF2FA")
PANEL_BORDER = common.rgb("#DCE5F2")
CARD_BG = common.rgb("#F8FAFD")
CARD_BORDER = common.rgb("#D5DFEE")

BADGE_BLUE = common.rgb("#395E8A")
BADGE_MAUVE = common.rgb("#743C63")

ICON_BOX_BLUE = common.rgb("#85A4C3")
ICON_BOX_MAUVE = common.rgb("#C5A3B3")
ICON_BOX_DARK_BLUE = common.rgb("#6D8FB3")
ICON_BOX_DARK_MAUVE = common.rgb("#9E5166")

DIVIDER_GRAY = common.rgb("#CBD5E1")
BANNER_BG = common.rgb("#F5F8FD")


def _asset(filename: str) -> str:
    return os.path.join(ASSETS_DIR, filename)


def _add_slide_chrome(slide, slide_num: int) -> None:
    """Add shared background, subtle diagonal ribbons, ACS logo, and footer badge."""
    common.set_slide_background(slide, BG_COLOR)

    # Subtle diagonal background ribbons (top-left & bottom-right)
    rib_tl = slide.shapes.add_shape(
        MSO_SHAPE.PARALLELOGRAM, Inches(2.1), Inches(-0.2), Inches(1.4), Inches(2.8)
    )
    rib_tl.fill.solid()
    rib_tl.fill.fore_color.rgb = RIBBON_BLUE
    rib_tl.line.fill.background()

    rib_tl2 = slide.shapes.add_shape(
        MSO_SHAPE.PARALLELOGRAM, Inches(3.2), Inches(-0.2), Inches(0.55), Inches(2.6)
    )
    rib_tl2.fill.solid()
    rib_tl2.fill.fore_color.rgb = RIBBON_MAUVE
    rib_tl2.line.fill.background()

    rib_br = slide.shapes.add_shape(
        MSO_SHAPE.PARALLELOGRAM, Inches(11.1), Inches(5.1), Inches(1.4), Inches(2.6)
    )
    rib_br.fill.solid()
    rib_br.fill.fore_color.rgb = RIBBON_BLUE
    rib_br.line.fill.background()

    rib_br2 = slide.shapes.add_shape(
        MSO_SHAPE.PARALLELOGRAM, Inches(12.2), Inches(5.3), Inches(0.65), Inches(2.4)
    )
    rib_br2.fill.solid()
    rib_br2.fill.fore_color.rgb = RIBBON_MAUVE
    rib_br2.line.fill.background()

    # Top-left ACS logo + short two-tone divider
    common.add_image(
        slide,
        _asset("slide_07_acs_logo.png"),
        Inches(0.402),
        Inches(0.235),
        Inches(0.941),
        Inches(0.794),
    )
    common.add_line(
        slide, Inches(0.42), Inches(1.16), Inches(0.86), Inches(1.16), BURGUNDY, Pt(2)
    )
    common.add_line(
        slide, Inches(0.86), Inches(1.16), Inches(1.30), Inches(1.16), DIVIDER_GRAY, Pt(1.5)
    )

    # Bottom-left slide number parallelogram badge + light trailing parallelogram
    trail = slide.shapes.add_shape(
        MSO_SHAPE.PARALLELOGRAM, Inches(0.98), Inches(6.90), Inches(0.52), Inches(0.29)
    )
    trail.fill.solid()
    trail.fill.fore_color.rgb = BURGUNDY_LIGHT
    trail.line.fill.background()

    badge = slide.shapes.add_shape(
        MSO_SHAPE.PARALLELOGRAM, Inches(0.38), Inches(6.90), Inches(0.84), Inches(0.29)
    )
    badge.fill.solid()
    badge.fill.fore_color.rgb = BURGUNDY
    badge.line.fill.background()
    tf = badge.text_frame
    common.configure_text_frame(tf, word_wrap=False, margins=0, vertical_anchor=MSO_ANCHOR.MIDDLE)
    common.set_rtl_paragraph(tf.paragraphs[0], rtl=False, align=PP_ALIGN.CENTER, line_spacing=1.0)
    common.format_run(
        tf.paragraphs[0].add_run(),
        f"{slide_num:02d}",
        font_size=Pt(13),
        bold=True,
        color=WHITE,
    )


def _add_right_header(
    slide,
    ar_title: str,
    en_title: str,
    ar_sub: str,
    en_sub: str,
) -> None:
    """Add right-aligned bilingual header used on Slides 8-12."""
    common.add_heading(
        slide,
        Inches(3.2),
        Inches(0.22),
        Inches(9.65),
        Inches(0.58),
        ar_title,
        font_size=Pt(28),
        color=NAVY,
        align=PP_ALIGN.RIGHT,
        rtl=True,
    )
    common.add_heading(
        slide,
        Inches(3.2),
        Inches(0.80),
        Inches(9.65),
        Inches(0.36),
        en_title,
        font_size=Pt(16),
        color=NAVY,
        align=PP_ALIGN.RIGHT,
        rtl=False,
    )
    common.add_line(
        slide, Inches(11.35), Inches(1.22), Inches(12.10), Inches(1.22), DIVIDER_GRAY, Pt(1.5)
    )
    common.add_line(
        slide, Inches(12.10), Inches(1.22), Inches(12.85), Inches(1.22), BURGUNDY, Pt(2)
    )
    common.add_body(
        slide,
        Inches(3.2),
        Inches(1.28),
        Inches(9.65),
        Inches(0.30),
        ar_sub,
        font_size=Pt(14),
        color=SLATE,
        align=PP_ALIGN.RIGHT,
        rtl=True,
    )
    common.add_body(
        slide,
        Inches(3.2),
        Inches(1.58),
        Inches(9.65),
        Inches(0.28),
        en_sub,
        font_size=Pt(12),
        color=SLATE,
        align=PP_ALIGN.RIGHT,
        rtl=False,
    )


def _add_bottom_banner(
    slide,
    ar_text: str,
    en_text: str,
    left: float = 3.25,
    width: float = 6.83,
    top: float = 6.46,
    height: float = 0.68,
    ar_bold_prefix: str | None = None,
    en_bold_prefix: str | None = None,
    ar_prefix_color=BURGUNDY,
) -> None:
    """Add centered bottom banner pill with left & right burgundy accent lines."""
    mid_y = top + height / 2.0
    common.add_line(
        slide, Inches(left - 1.15), Inches(mid_y), Inches(left - 0.15), Inches(mid_y), BURGUNDY, Pt(1.25)
    )
    common.add_line(
        slide, Inches(left + width + 0.15), Inches(mid_y), Inches(left + width + 1.15), Inches(mid_y), BURGUNDY, Pt(1.25)
    )

    card = common.add_rect(
        slide,
        Inches(left),
        Inches(top),
        Inches(width),
        Inches(height),
        fill_color=BANNER_BG,
        line_color=CARD_BORDER,
        line_width=Pt(1),
        rounded=True,
        corner_radius=0.18,
    )
    # Add two paragraphs inside the banner text frame
    tf = card.text_frame
    common.configure_text_frame(
        tf, word_wrap=True, margins=Inches(0.06), vertical_anchor=MSO_ANCHOR.MIDDLE
    )

    p_ar = tf.paragraphs[0]
    common.set_rtl_paragraph(p_ar, rtl=True, align=PP_ALIGN.CENTER, line_spacing=1.12)
    if ar_bold_prefix:
        rest = ar_text[len(ar_bold_prefix) :] if ar_text.startswith(ar_bold_prefix) else ar_text
        common.format_run(
            p_ar.add_run(), ar_bold_prefix, font_size=Pt(14), bold=True, color=ar_prefix_color
        )
        if rest and rest != ar_text:
            common.format_run(p_ar.add_run(), rest, font_size=Pt(14), bold=True, color=NAVY)
    else:
        common.format_run(p_ar.add_run(), ar_text, font_size=Pt(14), bold=True, color=NAVY)

    p_en = tf.add_paragraph()
    common.set_rtl_paragraph(p_en, rtl=False, align=PP_ALIGN.CENTER, line_spacing=1.12)
    if en_bold_prefix:
        rest_en = en_text[len(en_bold_prefix) :] if en_text.startswith(en_bold_prefix) else en_text
        common.format_run(
            p_en.add_run(), en_bold_prefix, font_size=Pt(11.5), bold=True, color=NAVY
        )
        if rest_en and rest_en != en_text:
            common.format_run(p_en.add_run(), rest_en, font_size=Pt(11.5), bold=False, color=SLATE)
    else:
        common.format_run(p_en.add_run(), en_text, font_size=Pt(11.5), bold=False, color=SLATE)


def _add_bilingual_pair(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    ar_text: str,
    en_text: str,
    ar_size: Pt = Pt(14),
    en_size: Pt = Pt(11),
    ar_bold: bool = True,
    en_bold: bool = False,
    ar_color=NAVY,
    en_color=SLATE,
    align: PP_ALIGN = PP_ALIGN.RIGHT,
) -> None:
    """Add an Arabic + English two-line textbox."""
    tb = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = tb.text_frame
    common.configure_text_frame(tf, word_wrap=True, margins=0, vertical_anchor=MSO_ANCHOR.MIDDLE)

    p1 = tf.paragraphs[0]
    common.set_rtl_paragraph(p1, rtl=True, align=align, line_spacing=1.12)
    common.format_run(p1.add_run(), ar_text, font_size=ar_size, bold=ar_bold, color=ar_color)

    p2 = tf.add_paragraph()
    common.set_rtl_paragraph(p2, rtl=False, align=align, line_spacing=1.12)
    common.format_run(p2.add_run(), en_text, font_size=en_size, bold=en_bold, color=en_color)


# ---------------------------------------------------------------------------
# Slide 07: Consulting & Business Design
# ---------------------------------------------------------------------------
def build_slide_07(prs) -> None:
    slide = common.add_blank_slide(prs)
    _add_slide_chrome(slide, 7)

    # Centered Header
    common.add_heading(
        slide,
        Inches(2.2),
        Inches(0.20),
        Inches(8.93),
        Inches(0.58),
        "الاستشارات وتصميم الأعمال",
        font_size=Pt(30),
        color=NAVY,
        align=PP_ALIGN.CENTER,
        rtl=True,
    )
    common.add_heading(
        slide,
        Inches(2.2),
        Inches(0.78),
        Inches(8.93),
        Inches(0.36),
        "CONSULTING & BUSINESS DESIGN",
        font_size=Pt(17),
        color=NAVY,
        align=PP_ALIGN.CENTER,
        rtl=False,
    )
    common.add_line(
        slide, Inches(6.05), Inches(1.22), Inches(6.67), Inches(1.22), BURGUNDY, Pt(2)
    )
    common.add_line(
        slide, Inches(6.67), Inches(1.22), Inches(7.29), Inches(1.22), DIVIDER_GRAY, Pt(1.5)
    )
    common.add_body(
        slide,
        Inches(2.0),
        Inches(1.28),
        Inches(9.33),
        Inches(0.30),
        "نفهم طريقة العمل قبل أن نرسم النظام أو نختار الأداة.",
        font_size=Pt(14.5),
        color=SLATE,
        align=PP_ALIGN.CENTER,
        rtl=True,
    )
    common.add_body(
        slide,
        Inches(2.0),
        Inches(1.58),
        Inches(9.33),
        Inches(0.26),
        "We understand the way of working before we map the system or choose the tool.",
        font_size=Pt(12),
        color=SLATE,
        align=PP_ALIGN.CENTER,
        rtl=False,
    )

    # Center Hero Illustration
    common.add_image(
        slide,
        _asset("slide_07_funnel_hero.png"),
        Inches(4.608),
        Inches(2.083),
        Inches(4.118),
        Inches(4.069),
    )

    # Left Panel: Deliverables
    common.add_rect(
        slide,
        Inches(0.38),
        Inches(2.58),
        Inches(4.22),
        Inches(3.48),
        fill_color=PANEL_BG,
        line_color=PANEL_BORDER,
        line_width=Pt(1),
        rounded=True,
        corner_radius=0.06,
    )
    # Left Panel Header Pill
    common.add_shape_with_text(
        slide,
        Inches(1.30),
        Inches(2.30),
        Inches(2.38),
        Inches(0.50),
        text="المخرجات\nDELIVERABLES",
        fill_color=BADGE_BLUE,
        line_color=None,
        rounded=True,
        corner_radius=0.25,
        font_size=Pt(12.5),
        bold=True,
        text_color=WHITE,
        align=PP_ALIGN.CENTER,
        rtl=True,
        line_spacing=1.05,
    )

    left_items = [
        ("تشخيص واضح", "Clear Diagnosis", "slide_07_icon_l1.png"),
        ("خرائط إجراءات", "Process Maps", "slide_07_icon_l2.png"),
        ("نطاق وأولويات", "Scope & Priorities", "slide_07_icon_l3.png"),
        ("معايير قبول ومؤشرات أداء", "Acceptance Criteria & KPIs", "slide_07_icon_l4.png"),
    ]
    for idx, (ar_t, en_t, icon_file) in enumerate(left_items):
        row_y = 2.98 + idx * 0.725
        common.add_rect(
            slide,
            Inches(0.52),
            Inches(row_y),
            Inches(3.94),
            Inches(0.60),
            fill_color=CARD_BG,
            line_color=CARD_BORDER,
            line_width=Pt(0.75),
            rounded=True,
            corner_radius=0.18,
        )
        common.add_rect(
            slide,
            Inches(3.66),
            Inches(row_y + 0.05),
            Inches(0.72),
            Inches(0.50),
            fill_color=ICON_BOX_MAUVE,
            line_color=None,
            rounded=True,
            corner_radius=0.2,
        )
        common.add_image(
            slide,
            _asset(icon_file),
            Inches(3.81),
            Inches(row_y + 0.10),
            Inches(0.42),
            Inches(0.40),
        )
        _add_bilingual_pair(
            slide,
            0.64,
            row_y + 0.04,
            2.90,
            0.52,
            ar_t,
            en_t,
            ar_size=Pt(13.5),
            en_size=Pt(10.5),
        )

    # Right Panel: What We Do
    common.add_rect(
        slide,
        Inches(8.73),
        Inches(2.58),
        Inches(4.22),
        Inches(3.48),
        fill_color=PANEL_BG,
        line_color=PANEL_BORDER,
        line_width=Pt(1),
        rounded=True,
        corner_radius=0.06,
    )
    common.add_shape_with_text(
        slide,
        Inches(9.65),
        Inches(2.30),
        Inches(2.38),
        Inches(0.50),
        text="نقوم بـ\nWHAT WE DO",
        fill_color=BADGE_MAUVE,
        line_color=None,
        rounded=True,
        corner_radius=0.25,
        font_size=Pt(12.5),
        bold=True,
        text_color=WHITE,
        align=PP_ALIGN.CENTER,
        rtl=True,
        line_spacing=1.05,
    )

    right_items = [
        ("تحليل الواقع الحالي AS-IS", "Current State Analysis (AS-IS)", "slide_07_icon_r1.png"),
        ("تحديد الفجوات والأولويات", "Identifying Gaps & Priorities", "slide_07_icon_r2.png"),
        ("تصميم الإجراءات المستهدفة TO-BE", "Target Process Design (TO-BE)", "slide_07_icon_r3.png"),
        ("تعريف الأدوار والصلاحيات والموافقات", "Defining Roles, Authorities & Approvals", "slide_07_icon_r4.png"),
    ]
    for idx, (ar_t, en_t, icon_file) in enumerate(right_items):
        row_y = 2.98 + idx * 0.725
        common.add_rect(
            slide,
            Inches(8.87),
            Inches(row_y),
            Inches(3.94),
            Inches(0.60),
            fill_color=CARD_BG,
            line_color=CARD_BORDER,
            line_width=Pt(0.75),
            rounded=True,
            corner_radius=0.18,
        )
        common.add_rect(
            slide,
            Inches(12.01),
            Inches(row_y + 0.05),
            Inches(0.72),
            Inches(0.50),
            fill_color=ICON_BOX_BLUE,
            line_color=None,
            rounded=True,
            corner_radius=0.2,
        )
        common.add_image(
            slide,
            _asset(icon_file),
            Inches(12.16),
            Inches(row_y + 0.10),
            Inches(0.42),
            Inches(0.40),
        )
        _add_bilingual_pair(
            slide,
            8.98,
            row_y + 0.04,
            2.92,
            0.52,
            ar_t,
            en_t,
            ar_size=Pt(13),
            en_size=Pt(10),
        )

    _add_bottom_banner(
        slide,
        "من المدخلات المتفرقة إلى صورة تنفيذية واضحة.",
        "From scattered inputs to a clear actionable picture.",
        left=3.28,
        width=6.77,
        top=6.42,
        height=0.68,
    )


# ---------------------------------------------------------------------------
# Slide 08: Digital Transformation & Technical Engineering
# ---------------------------------------------------------------------------
def build_slide_08(prs) -> None:
    slide = common.add_blank_slide(prs)
    _add_slide_chrome(slide, 8)
    _add_right_header(
        slide,
        "التحول الرقمي والهندسة التقنية",
        "DIGITAL TRANSFORMATION & TECHNICAL ENGINEERING",
        "نصمم منظومة مترابطة... لا تطبيقات معزولة.",
        "We design an interconnected ecosystem... not isolated applications.",
    )

    # Left/Center 3D Ecosystem Hero
    common.add_image(
        slide,
        _asset("slide_08_ecosystem_hero.png"),
        Inches(0.147),
        Inches(1.887),
        Inches(7.304),
        Inches(3.554),
    )

    # Right 4 Layer Cards
    layers = [
        ("قنوات ومستخدمون", "Channels & Users", ICON_BOX_BLUE, "slide_08_icon_r1.png"),
        ("العمليات والأنظمة", "Operations & Systems", ICON_BOX_MAUVE, "slide_08_icon_r2.png"),
        ("التكامل والبيانات", "Integration & Data", ICON_BOX_BLUE, "slide_08_icon_r3.png"),
        ("التقارير والقرار", "Reports & Decisions", ICON_BOX_MAUVE, "slide_08_icon_r4.png"),
    ]
    for idx, (ar_t, en_t, box_color, icon_file) in enumerate(layers):
        cy = 2.15 + idx * 0.77
        # Connector line from hero stack
        common.add_line(
            slide, Inches(6.95), Inches(cy + 0.34), Inches(7.72), Inches(cy + 0.34), DIVIDER_GRAY, Pt(1.5)
        )
        common.add_rect(
            slide,
            Inches(7.72),
            Inches(cy),
            Inches(4.42),
            Inches(0.68),
            fill_color=CARD_BG,
            line_color=CARD_BORDER,
            line_width=Pt(0.75),
            rounded=True,
            corner_radius=0.18,
        )
        common.add_rect(
            slide,
            Inches(11.16),
            Inches(cy + 0.04),
            Inches(0.92),
            Inches(0.60),
            fill_color=box_color,
            line_color=None,
            rounded=True,
            corner_radius=0.18,
        )
        common.add_image(
            slide,
            _asset(icon_file),
            Inches(11.40),
            Inches(cy + 0.12),
            Inches(0.45),
            Inches(0.43),
        )
        _add_bilingual_pair(
            slide,
            7.88,
            cy + 0.06,
            3.14,
            0.56,
            ar_t,
            en_t,
            ar_size=Pt(14.5),
            en_size=Pt(11),
        )

    # Bottom Services Strip
    common.add_rect(
        slide,
        Inches(1.42),
        Inches(5.78),
        Inches(10.75),
        Inches(1.42),
        fill_color=CARD_BG,
        line_color=CARD_BORDER,
        line_width=Pt(1),
        rounded=True,
        corner_radius=0.10,
    )
    common.add_shape_with_text(
        slide,
        Inches(8.10),
        Inches(5.46),
        Inches(4.32),
        Inches(0.42),
        text="تشمل خدماتنا  |  Our Services Include",
        fill_color=BADGE_MAUVE,
        line_color=None,
        rounded=True,
        corner_radius=0.25,
        font_size=Pt(12.5),
        bold=True,
        text_color=WHITE,
        align=PP_ALIGN.CENTER,
        rtl=True,
    )

    services = [
        ("اختبار الحل\nوتمكين المستخدمين", "Solution Testing &\nUser Enablement", "slide_08_icon_b1.png"),
        ("إعداد الاستضافة\nوالنسخ الاحتياطي", "Hosting & Backup Setup", "slide_08_icon_b2.png"),
        ("تنظيف وترحيل\nوالتحقق من البيانات", "Data Cleansing, Migration\n& Validation", "slide_08_icon_b3.png"),
        ("التخصيص والتطوير\nوفق الحاجة", "Custom Development\nas Needed", "slide_08_icon_b4.png"),
        ("تنفيذ وتهيئة\nالأنظمة المؤسسية", "Enterprise Systems\nImplementation & Configuration", "slide_08_icon_b5.png"),
    ]
    col_w = 10.35 / 5.0
    start_x = 1.62
    for idx, (ar_t, en_t, icon_file) in enumerate(services):
        cx = start_x + idx * col_w
        if idx > 0:
            common.add_line(
                slide, Inches(cx), Inches(5.96), Inches(cx), Inches(7.04), DIVIDER_GRAY, Pt(0.75)
            )
        common.add_image(
            slide,
            _asset(icon_file),
            Inches(cx + col_w / 2 - 0.23),
            Inches(5.90),
            Inches(0.46),
            Inches(0.40),
        )
        _add_bilingual_pair(
            slide,
            cx + 0.06,
            6.32,
            col_w - 0.12,
            0.82,
            ar_t,
            en_t,
            ar_size=Pt(10.5),
            en_size=Pt(8.5),
            align=PP_ALIGN.CENTER,
        )


# ---------------------------------------------------------------------------
# Slide 09: Artificial Intelligence & Business Intelligence
# ---------------------------------------------------------------------------
def build_slide_09(prs) -> None:
    slide = common.add_blank_slide(prs)
    _add_slide_chrome(slide, 9)
    _add_right_header(
        slide,
        "الذكاء الاصطناعي وذكاء الأعمال",
        "ARTIFICIAL INTELLIGENCE & BUSINESS INTELLIGENCE",
        "البيانات تدخل مرة... وتعود قرارًا.",
        "Data enters once... and returns as a decision.",
    )

    # Top/Center AI Laptop & Dashboards Hero
    common.add_image(
        slide,
        _asset("slide_09_ai_hero.png"),
        Inches(0.196),
        Inches(1.495),
        Inches(8.873),
        Inches(2.157),
    )

    # Middle 5-Step Flow (Left to Right positions, RTL sequence 1..5 from right to left)
    flow_steps = [
        (0.56, "إجراء ومراجعة", "Action & Review", "slide_09_flow_5.png"),
        (3.01, "قرار أو تنبيه", "Decision or Alert", "slide_09_flow_4.png"),
        (5.46, "مؤشر أو تحليل", "Indicator or Analysis", "slide_09_flow_3.png"),
        (7.91, "بيانات موثوقة", "Reliable Data", "slide_09_flow_2.png"),
        (10.36, "حدث تشغيلي", "Operational Event", "slide_09_flow_1.png"),
    ]
    step_w = 2.22
    step_y = 3.68
    step_h = 0.68
    for idx, (sx, ar_t, en_t, icon_file) in enumerate(flow_steps):
        common.add_rect(
            slide,
            Inches(sx),
            Inches(step_y),
            Inches(step_w),
            Inches(step_h),
            fill_color=CARD_BG,
            line_color=CARD_BORDER,
            line_width=Pt(0.75),
            rounded=True,
            corner_radius=0.18,
        )
        common.add_image(
            slide,
            _asset(icon_file),
            Inches(sx + step_w - 0.56),
            Inches(step_y + 0.12),
            Inches(0.46),
            Inches(0.42),
        )
        _add_bilingual_pair(
            slide,
            sx + 0.08,
            step_y + 0.08,
            step_w - 0.68,
            0.52,
            ar_t,
            en_t,
            ar_size=Pt(11.5),
            en_size=Pt(9.0),
        )
        if idx < len(flow_steps) - 1:
            common.add_textbox(
                slide,
                Inches(sx + step_w + 0.01),
                Inches(step_y + 0.16),
                Inches(0.22),
                Inches(0.36),
                text="‹",
                font_size=Pt(18),
                bold=True,
                color=BADGE_BLUE,
                align=PP_ALIGN.CENTER,
                rtl=False,
            )

    # Bottom 2 Large Cards: AI (left) and BI (right)
    # Left Card: AI
    common.add_rect(
        slide,
        Inches(1.06),
        Inches(4.74),
        Inches(5.38),
        Inches(2.24),
        fill_color=CARD_BG,
        line_color=CARD_BORDER,
        line_width=Pt(1),
        rounded=True,
        corner_radius=0.10,
    )
    common.add_rect(
        slide,
        Inches(5.26),
        Inches(4.80),
        Inches(1.12),
        Inches(2.12),
        fill_color=ICON_BOX_MAUVE,
        line_color=None,
        rounded=True,
        corner_radius=0.10,
    )
    common.add_image(
        slide,
        _asset("slide_09_icon_ai.png"),
        Inches(5.50),
        Inches(5.54),
        Inches(0.64),
        Inches(0.63),
    )
    _add_bilingual_pair(
        slide,
        1.25,
        4.82,
        3.86,
        0.58,
        "الذكاء الاصطناعي AI",
        "Artificial Intelligence (AI)",
        ar_size=Pt(16.5),
        en_size=Pt(12.5),
        en_bold=True,
        en_color=NAVY,
    )
    ai_bullets = [
        "• تحليل الأنماط واستكشاف الفرص\nPattern analysis & opportunity discovery",
        "• اقتراح إجراءات وتوقعات\nRecommending actions & predictions",
        "• أتمتة المهام المتكررة\nAutomating repetitive tasks",
        "• دعم القرار مع مراجعة بشرية\nDecision support with human review",
    ]
    common.add_bullets(
        slide,
        Inches(1.22),
        Inches(5.44),
        Inches(3.92),
        Inches(1.48),
        items=ai_bullets,
        font_size=Pt(9.0),
        color=SLATE,
        align=PP_ALIGN.RIGHT,
        rtl=True,
        line_spacing=1.05,
        space_after=Pt(2),
        bullet_char="",
    )

    # Right Card: BI
    common.add_rect(
        slide,
        Inches(6.88),
        Inches(4.74),
        Inches(5.22),
        Inches(2.24),
        fill_color=CARD_BG,
        line_color=CARD_BORDER,
        line_width=Pt(1),
        rounded=True,
        corner_radius=0.10,
    )
    common.add_rect(
        slide,
        Inches(10.92),
        Inches(4.80),
        Inches(1.12),
        Inches(2.12),
        fill_color=ICON_BOX_BLUE,
        line_color=None,
        rounded=True,
        corner_radius=0.10,
    )
    common.add_image(
        slide,
        _asset("slide_09_icon_bi.png"),
        Inches(11.15),
        Inches(5.54),
        Inches(0.66),
        Inches(0.63),
    )
    _add_bilingual_pair(
        slide,
        7.05,
        4.82,
        3.72,
        0.58,
        "ذكاء الأعمال BI",
        "Business Intelligence (BI)",
        ar_size=Pt(16.5),
        en_size=Pt(12.5),
        en_bold=True,
        en_color=NAVY,
    )
    bi_bullets = [
        "• تعريف المؤشرات ومالكيها\nDefining metrics & owners",
        "• جودة البيانات\nData quality",
        "• لوحات حسب الدور\nRole-based dashboards",
        "• متابعة الانحرافات\nMonitoring deviations",
    ]
    common.add_bullets(
        slide,
        Inches(7.02),
        Inches(5.44),
        Inches(3.76),
        Inches(1.48),
        items=bi_bullets,
        font_size=Pt(9.0),
        color=SLATE,
        align=PP_ALIGN.RIGHT,
        rtl=True,
        line_spacing=1.05,
        space_after=Pt(2),
        bullet_char="",
    )


# ---------------------------------------------------------------------------
# Slide 10: Operational & Research Services
# ---------------------------------------------------------------------------
def build_slide_10(prs) -> None:
    slide = common.add_blank_slide(prs)
    _add_slide_chrome(slide, 10)
    _add_right_header(
        slide,
        "الخدمات التشغيلية والبحثية",
        "OPERATIONAL & RESEARCH SERVICES",
        "نجعل التشغيل جزءًا من الحل، لا مرحلة تأتي بعده.",
        "We make operations part of the solution, not an afterthought.",
    )

    # Top Hero Collage Banner
    common.add_image(
        slide,
        _asset("slide_10_banner_hero.png"),
        Inches(0.637),
        Inches(1.863),
        Inches(12.059),
        Inches(1.691),
    )

    # 3 Service Cards
    cards = [
        (
            0.34,
            "slide_10_thumb_events.png",
            "slide_10_icon_events.png",
            "إدارة الفعاليات\nوالجوائز",
            "Events & Awards\nManagement",
            "تصميم رحلة الفعالية، إدارة المشروع، الحوكمة والجودة، واعتماد المخرجات.",
            "Event journey design, project management, governance & quality, and deliverables approval.",
        ),
        (
            4.59,
            "slide_10_thumb_research.png",
            "slide_10_icon_research.png",
            "بحوث وخدمات\nتسويقية",
            "Marketing Research\n& Services",
            "المتسوق الخفي، تقييم الفروع ومراكز الاتصال، وقياس مستوى الخدمة.",
            "Mystery shopping, branch & contact center evaluation, and service level measurement.",
        ),
        (
            8.83,
            "slide_10_thumb_contact.png",
            "slide_10_icon_contact.png",
            "مراكز\nالاتصال",
            "Contact Centers",
            "تصميم وإدارة التشغيل، المكالمات الصادرة، تنظيم قوائم العملاء، ورفع الإنتاجية.",
            "Operations design & management, outbound calls, customer list organization, and boosting productivity.",
        ),
    ]
    card_w = 4.10
    card_y = 3.74
    card_h = 2.02
    for cx, thumb_file, icon_file, ar_t, en_t, ar_b, en_b in cards:
        common.add_rect(
            slide,
            Inches(cx),
            Inches(card_y),
            Inches(card_w),
            Inches(card_h),
            fill_color=CARD_BG,
            line_color=CARD_BORDER,
            line_width=Pt(1),
            rounded=True,
            corner_radius=0.08,
        )
        common.add_image(
            slide,
            _asset(thumb_file),
            Inches(cx + 0.05),
            Inches(card_y + 0.04),
            Inches(1.22),
            Inches(1.94),
        )
        common.add_image(
            slide,
            _asset(icon_file),
            Inches(cx + card_w - 0.66),
            Inches(card_y + 0.14),
            Inches(0.54),
            Inches(0.52),
        )
        _add_bilingual_pair(
            slide,
            cx + 1.44,
            card_y + 0.12,
            card_w - 2.16,
            0.78,
            ar_t,
            en_t,
            ar_size=Pt(13.5),
            en_size=Pt(10.5),
            en_bold=True,
            en_color=NAVY,
        )
        _add_bilingual_pair(
            slide,
            cx + 1.44,
            card_y + 0.94,
            card_w - 1.56,
            1.02,
            ar_b,
            en_b,
            ar_size=Pt(10),
            en_size=Pt(8.5),
            ar_bold=False,
            ar_color=SLATE,
        )

    _add_bottom_banner(
        slide,
        "حلقة القيمة: تخطيط ← تشغيل ← قياس ← تحسين",
        "Value Loop: Plan → Operate → Measure → Improve",
        left=3.02,
        width=7.29,
        top=6.34,
        height=0.72,
        ar_bold_prefix="حلقة القيمة:",
        en_bold_prefix="Value Loop:",
        ar_prefix_color=BURGUNDY,
    )


# ---------------------------------------------------------------------------
# Slide 11: Solutions & Products Portfolio
# ---------------------------------------------------------------------------
def build_slide_11(prs) -> None:
    slide = common.add_blank_slide(prs)
    _add_slide_chrome(slide, 11)
    _add_right_header(
        slide,
        "محفظة الحلول والمنتجات",
        "SOLUTIONS & PRODUCTS PORTFOLIO",
        "نختار الحل وفق العمل، لا العكس.",
        "We choose the solution based on the business, not the other way around.",
    )

    # Left Pedestal Hero
    common.add_image(
        slide,
        _asset("slide_11_pedestal_hero.png"),
        Inches(0.147),
        Inches(1.324),
        Inches(5.417),
        Inches(4.927),
    )

    # Right 3 Tier Cards
    tiers = [
        (
            2.12,
            ICON_BOX_DARK_BLUE,
            "slide_11_icon_ent.png",
            "منتجات تشغيلية مؤسسية",
            "Enterprise Operational Products",
            "ERPNext وحلول Frappe المتوافقة بحسب النطاق.",
            "ERPNext and compatible Frappe solutions tailored to scope.",
            4.85,
            3.35,
        ),
        (
            3.36,
            ICON_BOX_DARK_MAUVE,
            "slide_11_icon_sec.png",
            "منتجات قطاعية",
            "Sector-Specific Products",
            "نظام إدارة وتنظيم الفعاليات والجوائز، وحلول مراكز الاتصال وخدمة العملاء.",
            "Events & awards management system, and contact center & customer service solutions.",
            5.15,
            4.12,
        ),
        (
            4.60,
            ICON_BOX_DARK_BLUE,
            "slide_11_icon_cust.png",
            "حلول مخصصة",
            "Custom Solutions",
            "تطبيقات إجراءات وموافقات، تكاملات، لوحات ذكاء الأعمال، وأتمتة ذكية.",
            "Workflow & approval apps, integrations, BI dashboards, and smart automation.",
            5.65,
            5.05,
        ),
    ]
    for cy, box_color, icon_file, ar_t, en_t, ar_b, en_b, conn_x, conn_y in tiers:
        common.add_line(
            slide, Inches(conn_x), Inches(conn_y), Inches(7.24), Inches(cy + 0.54), BADGE_BLUE, Pt(1.25)
        )
        common.add_rect(
            slide,
            Inches(7.24),
            Inches(cy),
            Inches(5.68),
            Inches(1.08),
            fill_color=CARD_BG,
            line_color=CARD_BORDER,
            line_width=Pt(1),
            rounded=True,
            corner_radius=0.12,
        )
        common.add_rect(
            slide,
            Inches(11.74),
            Inches(cy + 0.06),
            Inches(1.12),
            Inches(0.96),
            fill_color=box_color,
            line_color=None,
            rounded=True,
            corner_radius=0.14,
        )
        common.add_image(
            slide,
            _asset(icon_file),
            Inches(12.03),
            Inches(cy + 0.29),
            Inches(0.54),
            Inches(0.50),
        )
        _add_bilingual_pair(
            slide,
            7.40,
            cy + 0.06,
            4.22,
            0.44,
            ar_t,
            en_t,
            ar_size=Pt(14),
            en_size=Pt(11),
            en_bold=True,
            en_color=NAVY,
        )
        _add_bilingual_pair(
            slide,
            7.40,
            cy + 0.50,
            4.22,
            0.52,
            ar_b,
            en_b,
            ar_size=Pt(10),
            en_size=Pt(8.5),
            ar_bold=False,
            ar_color=SLATE,
        )

    _add_bottom_banner(
        slide,
        "البيانات والحوكمة والذكاء عناصر عابرة لكل طبقة.",
        "Data, governance, and intelligence are cross-cutting across every layer.",
        left=3.34,
        width=6.65,
        top=6.42,
        height=0.68,
    )


# ---------------------------------------------------------------------------
# Slide 12: ERPNext as an Operational Solution
# ---------------------------------------------------------------------------
def build_slide_12(prs) -> None:
    slide = common.add_blank_slide(prs)
    _add_slide_chrome(slide, 12)
    _add_right_header(
        slide,
        "ERPNext كأحد الحلول التشغيلية",
        "ERPNext as an Operational Solution",
        "نقدمه عندما يلائم سياق المؤسسة، ضمن منظومة أوسع من الحلول والخدمات.",
        "We offer it when it fits the organization’s context, within a broader ecosystem of solutions and services.",
    )

    # Left Skyline & Center ERPNext Sphere
    common.add_image(
        slide,
        _asset("slide_12_skyline_left.png"),
        Inches(0.098),
        Inches(4.191),
        Inches(2.647),
        Inches(2.476),
    )
    common.add_image(
        slide,
        _asset("slide_12_erpnext_hero.png"),
        Inches(4.314),
        Inches(2.304),
        Inches(4.706),
        Inches(2.990),
    )

    # 4 Module Cards around ERPNext
    modules = [
        (2.14, 2.18, 3.04, 0.92, ICON_BOX_MAUVE, "slide_12_icon_proj.png", "المشاريع\nوالأصول", "Projects & Assets"),
        (1.94, 3.52, 3.04, 0.92, ICON_BOX_BLUE, "slide_12_icon_purch.png", "المشتريات\nوالمخزون", "Purchasing & Inventory"),
        (8.16, 2.18, 3.04, 0.92, ICON_BOX_BLUE, "slide_12_icon_fin.png", "المالية\nوالمحاسبة", "Finance & Accounting"),
        (8.38, 3.52, 3.04, 0.92, ICON_BOX_MAUVE, "slide_12_icon_sales.png", "المبيعات\nو CRM", "Sales & CRM"),
    ]
    for mx, my, mw, mh, box_color, icon_file, ar_t, en_t in modules:
        common.add_rect(
            slide,
            Inches(mx),
            Inches(my),
            Inches(mw),
            Inches(mh),
            fill_color=CARD_BG,
            line_color=CARD_BORDER,
            line_width=Pt(1),
            rounded=True,
            corner_radius=0.16,
        )
        common.add_rect(
            slide,
            Inches(mx + mw - 0.96),
            Inches(my + 0.05),
            Inches(0.90),
            Inches(mh - 0.10),
            fill_color=box_color,
            line_color=None,
            rounded=True,
            corner_radius=0.16,
        )
        common.add_image(
            slide,
            _asset(icon_file),
            Inches(mx + mw - 0.74),
            Inches(my + 0.24),
            Inches(0.46),
            Inches(0.44),
        )
        _add_bilingual_pair(
            slide,
            mx + 0.12,
            my + 0.06,
            mw - 1.16,
            mh - 0.12,
            ar_t,
            en_t,
            ar_size=Pt(13.5),
            en_size=Pt(10),
        )

    # Bottom-Center HR & Payroll Pill
    common.add_rect(
        slide,
        Inches(2.85),
        Inches(5.16),
        Inches(7.72),
        Inches(0.76),
        fill_color=CARD_BG,
        line_color=CARD_BORDER,
        line_width=Pt(1),
        rounded=True,
        corner_radius=0.22,
    )
    common.add_rect(
        slide,
        Inches(2.90),
        Inches(5.21),
        Inches(1.00),
        Inches(0.66),
        fill_color=ICON_BOX_BLUE,
        line_color=None,
        rounded=True,
        corner_radius=0.20,
    )
    common.add_image(
        slide,
        _asset("slide_12_icon_hr.png"),
        Inches(3.15),
        Inches(5.33),
        Inches(0.50),
        Inches(0.42),
    )
    _add_bilingual_pair(
        slide,
        4.04,
        5.22,
        6.34,
        0.64,
        "الموارد البشرية والرواتب عبر Frappe HR أو التطبيقات المتوافقة حسب الإصدار.",
        "HR & Payroll via Frappe HR or compatible applications depending on the version.",
        ar_size=Pt(12.5),
        en_size=Pt(10),
        ar_bold=False,
        ar_color=NAVY,
        align=PP_ALIGN.CENTER,
    )

    _add_bottom_banner(
        slide,
        "منهجنا: اعتماد الوظائف القياسية أولاً، ثم التهيئة، فالتخصيص عند الحاجة.",
        "Our Approach: Adopt standard functions first, then configure, and customize only when needed.",
        left=2.80,
        width=7.73,
        top=6.42,
        height=0.68,
        ar_bold_prefix="منهجنا:",
        en_bold_prefix="Our Approach:",
        ar_prefix_color=BURGUNDY,
    )


def build_slides(prs) -> None:
    """Append Slides 7-12 in exact order to prs."""
    build_slide_07(prs)
    build_slide_08(prs)
    build_slide_09(prs)
    build_slide_10(prs)
    build_slide_11(prs)
    build_slide_12(prs)


if __name__ == "__main__":
    prs = common.create_presentation()
    build_slides(prs)
    out_pptx = os.path.join(os.path.dirname(__file__), "test_7_12.pptx")
    prs.save(out_pptx)
    print(f"Saved {len(prs.slides)} slides to {out_pptx}")
