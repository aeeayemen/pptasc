"""Slide builder for Slides 13-18 (Events System, Sectors, Methodology, Deliverables, Success Stories)."""

from __future__ import annotations

import os
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

from work.common import (
    FONT_NAME,
    SLIDE_WIDTH_IN,
    add_blank_slide,
    add_body,
    add_heading,
    add_image,
    add_line,
    add_oval,
    add_rect,
    add_shape_with_text,
    add_textbox,
    configure_text_frame,
    create_presentation,
    format_run,
    rgb,
    set_rtl_paragraph,
    set_slide_background,
)

ASSETS_DIR = os.path.join("work", "assets")

# Palette sampled from slides 13-18
BG_COLOR = rgb("#EBF0FA")
NAVY = rgb("#0C1E3E")
BODY_DARK = rgb("#1B263B")
SUBTITLE_GRAY = rgb("#4A5160")
MAROON = rgb("#8D233A")
MAROON_BADGE = rgb("#A2576D")
SLATE_BADGE = rgb("#6484A6")
CARD_FILL = rgb("#F7F9FE")
CARD_BORDER = rgb("#D6E0F0")
DIVIDER_GRAY = rgb("#C6CEDE")
RIBBON_PINK = rgb("#E5CDD6")
RIBBON_BLUE = rgb("#D6E2F5")
WHITE = rgb("#FFFFFF")


def _asset(name: str) -> str:
    return os.path.join(ASSETS_DIR, name)


def _add_common_chrome(
    slide,
    page_num: int,
    ar_title: str,
    en_title: str,
    ar_sub: str | None = None,
    en_sub: str | None = None,
    title_size_ar=Pt(30),
    title_size_en=Pt(22),
) -> None:
    """Apply consistent background, ACS logo, header titles, and page number badge."""
    set_slide_background(slide, BG_COLOR)

    # Subtle bottom-right corner decorative blocks (matching original diagonal accent feel)
    add_rect(
        slide,
        Inches(12.15),
        Inches(6.95),
        Inches(1.18),
        Inches(0.55),
        fill_color=RIBBON_PINK,
    )
    add_rect(
        slide,
        Inches(11.35),
        Inches(7.05),
        Inches(0.85),
        Inches(0.45),
        fill_color=RIBBON_BLUE,
    )

    # Top-left ACS Business Solutions logo
    add_image(
        slide,
        _asset("slide_13_acs_logo.png"),
        Inches(0.44),
        Inches(0.24),
        width=Inches(0.94),
    )

    # Top-right Arabic + English title
    add_heading(
        slide,
        Inches(2.40),
        Inches(0.24),
        Inches(10.32),
        Inches(0.58),
        text=ar_title,
        font_size=title_size_ar,
        color=NAVY,
        align=PP_ALIGN.RIGHT,
        rtl=True,
        line_spacing=1.05,
    )
    add_heading(
        slide,
        Inches(2.40),
        Inches(0.76),
        Inches(10.32),
        Inches(0.44),
        text=en_title,
        font_size=title_size_en,
        color=NAVY,
        align=PP_ALIGN.RIGHT,
        rtl=False,
        line_spacing=1.05,
    )

    # Short maroon + gray accent rule under header title
    add_line(
        slide,
        Inches(12.22),
        Inches(1.24),
        Inches(12.72),
        Inches(1.24),
        color=MAROON,
        width=Pt(2.0),
    )
    add_line(
        slide,
        Inches(11.68),
        Inches(1.24),
        Inches(12.22),
        Inches(1.24),
        color=DIVIDER_GRAY,
        width=Pt(1.5),
    )

    # Optional subtitle directly under header rule
    if ar_sub:
        add_body(
            slide,
            Inches(3.20),
            Inches(1.33),
            Inches(9.52),
            Inches(0.34),
            text=ar_sub,
            font_size=Pt(14.5),
            color=BODY_DARK,
            align=PP_ALIGN.RIGHT,
            rtl=True,
            line_spacing=1.05,
            space_after=Pt(0),
        )
    if en_sub:
        add_body(
            slide,
            Inches(3.20),
            Inches(1.64),
            Inches(9.52),
            Inches(0.32),
            text=en_sub,
            font_size=Pt(12.5),
            color=SUBTITLE_GRAY,
            align=PP_ALIGN.RIGHT,
            rtl=False,
            line_spacing=1.05,
            space_after=Pt(0),
        )

    # Bottom-left page number badge
    add_rect(
        slide,
        Inches(0.95),
        Inches(6.91),
        Inches(0.46),
        Inches(0.33),
        fill_color=RIBBON_PINK,
    )
    add_shape_with_text(
        slide,
        Inches(0.34),
        Inches(6.91),
        Inches(0.72),
        Inches(0.33),
        text=str(page_num),
        fill_color=MAROON,
        rounded=False,
        font_size=Pt(13),
        bold=True,
        text_color=WHITE,
        align=PP_ALIGN.CENTER,
        rtl=False,
    )


def _add_bilingual_textbox(
    slide,
    left,
    top,
    width,
    height,
    ar_text: str,
    en_text: str,
    ar_size=Pt(13),
    en_size=Pt(11),
    ar_bold: bool = True,
    en_bold: bool = False,
    ar_color=NAVY,
    en_color=SUBTITLE_GRAY,
    align=PP_ALIGN.CENTER,
    vertical_anchor=MSO_ANCHOR.TOP,
    line_spacing=1.15,
    space_between=Pt(2),
):
    """Add a text box with an RTL Arabic paragraph followed by an LTR English paragraph."""
    tb = slide.shapes.add_textbox(left, top, width, height)
    tf = tb.text_frame
    configure_text_frame(tf, word_wrap=True, margins=0, vertical_anchor=vertical_anchor)

    p1 = tf.paragraphs[0]
    set_rtl_paragraph(
        p1,
        rtl=True,
        align=align,
        line_spacing=line_spacing,
        space_after=space_between,
    )
    r1 = p1.add_run()
    format_run(
        r1,
        ar_text,
        font_size=ar_size,
        bold=ar_bold,
        color=ar_color,
        font_name=FONT_NAME,
    )

    p2 = tf.add_paragraph()
    set_rtl_paragraph(
        p2,
        rtl=False,
        align=align,
        line_spacing=line_spacing,
        space_after=Pt(0),
    )
    r2 = p2.add_run()
    format_run(
        r2,
        en_text,
        font_size=en_size,
        bold=en_bold,
        color=en_color,
        font_name=FONT_NAME,
    )
    return tb


# ---------------------------------------------------------------------------
# Slide 13: نظام إدارة وتنظيم الفعاليات / Events Management & Organization System
# ---------------------------------------------------------------------------
def build_slide_13(prs) -> None:
    slide = add_blank_slide(prs)
    _add_common_chrome(
        slide,
        page_num=13,
        ar_title="نظام إدارة وتنظيم الفعاليات",
        en_title="Events Management & Organization System",
        ar_sub="من الفرصة التجارية إلى إغلاق الحدث.",
        en_sub="From business opportunity to event closing.",
        title_size_ar=Pt(29),
        title_size_en=Pt(21),
    )

    # Hero illustration
    add_image(
        slide,
        _asset("slide_13_hero.png"),
        Inches(0.0),
        Inches(1.87),
        width=Inches(SLIDE_WIDTH_IN),
    )

    # 6 Workflow cards (right to left)
    cards = [
        ("فرصة", "Opportunity", "slide_13_icon_opp.png"),
        ("تسعير وعرض", "Pricing & Proposal", "slide_13_icon_pricing.png"),
        ("اعتماد وتخطيط", "Approval & Planning", "slide_13_icon_approval.png"),
        ("تصميم وتصنيع وتوريد", "Design, Manufacturing\n& Supply", "slide_13_icon_design.png"),
        ("تنفيذ وحضور", "Execution &\nAttendance", "slide_13_icon_exec.png"),
        ("تقييم وإغلاق مالي", "Evaluation &\nFinancial Closing", "slide_13_icon_eval.png"),
    ]
    card_w = 1.88
    card_h = 1.72
    gap = 0.17
    start_x_right = 12.68 - card_w  # rightmost card left edge
    card_y = 3.97

    # Connecting horizontal line behind dots
    add_line(
        slide,
        Inches(1.40),
        Inches(5.53),
        Inches(11.95),
        Inches(5.53),
        color=WHITE,
        width=Pt(2.0),
    )

    for idx, (ar_lbl, en_lbl, icon_file) in enumerate(cards):
        cx = start_x_right - idx * (card_w + gap)
        add_rect(
            slide,
            Inches(cx),
            Inches(card_y),
            Inches(card_w),
            Inches(card_h),
            fill_color=CARD_FILL,
            line_color=CARD_BORDER,
            line_width=Pt(1.0),
            rounded=True,
            corner_radius=0.10,
        )
        add_image(
            slide,
            _asset(icon_file),
            Inches(cx + (card_w - 0.54) / 2),
            Inches(card_y + 0.14),
            height=Inches(0.46),
        )
        _add_bilingual_textbox(
            slide,
            Inches(cx + 0.08),
            Inches(card_y + 0.66),
            Inches(card_w - 0.16),
            Inches(0.84),
            ar_text=ar_lbl,
            en_text=en_lbl,
            ar_size=Pt(12.5),
            en_size=Pt(10.5),
            ar_bold=True,
            en_bold=False,
            ar_color=NAVY,
            en_color=BODY_DARK,
            align=PP_ALIGN.CENTER,
            line_spacing=1.10,
        )
        # Small glowing node dot at bottom center of each card
        add_oval(
            slide,
            Inches(cx + card_w / 2 - 0.06),
            Inches(5.47),
            Inches(0.12),
            Inches(0.12),
            fill_color=WHITE,
            line_color=RIBBON_PINK,
            line_width=Pt(1.5),
        )

    # Bottom summary banner
    add_rect(
        slide,
        Inches(1.42),
        Inches(5.93),
        Inches(10.48),
        Inches(0.95),
        fill_color=CARD_FILL,
        line_color=CARD_BORDER,
        line_width=Pt(1.0),
        rounded=True,
        corner_radius=0.12,
    )
    add_rect(
        slide,
        Inches(10.72),
        Inches(6.03),
        Inches(0.98),
        Inches(0.75),
        fill_color=MAROON_BADGE,
        rounded=True,
        corner_radius=0.12,
    )
    add_image(
        slide,
        _asset("slide_13_icon_bottom.png"),
        Inches(10.97),
        Inches(6.16),
        height=Inches(0.48),
    )
    _add_bilingual_textbox(
        slide,
        Inches(1.62),
        Inches(5.99),
        Inches(8.92),
        Inches(0.84),
        ar_text="نظام متكامل لإدارة مشاريع الفعاليات والمؤتمرات، يشمل مركز تكلفة مالي، وآليات تسعير بالوقت أو القطعة أو الفريق، وإدارة متقدمة للمشاريع وصلاحيات وموافقات تضمن جودة المخرجات وفق طلب العميل.",
        en_text="An integrated system for managing event & conference projects, including a financial cost center, pricing mechanisms by time, item, or team, and advanced project management, permissions, and approvals ensuring deliverable quality according to client requirements.",
        ar_size=Pt(10.5),
        en_size=Pt(9.5),
        ar_bold=False,
        en_bold=False,
        ar_color=BODY_DARK,
        en_color=SUBTITLE_GRAY,
        align=PP_ALIGN.RIGHT,
        vertical_anchor=MSO_ANCHOR.MIDDLE,
        line_spacing=1.12,
        space_between=Pt(2),
    )


# ---------------------------------------------------------------------------
# Slide 14: نظام الفعاليات — خريطة الوظائف / Events System — Functional Map
# ---------------------------------------------------------------------------
def build_slide_14(prs) -> None:
    slide = add_blank_slide(prs)
    _add_common_chrome(
        slide,
        page_num=14,
        ar_title="نظام الفعاليات — خريطة الوظائف",
        en_title="Events System — Functional Map",
        ar_sub="كل وظيفة في مكانها، وكل مخرج قابل للتتبع.",
        en_sub="Every function in place, and every deliverable traceable.",
        title_size_ar=Pt(29),
        title_size_en=Pt(21),
    )

    # Central hero illustration
    add_image(
        slide,
        _asset("slide_14_hero.png"),
        Inches(3.19),
        Inches(1.90),
        width=Inches(6.96),
    )

    # 4 Functional quadrant cards
    quads = [
        {
            "x": 8.75,
            "y": 2.12,
            "badge_side": "right",
            "badge_color": MAROON_BADGE,
            "icon": "slide_14_icon_comm.png",
            "ar_title": "التجاري",
            "en_title": "Commercial",
            "items": [
                ("إدارة العملاء", "Customer Management"),
                ("المبيعات", "Sales"),
                ("الذكاء الاصطناعي لمتابعة الفرص وخلقها", "AI for Opportunity Tracking & Generation"),
            ],
        },
        {
            "x": 8.75,
            "y": 4.38,
            "badge_side": "right",
            "badge_color": SLATE_BADGE,
            "icon": "slide_14_icon_exec.png",
            "ar_title": "التنفيذي",
            "en_title": "Execution",
            "items": [
                ("إدارة المشاريع", "Project Management"),
                ("التصميم والتصنيع", "Design & Manufacturing"),
                ("المشتريات", "Procurement"),
            ],
        },
        {
            "x": 0.42,
            "y": 2.12,
            "badge_side": "right",
            "badge_color": SLATE_BADGE,
            "icon": "slide_14_icon_gov.png",
            "ar_title": "الحوكمة والقياس",
            "en_title": "Governance & Measurement",
            "items": [
                ("التقارير المتطورة", "Advanced Reporting"),
                ("إدارة الجودة والمراقبة", "Quality Management & Monitoring"),
                ("التقييم ورضا العملاء", "Evaluation & Customer Satisfaction"),
            ],
        },
        {
            "x": 0.42,
            "y": 4.38,
            "badge_side": "right",
            "badge_color": SLATE_BADGE,
            "icon": "slide_14_icon_fin.png",
            "ar_title": "المالية والميدان",
            "en_title": "Finance & Field",
            "items": [
                ("المالية ومراكز التكلفة", "Finance & Cost Centers"),
                ("التكامل مع الأنظمة", "System Integration"),
                ("إدارة الحضور وطباعة البطاقات والتتبع", "Attendance Management, Badge Printing & Tracking"),
            ],
        },
    ]

    card_w = 4.16
    card_h = 1.98
    for q in quads:
        x, y = q["x"], q["y"]
        add_rect(
            slide,
            Inches(x),
            Inches(y),
            Inches(card_w),
            Inches(card_h),
            fill_color=CARD_FILL,
            line_color=CARD_BORDER,
            line_width=Pt(1.0),
            rounded=True,
            corner_radius=0.10,
        )
        # Icon badge in top-right of card
        bx = x + card_w - 0.88
        by = y + 0.08
        add_rect(
            slide,
            Inches(bx),
            Inches(by),
            Inches(0.80),
            Inches(0.56),
            fill_color=q["badge_color"],
            rounded=True,
            corner_radius=0.16,
        )
        add_image(
            slide,
            _asset(q["icon"]),
            Inches(bx + 0.18),
            Inches(by + 0.09),
            height=Inches(0.38),
        )
        # Card heading
        _add_bilingual_textbox(
            slide,
            Inches(x + 0.16),
            Inches(y + 0.10),
            Inches(card_w - 1.14),
            Inches(0.56),
            ar_text=q["ar_title"],
            en_text=q["en_title"],
            ar_size=Pt(15),
            en_size=Pt(11.5),
            ar_bold=True,
            en_bold=True,
            ar_color=NAVY,
            en_color=NAVY,
            align=PP_ALIGN.RIGHT,
            line_spacing=1.05,
        )
        # Bullets (each item has Arabic bold + English regular)
        tb = slide.shapes.add_textbox(
            Inches(x + 0.14), Inches(y + 0.72), Inches(card_w - 0.28), Inches(1.18)
        )
        tf = tb.text_frame
        configure_text_frame(tf, word_wrap=True, margins=0, vertical_anchor=MSO_ANCHOR.TOP)
        for idx, (ar_it, en_it) in enumerate(q["items"]):
            p_ar = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
            set_rtl_paragraph(p_ar, rtl=True, align=PP_ALIGN.RIGHT, line_spacing=1.02, space_after=Pt(0))
            r_dot = p_ar.add_run()
            format_run(r_dot, "• ", font_size=Pt(11), bold=True, color=MAROON)
            r_ar = p_ar.add_run()
            format_run(r_ar, ar_it, font_size=Pt(11), bold=True, color=NAVY)

            p_en = tf.add_paragraph()
            set_rtl_paragraph(p_en, rtl=False, align=PP_ALIGN.RIGHT, line_spacing=1.02, space_after=Pt(2))
            r_en = p_en.add_run()
            format_run(r_en, en_it, font_size=Pt(9.5), bold=False, color=SUBTITLE_GRAY)

    # Bottom banner + flanking maroon lines
    add_line(slide, Inches(1.55), Inches(6.90), Inches(2.65), Inches(6.90), color=MAROON, width=Pt(1.5))
    add_line(slide, Inches(10.68), Inches(6.90), Inches(11.78), Inches(6.90), color=MAROON, width=Pt(1.5))
    add_rect(
        slide,
        Inches(2.85),
        Inches(6.58),
        Inches(7.63),
        Inches(0.64),
        fill_color=CARD_FILL,
        line_color=CARD_BORDER,
        line_width=Pt(1.0),
        rounded=True,
        corner_radius=0.14,
    )
    _add_bilingual_textbox(
        slide,
        Inches(3.00),
        Inches(6.63),
        Inches(7.33),
        Inches(0.54),
        ar_text="المنظومة تربط التسعير، التنفيذ، الجودة، والحضور ضمن تدفق موحد.",
        en_text="The system connects pricing, execution, quality, and attendance in a unified workflow.",
        ar_size=Pt(12.5),
        en_size=Pt(11),
        ar_bold=True,
        en_bold=False,
        ar_color=NAVY,
        en_color=BODY_DARK,
        align=PP_ALIGN.CENTER,
        vertical_anchor=MSO_ANCHOR.MIDDLE,
        line_spacing=1.08,
    )


# ---------------------------------------------------------------------------
# Slide 15: القطاعات التي نخدمها / SECTORS WE SERVE
# ---------------------------------------------------------------------------
def build_slide_15(prs) -> None:
    slide = add_blank_slide(prs)
    _add_common_chrome(
        slide,
        page_num=15,
        ar_title="القطاعات التي نخدمها",
        en_title="SECTORS WE SERVE",
        ar_sub="نفس المنهجية... وحلول تتكيف مع طبيعة كل قطاع.",
        en_sub="The same methodology... and solutions that adapt to each sector.",
        title_size_ar=Pt(30),
        title_size_en=Pt(22),
    )

    # Top hero collage
    add_image(
        slide,
        _asset("slide_15_hero.png"),
        Inches(0.0),
        Inches(1.89),
        width=Inches(SLIDE_WIDTH_IN),
    )

    # 6 Sector cards in 2 rows x 3 columns (right-to-left order)
    sectors = [
        # Row 1
        ("الصحي والطبي", "Healthcare & Medical", "التواصل، المتابعة، وتحسين الخدمة", "Communication, follow-up & service improvement", MAROON_BADGE, "slide_15_icon_health.png"),
        ("الصناعي وشبه الحكومي", "Industrial & Semi-Government", "البيانات التشغيلية ومشاريع التحديث", "Operational data & modernization projects", SLATE_BADGE, "slide_15_icon_ind.png"),
        ("تأجير السيارات والخدمات", "Car Rental & Services", "تجربة العميل والبحوث الميدانية", "Customer experience & field research", MAROON_BADGE, "slide_15_icon_car.png"),
        # Row 2
        ("التعليم والجوائز والفعاليات", "Education, Awards & Events", "الحوكمة، التقييم، واعتماد النتائج", "Governance, evaluation & results approval", SLATE_BADGE, "slide_15_icon_edu.png"),
        ("التجارة والتوزيع", "Trade & Distribution", "البيع، المخزون، والمالية", "Sales, inventory & finance", MAROON_BADGE, "slide_15_icon_trade.png"),
        ("الخدمات والمشاريع", "Services & Projects", "المهام، التكلفة، والربحية", "Tasks, cost & profitability", SLATE_BADGE, "slide_15_icon_proj.png"),
    ]

    card_w = 3.96
    card_h = 1.28
    col_gap = 0.28
    row_gap = 0.16
    start_x_right = 12.88 - card_w
    start_y = 3.98

    for idx, (ar_t, en_t, ar_d, en_d, badge_col, icon_f) in enumerate(sectors):
        row = idx // 3
        col = idx % 3
        cx = start_x_right - col * (card_w + col_gap)
        cy = start_y + row * (card_h + row_gap)

        add_rect(
            slide,
            Inches(cx),
            Inches(cy),
            Inches(card_w),
            Inches(card_h),
            fill_color=CARD_FILL,
            line_color=CARD_BORDER,
            line_width=Pt(1.0),
            rounded=True,
            corner_radius=0.14,
        )
        # Colored right-side icon panel (full gradient badge with white icon)
        panel_w = 1.05
        add_image(
            slide,
            _asset(icon_f),
            Inches(cx + card_w - panel_w),
            Inches(cy + 0.04),
            height=Inches(card_h - 0.08),
        )

        # Text on left of icon panel
        tb = slide.shapes.add_textbox(
            Inches(cx + 0.14), Inches(cy + 0.10), Inches(card_w - panel_w - 0.28), Inches(card_h - 0.18)
        )
        tf = tb.text_frame
        configure_text_frame(tf, word_wrap=True, margins=0, vertical_anchor=MSO_ANCHOR.MIDDLE)

        for p_idx, (txt, fsize, is_bold, col_rgb, is_rtl) in enumerate([
            (ar_t, Pt(13.5), True, NAVY, True),
            (en_t, Pt(11), True, NAVY, False),
            (ar_d, Pt(10.5), False, BODY_DARK, True),
            (en_d, Pt(9.5), False, SUBTITLE_GRAY, False),
        ]):
            p = tf.paragraphs[0] if p_idx == 0 else tf.add_paragraph()
            set_rtl_paragraph(p, rtl=is_rtl, align=PP_ALIGN.RIGHT, line_spacing=1.05, space_after=Pt(0))
            r = p.add_run()
            format_run(r, txt, font_size=fsize, bold=is_bold, color=col_rgb)


# ---------------------------------------------------------------------------
# Slide 16: منهجية التنفيذ والتعاون / EXECUTION & COLLABORATION METHODOLOGY
# ---------------------------------------------------------------------------
def build_slide_16(prs) -> None:
    slide = add_blank_slide(prs)
    _add_common_chrome(
        slide,
        page_num=16,
        ar_title="منهجية التنفيذ والتعاون",
        en_title="EXECUTION & COLLABORATION METHODOLOGY",
        title_size_ar=Pt(30),
        title_size_en=Pt(21),
    )

    # Hero illustration
    add_image(
        slide,
        _asset("slide_16_hero.png"),
        Inches(0.0),
        Inches(1.42),
        width=Inches(SLIDE_WIDTH_IN),
    )

    # Subtitle on right above Stage 1
    _add_bilingual_textbox(
        slide,
        Inches(9.65),
        Inches(3.04),
        Inches(3.22),
        Inches(0.86),
        ar_text="خمس مراحل... وفي كل مرحلة قرار واضح ومخرج قابل للمراجعة.",
        en_text="Five stages... and at every stage, a clear decision and a reviewable deliverable.",
        ar_size=Pt(11.5),
        en_size=Pt(9.5),
        ar_bold=True,
        en_bold=False,
        ar_color=NAVY,
        en_color=SUBTITLE_GRAY,
        align=PP_ALIGN.RIGHT,
        line_spacing=1.10,
    )

    # 5 Stage cards (right to left)
    stages = [
        ("اكتشف", "Discover", "فهم الواقع والتحديات\nوالأهداف", "Understand reality,\nchallenges & goals", SLATE_BADGE, "slide_16_icon_discover.png"),
        ("صمّم", "Design", "تصميم الحل\nوالبيانات والأدوار", "Design solution,\ndata & roles", MAROON_BADGE, "slide_16_icon_design.png"),
        ("ابنِ وادمج", "Build & Integrate", "تهيئة وتطوير\nوتكامل وبيانات", "Configuration, development,\nintegration & data", SLATE_BADGE, "slide_16_icon_build.png"),
        ("تحقق وأطلق", "Verify & Launch", "اختبار، تدريب،\nوجاهزية تشغيل", "Testing, training &\noperational readiness", MAROON_BADGE, "slide_16_icon_verify.png"),
        ("شغّل وحسّن", "Operate & Improve", "دعم، قياس،\nوتحسين مستمر", "Support, measurement &\ncontinuous improvement", SLATE_BADGE, "slide_16_icon_operate.png"),
    ]

    card_w = 2.30
    card_h = 1.90
    gap = 0.24
    start_x_right = 12.88 - card_w
    card_y = 3.98

    for idx, (ar_t, en_t, ar_d, en_d, badge_col, icon_f) in enumerate(stages):
        cx = start_x_right - idx * (card_w + gap)
        add_rect(
            slide,
            Inches(cx),
            Inches(card_y),
            Inches(card_w),
            Inches(card_h),
            fill_color=CARD_FILL,
            line_color=CARD_BORDER,
            line_width=Pt(1.0),
            rounded=True,
            corner_radius=0.10,
        )
        # Top-right icon badge (full gradient badge with white icon)
        add_image(
            slide,
            _asset(icon_f),
            Inches(cx + card_w - 0.90),
            Inches(card_y + 0.04),
            height=Inches(0.62),
        )
        # Card title on left of icon badge
        _add_bilingual_textbox(
            slide,
            Inches(cx + 0.08),
            Inches(card_y + 0.10),
            Inches(card_w - 1.02),
            Inches(0.56),
            ar_text=ar_t,
            en_text=en_t,
            ar_size=Pt(13.5),
            en_size=Pt(10),
            ar_bold=True,
            en_bold=True,
            ar_color=NAVY,
            en_color=NAVY,
            align=PP_ALIGN.CENTER,
            line_spacing=1.05,
        )
        # Card description
        _add_bilingual_textbox(
            slide,
            Inches(cx + 0.10),
            Inches(card_y + 0.74),
            Inches(card_w - 0.20),
            Inches(1.08),
            ar_text=ar_d,
            en_text=en_d,
            ar_size=Pt(11),
            en_size=Pt(9.5),
            ar_bold=True,
            en_bold=False,
            ar_color=BODY_DARK,
            en_color=SUBTITLE_GRAY,
            align=PP_ALIGN.CENTER,
            line_spacing=1.10,
        )

        # Chevron '<' between cards
        if idx < len(stages) - 1:
            add_textbox(
                slide,
                Inches(cx - gap),
                Inches(card_y + 0.20),
                Inches(gap),
                Inches(0.40),
                text="‹",
                font_size=Pt(22),
                bold=True,
                color=SLATE_BADGE,
                align=PP_ALIGN.CENTER,
                rtl=False,
            )

    # Bottom Outcome Banner
    add_rect(
        slide,
        Inches(2.60),
        Inches(6.05),
        Inches(8.13),
        Inches(0.86),
        fill_color=CARD_FILL,
        line_color=CARD_BORDER,
        line_width=Pt(1.0),
        rounded=True,
        corner_radius=0.14,
    )
    add_image(
        slide,
        _asset("slide_16_icon_outcome.png"),
        Inches(9.28),
        Inches(6.08),
        height=Inches(0.80),
    )

    tb_out = slide.shapes.add_textbox(
        Inches(2.80), Inches(6.10), Inches(6.40), Inches(0.76)
    )
    tf_out = tb_out.text_frame
    configure_text_frame(tf_out, word_wrap=True, margins=0, vertical_anchor=MSO_ANCHOR.MIDDLE)
    p_ar = tf_out.paragraphs[0]
    set_rtl_paragraph(p_ar, rtl=True, align=PP_ALIGN.RIGHT, line_spacing=1.12, space_after=Pt(2))
    r_k = p_ar.add_run()
    format_run(r_k, "النتيجة: ", font_size=Pt(14), bold=True, color=MAROON)
    r_v = p_ar.add_run()
    format_run(r_v, "انتقال منظم من الفهم إلى الأثر.", font_size=Pt(14), bold=True, color=NAVY)

    p_en = tf_out.add_paragraph()
    set_rtl_paragraph(p_en, rtl=False, align=PP_ALIGN.RIGHT, line_spacing=1.12, space_after=Pt(0))
    r_e = p_en.add_run()
    format_run(
        r_e,
        "Outcome: A structured transition from understanding to impact.",
        font_size=Pt(11.5),
        bold=False,
        color=BODY_DARK,
    )


# ---------------------------------------------------------------------------
# Slide 17: ماذا يستلم العميل؟ / WHAT DOES THE CLIENT RECEIVE?
# ---------------------------------------------------------------------------
def build_slide_17(prs) -> None:
    slide = add_blank_slide(prs)
    _add_common_chrome(
        slide,
        page_num=17,
        ar_title="ماذا يستلم العميل؟",
        en_title="WHAT DOES THE CLIENT RECEIVE?",
        ar_sub="مخرجات قابلة للمراجعة والاستخدام... لا وثائق تبقى على الرف.",
        en_sub="Reviewable and usable deliverables... not documents left on the shelf.",
        title_size_ar=Pt(30),
        title_size_en=Pt(21),
    )

    # Hero illustration
    add_image(
        slide,
        _asset("slide_17_hero.png"),
        Inches(0.0),
        Inches(1.85),
        width=Inches(SLIDE_WIDTH_IN),
    )

    # 4 Deliverable cards (right to left)
    deliverables = [
        ("الفهم", "Understanding", "تقرير تشخيص، خرائط\nعمليات، وأولويات", "Diagnostic report, process maps\n& priorities", SLATE_BADGE, "slide_17_icon_under.png"),
        ("التصميم", "Design", "متطلبات، معايير قبول،\nومخطط الحل", "Requirements, acceptance criteria\n& solution blueprint", MAROON_BADGE, "slide_17_icon_design.png"),
        ("التنفيذ", "Implementation", "نظام مهيأ أو مطور،\nبيانات متحققة، وتدريب", "Configured or developed system,\nverified data & training", SLATE_BADGE, "slide_17_icon_impl.png"),
        ("التشغيل", "Operations", "دليل تشغيل، مؤشرات،\nوخارطة تحسينات", "Operations manual, KPIs &\nimprovement roadmap", MAROON_BADGE, "slide_17_icon_ops.png"),
    ]

    card_w = 2.92
    card_h = 2.02
    gap = 0.24
    start_x_right = 12.88 - card_w
    card_y = 3.94

    for idx, (ar_t, en_t, ar_d, en_d, badge_col, icon_f) in enumerate(deliverables):
        cx = start_x_right - idx * (card_w + gap)
        add_rect(
            slide,
            Inches(cx),
            Inches(card_y),
            Inches(card_w),
            Inches(card_h),
            fill_color=CARD_FILL,
            line_color=CARD_BORDER,
            line_width=Pt(1.0),
            rounded=True,
            corner_radius=0.10,
        )
        add_image(
            slide,
            _asset(icon_f),
            Inches(cx + card_w - 0.96),
            Inches(card_y + 0.04),
            height=Inches(0.68),
        )
        _add_bilingual_textbox(
            slide,
            Inches(cx + 0.12),
            Inches(card_y + 0.12),
            Inches(card_w - 1.12),
            Inches(0.58),
            ar_text=ar_t,
            en_text=en_t,
            ar_size=Pt(15),
            en_size=Pt(11.5),
            ar_bold=True,
            en_bold=True,
            ar_color=NAVY,
            en_color=NAVY,
            align=PP_ALIGN.CENTER,
            line_spacing=1.05,
        )
        _add_bilingual_textbox(
            slide,
            Inches(cx + 0.14),
            Inches(card_y + 0.80),
            Inches(card_w - 0.28),
            Inches(1.12),
            ar_text=ar_d,
            en_text=en_d,
            ar_size=Pt(11.5),
            en_size=Pt(10),
            ar_bold=True,
            en_bold=False,
            ar_color=BODY_DARK,
            en_color=SUBTITLE_GRAY,
            align=PP_ALIGN.CENTER,
            line_spacing=1.12,
        )

    # Bottom note banner
    add_rect(
        slide,
        Inches(1.52),
        Inches(6.20),
        Inches(10.30),
        Inches(0.66),
        fill_color=CARD_FILL,
        line_color=CARD_BORDER,
        line_width=Pt(1.0),
        rounded=True,
        corner_radius=0.14,
    )
    add_image(
        slide,
        _asset("slide_17_icon_handshake.png"),
        Inches(10.42),
        Inches(6.34),
        height=Inches(0.38),
    )
    add_line(
        slide,
        Inches(10.22),
        Inches(6.32),
        Inches(10.22),
        Inches(6.74),
        color=MAROON,
        width=Pt(1.5),
    )
    _add_bilingual_textbox(
        slide,
        Inches(1.70),
        Inches(6.25),
        Inches(8.38),
        Inches(0.56),
        ar_text="يمكن البدء بتشخيص مركز، أو تصميم حل، أو تطوير منظومة قائمة، أو مشروع متكامل.",
        en_text="Engagement can start with a focused diagnosis, solution design, enhancing an existing system, or a full-scale project.",
        ar_size=Pt(12),
        en_size=Pt(10),
        ar_bold=True,
        en_bold=False,
        ar_color=NAVY,
        en_color=BODY_DARK,
        align=PP_ALIGN.RIGHT,
        vertical_anchor=MSO_ANCHOR.MIDDLE,
        line_spacing=1.08,
    )


# ---------------------------------------------------------------------------
# Slide 18: قصص النجاح / SUCCESS STORIES
# ---------------------------------------------------------------------------
def build_slide_18(prs) -> None:
    slide = add_blank_slide(prs)
    _add_common_chrome(
        slide,
        page_num=18,
        ar_title="قصص النجاح",
        en_title="SUCCESS STORIES",
        ar_sub="نماذج تعكس أثر التشغيل والتحول عندما يرتبط الحل بالهدف.",
        en_sub="Examples reflecting the impact of operations and transformation when solutions connect with the goal.",
        title_size_ar=Pt(30),
        title_size_en=Pt(22),
    )

    # Hero 4-panel collage
    add_image(
        slide,
        _asset("slide_18_hero.png"),
        Inches(0.0),
        Inches(2.02),
        width=Inches(SLIDE_WIDTH_IN),
    )

    # 4 Sector pill cards (right to left)
    pills = [
        ("الطبي", "Healthcare", "slide_18_icon_health.png"),
        ("الصناعي", "Industrial", "slide_18_icon_ind.png"),
        ("تأجير السيارات", "Car Rental", "slide_18_icon_car.png"),
        ("الفعاليات والجوائز", "Events & Awards", "slide_18_icon_events.png"),
    ]
    card_w = 2.94
    card_h = 1.14
    gap = 0.24
    start_x_right = 12.88 - card_w
    card_y = 4.86

    for idx, (ar_t, en_t, icon_f) in enumerate(pills):
        cx = start_x_right - idx * (card_w + gap)
        add_rect(
            slide,
            Inches(cx),
            Inches(card_y),
            Inches(card_w),
            Inches(card_h),
            fill_color=CARD_FILL,
            line_color=CARD_BORDER,
            line_width=Pt(1.0),
            rounded=True,
            corner_radius=0.14,
        )
        add_image(
            slide,
            _asset(icon_f),
            Inches(cx + card_w - 0.98),
            Inches(card_y + 0.24),
            height=Inches(0.64),
        )
        _add_bilingual_textbox(
            slide,
            Inches(cx + 0.14),
            Inches(card_y + 0.22),
            Inches(card_w - 1.20),
            Inches(0.70),
            ar_text=ar_t,
            en_text=en_t,
            ar_size=Pt(15),
            en_size=Pt(12),
            ar_bold=True,
            en_bold=True,
            ar_color=NAVY,
            en_color=NAVY,
            align=PP_ALIGN.RIGHT,
            vertical_anchor=MSO_ANCHOR.MIDDLE,
            line_spacing=1.08,
        )

    # Bottom quote flanked by horizontal maroon lines
    add_line(slide, Inches(1.55), Inches(6.50), Inches(3.80), Inches(6.50), color=MAROON, width=Pt(1.5))
    add_line(slide, Inches(9.53), Inches(6.50), Inches(11.78), Inches(6.50), color=MAROON, width=Pt(1.5))
    _add_bilingual_textbox(
        slide,
        Inches(3.85),
        Inches(6.24),
        Inches(5.63),
        Inches(0.74),
        ar_text="أرقام واضحة، وسياق مفهوم، وأثر قابل للقياس.",
        en_text="Clear numbers, understood context, and measurable impact.",
        ar_size=Pt(16),
        en_size=Pt(12),
        ar_bold=True,
        en_bold=False,
        ar_color=NAVY,
        en_color=BODY_DARK,
        align=PP_ALIGN.CENTER,
        vertical_anchor=MSO_ANCHOR.MIDDLE,
        line_spacing=1.12,
    )


def build_slides(prs) -> None:
    """Append Slides 13-18 to the given Presentation."""
    build_slide_13(prs)
    build_slide_14(prs)
    build_slide_15(prs)
    build_slide_16(prs)
    build_slide_17(prs)
    build_slide_18(prs)


if __name__ == "__main__":
    prs = create_presentation()
    build_slides(prs)
    out_path = os.path.join("work", "test_13_18.pptx")
    prs.save(out_path)
    print(f"Saved {out_path} with {len(prs.slides)} slides.")
