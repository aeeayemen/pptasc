"""Slide builders for Slides 19-24 of the ACS Business Solutions bilingual deck."""

from __future__ import annotations

import os
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

from work.common import (
    SLIDE_HEIGHT,
    SLIDE_WIDTH,
    add_blank_slide,
    add_body,
    add_heading,
    add_image,
    add_line,
    add_oval,
    add_rect,
    add_shape_with_text,
    add_textbox,
    create_presentation,
    rgb,
    set_slide_background,
)

ASSETS_DIR = os.path.join("work", "assets")

# Sampled brand palette
C_BG_LIGHT = rgb("#EAEFF9")
C_NAVY = rgb("#07274C")
C_BURGUNDY = rgb("#8E2140")
C_BURGUNDY_DEEP = rgb("#6C112D")
C_ROSE_TAB = rgb("#A4768A")
C_ROSE_LIGHT = rgb("#E5D5DD")
C_SLATE_TAB = rgb("#87A3C8")
C_SLATE_LIGHT = rgb("#DCE5F2")
C_CARD_FILL = rgb("#F5F7FD")
C_CARD_BORDER = rgb("#D4DCF0")
C_TEXT_DARK = rgb("#1E293B")
C_TEXT_GRAY = rgb("#58595E")
C_DIVIDER_GRAY = rgb("#A8B2C4")
C_WHITE = rgb("#FFFFFF")
C_RIBBON_BLUE = rgb("#DCE5F6")
C_RIBBON_ROSE = rgb("#DFCBD8")


def _asset(name: str) -> str:
    return os.path.join(ASSETS_DIR, name)


def _add_slide_chrome(
    slide,
    slide_num: int,
    hero_asset: str,
    hero_box: tuple[float, float, float, float],
    title_ar: str,
    title_en: str,
    subtitle_ar: str = "",
    subtitle_en: str = "",
    title_ar_size: int = 28,
    title_en_size: int = 16,
    bg_color=C_BG_LIGHT,
) -> None:
    """Apply shared background, diagonal ribbons, hero image, ACS logo, header, and slide badge."""
    set_slide_background(slide, bg_color)

    # Subtle diagonal decorative ribbons (top-left and bottom-right)
    for rx, ry, rw, rh, col, adj in [
        (0.8, -0.2, 1.5, 2.2, C_RIBBON_BLUE, 0.45),
        (2.2, -0.2, 0.7, 1.8, C_RIBBON_ROSE, 0.45),
        (11.3, 5.7, 1.4, 2.0, C_RIBBON_BLUE, 0.45),
        (12.2, 5.9, 0.9, 1.8, C_RIBBON_ROSE, 0.45),
    ]:
        rb = slide.shapes.add_shape(
            MSO_SHAPE.PARALLELOGRAM, Inches(rx), Inches(ry), Inches(rw), Inches(rh)
        )
        rb.fill.solid()
        rb.fill.fore_color.rgb = col
        rb.line.fill.background()
        rb.adjustments[0] = adj
        rb.shadow.inherit = False

    # Hero photo/illustration behind text & cards
    hx, hy, hw, hh = hero_box
    add_image(slide, _asset(hero_asset), Inches(hx), Inches(hy), Inches(hw), Inches(hh))

    # Top-left ACS Business Solutions logo
    add_image(
        slide,
        _asset("slide_19_logo.png"),
        Inches(0.368),
        Inches(0.196),
        Inches(1.142),
        Inches(1.118),
    )

    # Top-right bilingual header
    add_heading(
        slide,
        Inches(3.2),
        Inches(0.28),
        Inches(9.73),
        Inches(0.55),
        title_ar,
        font_size=Pt(title_ar_size),
        color=C_NAVY,
        align=PP_ALIGN.RIGHT,
        rtl=True,
    )
    add_heading(
        slide,
        Inches(3.2),
        Inches(0.84),
        Inches(9.73),
        Inches(0.36),
        title_en,
        font_size=Pt(title_en_size),
        color=C_NAVY,
        align=PP_ALIGN.RIGHT,
        rtl=False,
    )

    # Dual-color underline beneath header
    add_rect(slide, Inches(11.55), Inches(1.24), Inches(0.50), Inches(0.035), fill_color=C_DIVIDER_GRAY)
    add_rect(slide, Inches(12.05), Inches(1.24), Inches(0.88), Inches(0.035), fill_color=C_BURGUNDY)

    if subtitle_ar:
        add_body(
            slide,
            Inches(4.5),
            Inches(1.36),
            Inches(8.43),
            Inches(0.36),
            subtitle_ar,
            font_size=Pt(15),
            color=C_TEXT_DARK,
            align=PP_ALIGN.RIGHT,
            rtl=True,
        )
    if subtitle_en:
        add_body(
            slide,
            Inches(4.5),
            Inches(1.70),
            Inches(8.43),
            Inches(0.32),
            subtitle_en,
            font_size=Pt(12.5),
            color=C_TEXT_GRAY,
            align=PP_ALIGN.RIGHT,
            rtl=False,
        )

    # Bottom-left slide number badge
    shadow = slide.shapes.add_shape(
        MSO_SHAPE.PARALLELOGRAM, Inches(0.68), Inches(6.98), Inches(0.62), Inches(0.30)
    )
    shadow.fill.solid()
    shadow.fill.fore_color.rgb = C_ROSE_LIGHT
    shadow.line.fill.background()
    shadow.adjustments[0] = 0.28
    shadow.shadow.inherit = False

    badge = slide.shapes.add_shape(
        MSO_SHAPE.PARALLELOGRAM, Inches(0.28), Inches(6.98), Inches(0.75), Inches(0.30)
    )
    badge.fill.solid()
    badge.fill.fore_color.rgb = C_BURGUNDY
    badge.line.fill.background()
    badge.adjustments[0] = 0.28
    badge.shadow.inherit = False
    add_heading(
        slide,
        Inches(0.28),
        Inches(6.98),
        Inches(0.75),
        Inches(0.30),
        str(slide_num),
        font_size=Pt(12),
        color=C_WHITE,
        align=PP_ALIGN.CENTER,
        rtl=False,
        vertical_anchor=MSO_ANCHOR.MIDDLE,
    )


def _add_kpi_card(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    tab_color,
    icon_asset: str,
    icon_box: tuple[float, float, float, float],
    headline: str,
    headline_color=C_NAVY,
    headline_size: int = 24,
    headline_rtl: bool = True,
    sub_headline: str = "",
    sub_headline_size: int = 16,
    sub_headline_rtl: bool = False,
    label_ar: str = "",
    label_en: str = "",
    label_ar_size: int = 13,
    label_en_size: int = 10.5,
) -> None:
    """Build a native rounded KPI card with a colored right-hand icon tab and bilingual text."""
    # Main card
    card = add_rect(
        slide,
        Inches(left),
        Inches(top),
        Inches(width),
        Inches(height),
        fill_color=C_CARD_FILL,
        line_color=C_CARD_BORDER,
        line_width=Pt(1),
        rounded=True,
        corner_radius=0.10,
    )
    card.shadow.inherit = False
    # Right colored tab
    tab_w = min(0.95, width * 0.28)
    tab_x = left + width - tab_w
    tab = add_rect(
        slide,
        Inches(tab_x),
        Inches(top),
        Inches(tab_w),
        Inches(height),
        fill_color=tab_color,
        line_color=None,
        rounded=True,
        corner_radius=0.12,
    )
    tab.shadow.inherit = False
    # Crisp icon on tab
    ix, iy, iw, ih = icon_box
    add_image(slide, _asset(icon_asset), Inches(ix), Inches(iy), Inches(iw), Inches(ih))

    # Text area on left portion of card
    txt_x = left + 0.12
    txt_w = width - tab_w - 0.20
    cur_y = top + 0.12

    add_heading(
        slide,
        Inches(txt_x),
        Inches(cur_y),
        Inches(txt_w),
        Inches(0.38),
        headline,
        font_size=Pt(headline_size),
        color=headline_color,
        align=PP_ALIGN.CENTER,
        rtl=headline_rtl,
    )
    cur_y += 0.36

    if sub_headline:
        add_heading(
            slide,
            Inches(txt_x),
            Inches(cur_y),
            Inches(txt_w),
            Inches(0.28),
            sub_headline,
            font_size=Pt(sub_headline_size),
            color=headline_color,
            align=PP_ALIGN.CENTER,
            rtl=sub_headline_rtl,
        )
        cur_y += 0.27

    if label_ar:
        add_body(
            slide,
            Inches(txt_x),
            Inches(cur_y + 0.03),
            Inches(txt_w),
            Inches(0.44),
            label_ar,
            font_size=Pt(label_ar_size),
            color=C_TEXT_DARK,
            align=PP_ALIGN.CENTER,
            rtl=True,
            line_spacing=1.08,
        )
        cur_y += 0.32 if "\n" not in label_ar else 0.46

    if label_en:
        add_body(
            slide,
            Inches(txt_x),
            Inches(cur_y + 0.03),
            Inches(txt_w),
            Inches(0.40),
            label_en,
            font_size=Pt(label_en_size),
            color=C_TEXT_GRAY,
            align=PP_ALIGN.CENTER,
            rtl=False,
            line_spacing=1.08,
        )


def _add_footer_with_dividers(slide, top: float, text_ar: str, text_en: str) -> None:
    """Add centered bilingual summary text flanked by horizontal burgundy lines."""
    add_line(slide, Inches(0.95), Inches(top + 0.18), Inches(2.50), Inches(top + 0.18), C_BURGUNDY, Pt(1.2))
    add_line(slide, Inches(10.83), Inches(top + 0.18), Inches(12.38), Inches(top + 0.18), C_BURGUNDY, Pt(1.2))
    add_heading(
        slide,
        Inches(2.55),
        Inches(top),
        Inches(8.23),
        Inches(0.34),
        text_ar,
        font_size=Pt(15),
        color=C_NAVY,
        align=PP_ALIGN.CENTER,
        rtl=True,
    )
    add_body(
        slide,
        Inches(1.50),
        Inches(top + 0.34),
        Inches(10.33),
        Inches(0.32),
        text_en,
        font_size=Pt(12),
        color=C_TEXT_GRAY,
        align=PP_ALIGN.CENTER,
        rtl=False,
    )


def build_slide_19(prs) -> None:
    slide = add_blank_slide(prs)
    _add_slide_chrome(
        slide,
        slide_num=19,
        hero_asset="slide_19_hero.png",
        hero_box=(0.0, 0.6863, 13.3333, 3.0882),
        title_ar="قصة نجاح 01 — مراكز الاتصال / القطاع الطبي",
        title_en="SUCCESS STORY 01 — CONTACT CENTERS / HEALTHCARE SECTOR",
        subtitle_ar="من 6 إلى 27 مكالمة مكتملة يوميًا لكل موظفة.",
        subtitle_en="From 6 to 27 completed calls daily per female employee.",
    )

    # 4 KPI cards
    cards = [
        dict(
            left=0.38, top=3.68, width=2.92, height=1.52,
            tab_color=C_ROSE_TAB, icon_asset="slide_19_icon_1.png",
            icon_box=(2.8186, 3.9951, 0.4902, 0.6716),
            headline="5 سنوات", headline_color=C_NAVY, headline_size=22, headline_rtl=True,
            sub_headline="5 Years", sub_headline_size=16, sub_headline_rtl=False,
            label_ar="تجديد التعاقد", label_en="Contract Renewal",
        ),
        dict(
            left=3.48, top=3.68, width=2.92, height=1.52,
            tab_color=C_SLATE_TAB, icon_asset="slide_19_icon_2.png",
            icon_box=(5.8333, 3.9951, 0.4902, 0.6225),
            headline="+19%", headline_color=C_NAVY, headline_size=28, headline_rtl=False,
            label_ar="مستهدف بيعي", label_en="Sales Target",
        ),
        dict(
            left=6.58, top=3.68, width=3.18, height=1.52,
            tab_color=C_ROSE_TAB, icon_asset="slide_19_icon_3.png",
            icon_box=(9.1421, 4.0784, 0.4902, 0.6275),
            headline="6 → 27", headline_color=C_BURGUNDY_DEEP, headline_size=26, headline_rtl=False,
            label_ar="مكالمات مكتملة\nيوميًا لكل موظفة", label_en="Completed calls daily\nper employee",
            label_ar_size=11.5, label_en_size=9.5,
        ),
        dict(
            left=9.94, top=3.68, width=2.98, height=1.52,
            tab_color=C_SLATE_TAB, icon_asset="slide_19_icon_4.png",
            icon_box=(12.1813, 3.9363, 0.5637, 0.8186),
            headline="20", headline_color=C_NAVY, headline_size=28, headline_rtl=False,
            label_ar="موظفة صيدلانية", label_en="Female Pharmacists",
        ),
    ]
    for c in cards:
        _add_kpi_card(slide, **c)

    # Middle badge: Expansion to the UAE + horizontal lines
    add_line(slide, Inches(2.0), Inches(5.60), Inches(4.5), Inches(5.60), C_BURGUNDY, Pt(1.2))
    add_line(slide, Inches(8.6), Inches(5.60), Inches(11.3), Inches(5.60), C_BURGUNDY, Pt(1.2))

    add_rect(
        slide, Inches(4.78), Inches(5.26), Inches(3.52), Inches(0.68),
        fill_color=C_CARD_FILL, line_color=C_CARD_BORDER, line_width=Pt(1), rounded=True, corner_radius=0.18,
    )
    add_rect(
        slide, Inches(7.42), Inches(5.26), Inches(0.88), Inches(0.68),
        fill_color=C_ROSE_TAB, rounded=True, corner_radius=0.18,
    )
    add_image(slide, _asset("slide_19_icon_pin.png"), Inches(7.7206), Inches(5.402), Inches(0.3578), Inches(0.4314))
    add_heading(
        slide, Inches(4.90), Inches(5.29), Inches(2.45), Inches(0.32),
        "التوسع إلى الإمارات", font_size=Pt(14), color=C_NAVY, align=PP_ALIGN.CENTER, rtl=True,
    )
    add_body(
        slide, Inches(4.90), Inches(5.60), Inches(2.45), Inches(0.28),
        "Expansion to the UAE", font_size=Pt(11), color=C_TEXT_GRAY, align=PP_ALIGN.CENTER, rtl=False,
    )

    # Bottom banner
    add_rect(
        slide, Inches(1.18), Inches(6.08), Inches(10.82), Inches(0.74),
        fill_color=C_CARD_FILL, line_color=C_CARD_BORDER, line_width=Pt(1), rounded=True, corner_radius=0.18,
    )
    add_rect(
        slide, Inches(10.95), Inches(6.08), Inches(1.05), Inches(0.74),
        fill_color=C_ROSE_TAB, rounded=True, corner_radius=0.18,
    )
    add_image(slide, _asset("slide_19_icon_target.png"), Inches(11.299), Inches(6.2353), Inches(0.4069), Inches(0.4804))
    add_heading(
        slide, Inches(1.38), Inches(6.13), Inches(9.45), Inches(0.34),
        "تم تحقيق كافة المستهدفات التشغيلية، مع تجديد التعاقد وتوقيع عقد جديد للتنفيذ في الإمارات.",
        font_size=Pt(14.5), color=C_NAVY, align=PP_ALIGN.RIGHT, rtl=True,
    )
    add_body(
        slide, Inches(1.38), Inches(6.47), Inches(9.45), Inches(0.28),
        "All operational targets were achieved, with contract renewal and a new contract signed for implementation in the UAE.",
        font_size=Pt(11.5), color=C_TEXT_GRAY, align=PP_ALIGN.RIGHT, rtl=False,
    )


def build_slide_20(prs) -> None:
    slide = add_blank_slide(prs)
    _add_slide_chrome(
        slide,
        slide_num=20,
        hero_asset="slide_20_hero.png",
        hero_box=(0.0, 0.6863, 13.3333, 2.598),
        title_ar="قصة نجاح 02 — مراكز الاتصال / القطاع شبه الحكومي الصناعي",
        title_en="SUCCESS STORY 02 — CONTACT CENTERS / INDUSTRIAL SEMI-GOVERNMENT SECTOR",
        subtitle_ar="80 ألف سجل عميل... وتسليم قبل الموعد بشهر.",
        subtitle_en="80,000 customer records... delivered one month ahead of schedule.",
        title_ar_size=24,
        title_en_size=14,
    )

    # 4 KPI cards
    cards = [
        dict(
            left=0.38, top=3.08, width=2.92, height=1.42,
            tab_color=C_SLATE_TAB, icon_asset="slide_20_icon_1.png",
            icon_box=(2.7696, 3.5196, 0.5196, 0.5931),
            headline="3 أشهر", headline_color=C_BURGUNDY_DEEP, headline_size=20, headline_rtl=True,
            sub_headline="3 Months", sub_headline_size=14, sub_headline_rtl=False,
            label_ar="المدة الفعلية", label_en="Actual Duration",
            label_ar_size=11, label_en_size=9.5,
        ),
        dict(
            left=3.48, top=3.08, width=2.92, height=1.42,
            tab_color=C_ROSE_TAB, icon_asset="slide_20_icon_2.png",
            icon_box=(5.8088, 3.5196, 0.5147, 0.549),
            headline="4 أشهر", headline_color=C_NAVY, headline_size=20, headline_rtl=True,
            sub_headline="4 Months", sub_headline_size=14, sub_headline_rtl=False,
            label_ar="المدة المخططة", label_en="Planned Duration",
            label_ar_size=11, label_en_size=9.5,
        ),
        dict(
            left=6.58, top=3.08, width=2.92, height=1.42,
            tab_color=C_SLATE_TAB, icon_asset="slide_20_icon_3.png",
            icon_box=(8.8235, 3.3824, 0.5637, 0.6078),
            headline="38", headline_color=C_NAVY, headline_size=26, headline_rtl=False,
            label_ar="موظف تشغيل", label_en="Operations Employees",
        ),
        dict(
            left=9.68, top=3.08, width=3.24, height=1.42,
            tab_color=C_ROSE_TAB, icon_asset="slide_20_icon_4.png",
            icon_box=(12.1078, 3.5, 0.5833, 0.6127),
            headline="80,000", headline_color=C_BURGUNDY_DEEP, headline_size=24, headline_rtl=False,
            label_ar="عميل مستهدف تحديث بياناتهم", label_en="Target customers for\ndata update",
            label_ar_size=11, label_en_size=9.5,
        ),
    ]
    for c in cards:
        _add_kpi_card(slide, **c)

    # Timeline panel
    add_rect(
        slide, Inches(0.38), Inches(4.64), Inches(12.54), Inches(1.74),
        fill_color=C_CARD_FILL, line_color=C_CARD_BORDER, line_width=Pt(1), rounded=True, corner_radius=0.08,
    )

    # Planned Duration row
    add_shape_with_text(
        slide, Inches(0.82), Inches(4.92), Inches(1.92), Inches(0.50),
        text="المدة المخططة\nPlanned Duration",
        fill_color=C_SLATE_LIGHT, rounded=True, corner_radius=0.25,
        font_size=Pt(10.5), bold=True, text_color=C_NAVY, align=PP_ALIGN.CENTER, rtl=True, line_spacing=1.05,
    )
    add_heading(
        slide, Inches(2.90), Inches(4.90), Inches(1.15), Inches(0.30),
        "4 أشهر", font_size=Pt(14), color=C_NAVY, align=PP_ALIGN.CENTER, rtl=True,
    )
    add_body(
        slide, Inches(2.90), Inches(5.18), Inches(1.15), Inches(0.24),
        "4 Months", font_size=Pt(10.5), color=C_TEXT_GRAY, align=PP_ALIGN.CENTER, rtl=False,
    )
    # Planned bar & 4 nodes
    add_rect(slide, Inches(4.30), Inches(5.12), Inches(7.15), Inches(0.08), fill_color=C_SLATE_TAB)
    planned_xs = [5.35, 7.35, 9.35, 11.35]
    for idx, nx in enumerate(planned_xs, 1):
        add_heading(
            slide, Inches(nx - 0.55), Inches(4.68), Inches(1.10), Inches(0.22),
            f"الشهر {idx}", font_size=Pt(10), color=C_NAVY, align=PP_ALIGN.CENTER, rtl=True,
        )
        add_body(
            slide, Inches(nx - 0.55), Inches(4.87), Inches(1.10), Inches(0.20),
            f"Month {idx}", font_size=Pt(9), color=C_TEXT_GRAY, align=PP_ALIGN.CENTER, rtl=False,
        )
        add_oval(slide, Inches(nx - 0.08), Inches(5.08), Inches(0.16), Inches(0.16), fill_color=C_WHITE, line_color=C_SLATE_TAB, line_width=Pt(2))

    # Actual Duration row
    add_shape_with_text(
        slide, Inches(0.82), Inches(5.68), Inches(1.92), Inches(0.50),
        text="المدة الفعلية\nActual Duration",
        fill_color=C_ROSE_LIGHT, rounded=True, corner_radius=0.25,
        font_size=Pt(10.5), bold=True, text_color=C_BURGUNDY_DEEP, align=PP_ALIGN.CENTER, rtl=True, line_spacing=1.05,
    )
    add_heading(
        slide, Inches(2.90), Inches(5.66), Inches(1.15), Inches(0.30),
        "3 أشهر", font_size=Pt(14), color=C_BURGUNDY_DEEP, align=PP_ALIGN.CENTER, rtl=True,
    )
    add_body(
        slide, Inches(2.90), Inches(5.94), Inches(1.15), Inches(0.24),
        "3 Months", font_size=Pt(10.5), color=C_TEXT_GRAY, align=PP_ALIGN.CENTER, rtl=False,
    )
    # Actual bar & 3 nodes
    add_rect(slide, Inches(4.30), Inches(5.88), Inches(4.70), Inches(0.08), fill_color=C_BURGUNDY)
    actual_xs = [5.18, 6.98, 8.95]
    for idx, nx in enumerate(actual_xs, 1):
        add_heading(
            slide, Inches(nx - 0.55), Inches(5.44), Inches(1.10), Inches(0.22),
            f"الشهر {idx}", font_size=Pt(10), color=C_NAVY, align=PP_ALIGN.CENTER, rtl=True,
        )
        add_body(
            slide, Inches(nx - 0.55), Inches(5.63), Inches(1.10), Inches(0.20),
            f"Month {idx}", font_size=Pt(9), color=C_TEXT_GRAY, align=PP_ALIGN.CENTER, rtl=False,
        )
        add_oval(slide, Inches(nx - 0.08), Inches(5.84), Inches(0.16), Inches(0.16), fill_color=C_WHITE, line_color=C_BURGUNDY, line_width=Pt(2))

    # Flag icon on Month 3 actual (nudged right so it does not overlap "Month 3")
    add_image(slide, _asset("slide_20_icon_flag.png"), Inches(9.10), Inches(5.48), Inches(0.5049), Inches(0.4216))

    # Dashed connector + Early delivery pill
    conn = add_line(slide, Inches(9.35), Inches(5.92), Inches(10.65), Inches(5.92), C_ROSE_TAB, Pt(1.5))
    add_shape_with_text(
        slide, Inches(10.70), Inches(5.64), Inches(1.65), Inches(0.56),
        text="تسليم مبكر بشهر\nDelivered 1\nMonth Early",
        fill_color=C_ROSE_LIGHT, line_color=C_ROSE_TAB, line_width=Pt(1), rounded=True, corner_radius=0.22,
        font_size=Pt(9.5), bold=True, text_color=C_BURGUNDY_DEEP, align=PP_ALIGN.CENTER, rtl=True, line_spacing=1.05,
    )

    # Bottom burgundy banner
    add_rect(
        slide, Inches(1.75), Inches(6.50), Inches(10.05), Inches(0.66),
        fill_color=C_BURGUNDY, rounded=True, corner_radius=0.18,
    )
    add_image(slide, _asset("slide_20_icon_check.png"), Inches(11.1274), Inches(6.5931), Inches(0.4902), Inches(0.4755))
    add_heading(
        slide, Inches(1.95), Inches(6.53), Inches(9.00), Inches(0.32),
        "تحققت كافة المستهدفات، وتم تسليم المشروع كاملًا خلال 3 أشهر بدلًا من 4 أشهر.",
        font_size=Pt(14), color=C_WHITE, align=PP_ALIGN.RIGHT, rtl=True,
    )
    add_body(
        slide, Inches(1.95), Inches(6.84), Inches(9.00), Inches(0.26),
        "All targets were achieved, and the entire project was delivered in 3 months instead of 4 months.",
        font_size=Pt(11), color=C_ROSE_LIGHT, align=PP_ALIGN.RIGHT, rtl=False,
    )


def build_slide_21(prs) -> None:
    slide = add_blank_slide(prs)
    _add_slide_chrome(
        slide,
        slide_num=21,
        hero_asset="slide_21_hero.png",
        hero_box=(0.0, 0.6863, 13.3333, 3.5049),
        title_ar="قصة نجاح 03 — البحوث والخدمات التسويقية / تأجير السيارات",
        title_en="SUCCESS STORY 03 — MARKETING RESEARCH & SERVICES / CAR RENTAL",
        subtitle_ar="من تقييم مستقل... إلى توسع الشراكة.",
        subtitle_en="From an independent evaluation... to expanding the partnership.",
        title_ar_size=25,
        title_en_size=14.5,
    )

    # 3 KPI cards
    cards = [
        dict(
            left=0.38, top=4.12, width=4.22, height=1.55,
            tab_color=C_ROSE_TAB, icon_asset="slide_21_icon_1.png",
            icon_box=(3.799, 4.5147, 0.5294, 0.7304),
            headline="المتسوق الخفي", headline_color=C_NAVY, headline_size=22, headline_rtl=True,
            sub_headline="Mystery Shopper", sub_headline_size=15, sub_headline_rtl=False,
            label_ar="أداة تقييم المشروع", label_en="Project Evaluation Tool",
        ),
        dict(
            left=4.78, top=4.12, width=3.92, height=1.55,
            tab_color=C_SLATE_TAB, icon_asset="slide_21_icon_2.png",
            icon_box=(7.7696, 4.5245, 0.4902, 0.7108),
            headline="6.5×", headline_color=C_NAVY, headline_size=28, headline_rtl=False,
            label_ar="مضاعفة مدة التعاقد الأصلية", label_en="Multiplier of Original Contract Duration",
        ),
        dict(
            left=8.88, top=4.12, width=4.04, height=1.55,
            tab_color=C_ROSE_TAB, icon_asset="slide_21_icon_3.png",
            icon_box=(12.0588, 4.5392, 0.5833, 0.7059),
            headline="26 ← 4 شهرًا", headline_color=C_NAVY, headline_size=21, headline_rtl=True,
            sub_headline="4 → 26 Months", sub_headline_size=15, sub_headline_rtl=False,
            label_ar="مدة التعاقد بعد التمديد", label_en="Contract Duration After Extension",
        ),
    ]
    for c in cards:
        _add_kpi_card(slide, **c)

    # Bottom banner with car-check icon on left
    add_rect(
        slide, Inches(0.86), Inches(5.94), Inches(11.62), Inches(0.76),
        fill_color=C_CARD_FILL, line_color=C_CARD_BORDER, line_width=Pt(1), rounded=True, corner_radius=0.18,
    )
    add_image(slide, _asset("slide_21_icon_car.png"), Inches(1.1814), Inches(6.0588), Inches(0.8431), Inches(0.5343))
    add_line(slide, Inches(2.26), Inches(6.08), Inches(2.26), Inches(6.56), C_DIVIDER_GRAY, Pt(1))
    add_heading(
        slide, Inches(2.45), Inches(5.99), Inches(9.75), Inches(0.34),
        "تحققت كافة المستهدفات، وتم تمديد التعاقد من 4 أشهر إلى 26 شهرًا بناءً على رغبة العميل في توسيع المشروع.",
        font_size=Pt(14), color=C_NAVY, align=PP_ALIGN.RIGHT, rtl=True,
    )
    add_body(
        slide, Inches(2.45), Inches(6.33), Inches(9.75), Inches(0.28),
        "All targets were achieved, and the contract was extended from 4 months to 26 months at the client's request to expand the project.",
        font_size=Pt(11), color=C_TEXT_GRAY, align=PP_ALIGN.RIGHT, rtl=False,
    )


def build_slide_22(prs) -> None:
    slide = add_blank_slide(prs)
    _add_slide_chrome(
        slide,
        slide_num=22,
        hero_asset="slide_22_hero.png",
        hero_box=(0.0, 0.6863, 13.3333, 4.0196),
        title_ar="قصة نجاح 04 — إدارة وتنظيم فعاليات جوائز التميز / قطاع التعليم",
        title_en="SUCCESS STORY 04 — EVENTS MANAGEMENT & ORGANIZATION FOR EXCELLENCE AWARDS / EDUCATION SECTOR",
        subtitle_ar="حوكمة الجائزة من المشاركة إلى اعتماد النتائج.",
        subtitle_en="Award governance from participation to results certification.",
        title_ar_size=23,
        title_en_size=12.5,
    )

    # 3 KPI cards
    cards = [
        dict(
            left=0.38, top=4.60, width=4.22, height=1.54,
            tab_color=C_ROSE_TAB, icon_asset="slide_22_icon_1.png",
            icon_box=(3.8235, 4.951, 0.5294, 0.7598),
            headline="مرونة أعلى", headline_color=C_NAVY, headline_size=22, headline_rtl=True,
            sub_headline="Greater Flexibility", sub_headline_size=15, sub_headline_rtl=False,
            label_ar="للمشاركين والمحكمين والجامعات", label_en="For participants, evaluators & universities",
        ),
        dict(
            left=4.78, top=4.60, width=3.92, height=1.54,
            tab_color=C_SLATE_TAB, icon_asset="slide_22_icon_2.png",
            icon_box=(7.7696, 5.1176, 0.5392, 0.5686),
            headline="أتمتة كاملة", headline_color=C_NAVY, headline_size=22, headline_rtl=True,
            sub_headline="Full Automation", sub_headline_size=15, sub_headline_rtl=False,
            label_ar="لإدارة الجائزة والفعالية", label_en="For award & event management",
        ),
        dict(
            left=8.88, top=4.60, width=4.04, height=1.54,
            tab_color=C_ROSE_TAB, icon_asset="slide_22_icon_3.png",
            icon_box=(12.135, 5.118, 0.62, 0.505),
            headline="100%", headline_color=C_NAVY, headline_size=28, headline_rtl=False,
            label_ar="اعتماد النتائج عبر النظام", label_en="Results certified via the system",
        ),
    ]
    for c in cards:
        _add_kpi_card(slide, **c)

    _add_footer_with_dividers(
        slide,
        top=6.36,
        text_ar="تحققت كافة المستهدفات، واعتمدت جميع النتائج عبر النظام التقني الداعم للفعالية.",
        text_en="All targets were achieved, and all results were certified through the supporting event technology system.",
    )


def build_slide_23(prs) -> None:
    slide = add_blank_slide(prs)
    _add_slide_chrome(
        slide,
        slide_num=23,
        hero_asset="slide_23_hero.png",
        hero_box=(0.0, 1.3235, 13.3333, 3.2353),
        title_ar="لماذا ACS؟",
        title_en="WHY ACS?",
        subtitle_ar="حلول عملية، وهوية قوية، وتنفيذ ينتهي بنتيجة لا بمجرد تسليم.",
        subtitle_en="Practical solutions, strong identity, and execution that delivers results, not just handovers.",
    )

    # 4 Pillar cards
    cards = [
        dict(
            left=0.38, top=4.56, width=3.02, height=1.74,
            tab_color=C_ROSE_TAB, icon_asset="slide_23_icon_1.png",
            icon_box=(2.7696, 5.049, 0.5392, 0.8088),
            headline="نقيس الأثر", headline_color=C_NAVY, headline_size=15.5, headline_rtl=True,
            sub_headline="Measure Impact", sub_headline_size=11.5, sub_headline_rtl=False,
            label_ar="نهتم بما يتحسن فعليًا في\nالتشغيل والجودة والنتائج.",
            label_en="We care about what actually improves in operations, quality & results.",
            label_ar_size=10.0, label_en_size=8.5,
        ),
        dict(
            left=3.56, top=4.56, width=3.02, height=1.74,
            tab_color=C_SLATE_TAB, icon_asset="slide_23_icon_2.png",
            icon_box=(5.9068, 5.049, 0.5637, 0.8088),
            headline="نوازن بين البساطة والعمق", headline_color=C_NAVY, headline_size=14.5, headline_rtl=True,
            sub_headline="Balance Simplicity & Depth", sub_headline_size=10.5, sub_headline_rtl=False,
            label_ar="واجهة واضحة ومنطق تشغيلي\nيحكم التنفيذ.",
            label_en="A clear interface and operational logic governing execution.",
            label_ar_size=10.0, label_en_size=8.5,
        ),
        dict(
            left=6.74, top=4.56, width=3.02, height=1.74,
            tab_color=C_ROSE_TAB, icon_asset="slide_23_icon_3.png",
            icon_box=(9.0441, 5.049, 0.5392, 0.8088),
            headline="نربط التقنية بالقرار", headline_color=C_NAVY, headline_size=14.5, headline_rtl=True,
            sub_headline="Connect Tech with Decisions", sub_headline_size=10.5, sub_headline_rtl=False,
            label_ar="الأنظمة والبيانات جزء من\nمنظومة اتخاذ القرار.",
            label_en="Systems and data are part of the decision-making ecosystem.",
            label_ar_size=10.0, label_en_size=8.5,
        ),
        dict(
            left=9.92, top=4.56, width=3.00, height=1.74,
            tab_color=C_SLATE_TAB, icon_asset="slide_23_icon_4.png",
            icon_box=(12.1813, 5.049, 0.5637, 0.8088),
            headline="نفهم العمل قبل الأداة", headline_color=C_NAVY, headline_size=14.5, headline_rtl=True,
            sub_headline="Understand Business Before Tool", sub_headline_size=9.5, sub_headline_rtl=False,
            label_ar="نبدأ من الهدف التشغيلي ثم\nنختار الحل المناسب.",
            label_en="We start with the operational goal, then choose the right solution.",
            label_ar_size=10.0, label_en_size=8.5,
        ),
    ]
    for c in cards:
        _add_kpi_card(slide, **c)

    _add_footer_with_dividers(
        slide,
        top=6.44,
        text_ar="القيمة الحقيقية تظهر عندما يعمل الحل داخل الواقع، لا فقط داخل العرض.",
        text_en="True value appears when the solution works in reality, not just inside the presentation.",
    )


def build_slide_24(prs) -> None:
    slide = add_blank_slide(prs)
    _add_slide_chrome(
        slide,
        slide_num=24,
        hero_asset="slide_24_hero.png",
        hero_box=(0.0, 2.3529, 6.4706, 4.2647),
        title_ar="لنبدأ من سؤال العمل...",
        title_en="Let’s start with the business question...",
        title_ar_size=30,
        title_en_size=21,
    )

    # Extra question heading + subtitle on right
    add_heading(
        slide, Inches(5.0), Inches(1.40), Inches(7.93), Inches(0.38),
        "ما النتيجة التي تريد تحقيقها؟", font_size=Pt(19), color=C_NAVY, align=PP_ALIGN.RIGHT, rtl=True,
    )
    add_heading(
        slide, Inches(5.0), Inches(1.78), Inches(7.93), Inches(0.34),
        "What is the result you want to achieve?", font_size=Pt(16.5), color=C_NAVY, align=PP_ALIGN.RIGHT, rtl=False,
    )
    add_body(
        slide, Inches(4.5), Inches(2.16), Inches(8.43), Inches(0.30),
        "نفهم الواقع، نحدد الأولويات، نصمم الحل، وننفذ ما يخدم أهداف العمل بوضوح.",
        font_size=Pt(13.5), color=C_TEXT_DARK, align=PP_ALIGN.RIGHT, rtl=True,
    )
    add_body(
        slide, Inches(4.5), Inches(2.44), Inches(8.43), Inches(0.28),
        "We understand reality, define priorities, design the solution, and execute what clearly serves business goals.",
        font_size=Pt(11), color=C_TEXT_GRAY, align=PP_ALIGN.RIGHT, rtl=False,
    )

    # Stack of 4 dialogue cards on the right
    # 1. Header card
    add_rect(
        slide, Inches(7.28), Inches(3.04), Inches(5.64), Inches(0.84),
        fill_color=C_CARD_FILL, line_color=C_CARD_BORDER, line_width=Pt(1), rounded=True, corner_radius=0.14,
    )
    add_rect(
        slide, Inches(11.72), Inches(3.04), Inches(1.20), Inches(0.84),
        fill_color=C_ROSE_TAB, rounded=True, corner_radius=0.14,
    )
    add_image(slide, _asset("slide_24_icon_1.png"), Inches(12.0882), Inches(3.22), Inches(0.4608), Inches(0.5049))
    add_heading(
        slide, Inches(7.45), Inches(3.12), Inches(4.12), Inches(0.36),
        "ثلاثة أسئلة لبدء الحوار", font_size=Pt(18), color=C_NAVY, align=PP_ALIGN.RIGHT, rtl=True,
    )
    add_heading(
        slide, Inches(7.45), Inches(3.48), Inches(4.12), Inches(0.30),
        "Three Questions to Start the Dialogue", font_size=Pt(13), color=C_NAVY, align=PP_ALIGN.RIGHT, rtl=False,
    )

    # 2-4. Question cards
    q_cards = [
        (7.00, 4.06, 5.72, "ما العملية التي تحتاج إلى تحسين؟", "What process needs improvement?", "slide_24_icon_2.png", (11.951, 4.2157, 0.4216, 0.4216)),
        (6.68, 4.78, 5.84, "ما النتيجة التي تريد قياسها؟", "What result do you want to measure?", "slide_24_icon_3.png", (11.8284, 4.9314, 0.402, 0.4363)),
        (6.38, 5.50, 5.96, "ما الأنظمة والبيانات التي يجب أن تتصل؟", "What systems and data must connect?", "slide_24_icon_4.png", (11.7549, 5.6765, 0.3922, 0.4167)),
    ]
    for qx, qy, qw, qar, qen, icon_name, ibox in q_cards:
        add_rect(
            slide, Inches(qx), Inches(qy), Inches(qw), Inches(0.64),
            fill_color=C_CARD_FILL, line_color=C_CARD_BORDER, line_width=Pt(1), rounded=True, corner_radius=0.16,
        )
        add_image(slide, _asset(icon_name), Inches(ibox[0]), Inches(ibox[1]), Inches(ibox[2]), Inches(ibox[3]))
        add_heading(
            slide, Inches(qx + 0.16), Inches(qy + 0.06), Inches(qw - 1.15), Inches(0.28),
            qar, font_size=Pt(14), color=C_NAVY, align=PP_ALIGN.RIGHT, rtl=True,
        )
        add_body(
            slide, Inches(qx + 0.16), Inches(qy + 0.34), Inches(qw - 1.15), Inches(0.24),
            qen, font_size=Pt(11.5), color=C_TEXT_GRAY, align=PP_ALIGN.RIGHT, rtl=False,
        )

    # Bottom footer
    add_line(slide, Inches(1.80), Inches(6.98), Inches(3.50), Inches(6.98), C_BURGUNDY, Pt(1.2))
    add_line(slide, Inches(9.75), Inches(6.98), Inches(11.45), Inches(6.98), C_BURGUNDY, Pt(1.2))
    add_body(
        slide, Inches(3.55), Inches(6.82), Inches(6.15), Inches(0.32),
        "Business Solutions • Digital Transformation • Intelligent Operations",
        font_size=Pt(12), color=C_TEXT_GRAY, align=PP_ALIGN.CENTER, rtl=False,
    )


def build_slides(prs) -> None:
    """Append Slides 19-24 to the given Presentation."""
    build_slide_19(prs)
    build_slide_20(prs)
    build_slide_21(prs)
    build_slide_22(prs)
    build_slide_23(prs)
    build_slide_24(prs)


if __name__ == "__main__":
    prs = create_presentation()
    build_slides(prs)
    out_path = os.path.join("work", "test_19_24.pptx")
    prs.save(out_path)
    print(f"Saved {out_path} with {len(prs.slides)} slides.")
