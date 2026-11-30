"""
Creates a 4-slide leadership presentation for the Superset Report
Data Validation approach.

Slide 4 — High Level Architecture:
  Three-column pipeline (INPUT → PYTHON SCRIPT(S) → OUTPUT) with
  cylinder connector icons, step labels, and a footer note.

Output: Superset_Report_Validation_Approach.pptx  (same folder as this script)

Dependencies:
    pip install python-pptx
"""

from pathlib import Path
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt, Emu

# ── Output path ───────────────────────────────────────────────────────────────
_OUT = Path(__file__).resolve().parent / "Superset_Report_Validation_Approach.pptx"

# ── Brand colours ─────────────────────────────────────────────────────────────
NAVY        = RGBColor(0x1F, 0x4E, 0x79)   # dark blue  – primary
TEAL        = RGBColor(0x00, 0x70, 0xC0)   # mid blue   – accent
TEAL_DARK   = RGBColor(0x00, 0x70, 0x80)   # darker teal – INPUT header
LIGHT_BLUE  = RGBColor(0xD9, 0xE1, 0xF2)   # pale blue  – panel bg
CYAN_LIGHT  = RGBColor(0xBD, 0xE8, 0xF1)   # very light cyan – SCRIPT body bg
CYAN_HDR    = RGBColor(0x00, 0x8B, 0xAD)   # cyan header – PYTHON SCRIPT(S)
INPUT_BG    = RGBColor(0xDA, 0xE3, 0xF3)   # INPUT body (light periwinkle)
INPUT_HDR   = RGBColor(0x26, 0x5F, 0xA6)   # INPUT header (medium blue)
OUTPUT_HDR  = RGBColor(0x37, 0x5A, 0x2A)   # dark green – OUTPUT header
OUTPUT_BG   = RGBColor(0xE2, 0xEF, 0xDA)   # light green – OUTPUT body
GREY_PANEL  = RGBColor(0xF2, 0xF2, 0xF2)   # outer wrapper bg
STEP_GREY   = RGBColor(0x59, 0x59, 0x59)   # step label text
FOOTER_BG   = RGBColor(0x1F, 0x4E, 0x79)   # footer = NAVY
NOTE_BG     = RGBColor(0xEB, 0xF3, 0xFF)   # note box light blue
NOTE_BORDER = RGBColor(0xA6, 0xC5, 0xE8)   # note box border
GREEN       = RGBColor(0x70, 0xAD, 0x47)   # green      – pass
AMBER       = RGBColor(0xFF, 0xC0, 0x00)   # amber      – skip
RED         = RGBColor(0xFF, 0x4C, 0x4C)   # red        – fail
WHITE       = RGBColor(0xFF, 0xFF, 0xFF)
DARK_GREY   = RGBColor(0x40, 0x40, 0x40)
MID_GREY    = RGBColor(0x80, 0x80, 0x80)
LIGHT_GREY  = RGBColor(0xF2, 0xF2, 0xF2)

SLIDE_W = Inches(13.33)
SLIDE_H = Inches(7.5)


# ── Low-level drawing helpers ─────────────────────────────────────────────────

def _rgb_hex(rgb: RGBColor) -> str:
    return f"{rgb.red:02X}{rgb.green:02X}{rgb.blue:02X}"


def add_rect(slide, left, top, width, height, fill: RGBColor = None,
             line_color: RGBColor = None, line_width_pt: float = 0) -> object:
    from pptx.util import Pt as _Pt
    shape = slide.shapes.add_shape(
        1,  # MSO_SHAPE_TYPE.RECTANGLE
        left, top, width, height
    )
    shape.line.fill.background()  # no line by default
    if fill:
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill
    else:
        shape.fill.background()
    if line_color:
        shape.line.color.rgb = line_color
        shape.line.width = _Pt(line_width_pt)
    return shape


def add_textbox(slide, left, top, width, height,
                text: str, font_size: int, bold: bool = False,
                color: RGBColor = DARK_GREY,
                align=PP_ALIGN.LEFT, wrap: bool = True) -> object:
    txb = slide.shapes.add_textbox(left, top, width, height)
    tf  = txb.text_frame
    tf.word_wrap = wrap
    p   = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.color.rgb = color
    run.font.name = "Calibri"
    return txb


def add_text_in_shape(shape, text: str, font_size: int,
                      bold: bool = False, color: RGBColor = WHITE,
                      align=PP_ALIGN.LEFT) -> None:
    tf = shape.text_frame
    tf.word_wrap = True
    p  = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size  = Pt(font_size)
    run.font.bold  = bold
    run.font.color.rgb = color
    run.font.name  = "Calibri"


def add_multi_para(shape, lines: list[tuple[str, int, bool, RGBColor]],
                   align=PP_ALIGN.LEFT, space_after_pt: int = 4) -> None:
    """
    lines: list of (text, font_size, bold, color)
    First paragraph reuses the existing one; subsequent ones are appended.
    """
    from pptx.util import Pt as _Pt
    from pptx.oxml.ns import qn
    from lxml import etree
    tf = shape.text_frame
    tf.word_wrap = True

    for i, (text, size, bold, color) in enumerate(lines):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        p.alignment = align
        # space after
        pPr = p._pPr
        if pPr is None:
            pPr = p._p.get_or_add_pPr()
        spcAft = etree.SubElement(pPr, qn("a:spcAft"))
        spcPts = etree.SubElement(spcAft, qn("a:spcPts"))
        spcPts.set("val", str(space_after_pt * 100))

        run = p.add_run()
        run.text = text
        run.font.size  = _Pt(size)
        run.font.bold  = bold
        run.font.color.rgb = color
        run.font.name  = "Calibri"


def set_shape_vertical_anchor_top(shape) -> None:
    from pptx.oxml.ns import qn
    txBody = shape.text_frame._txBody
    txBody.set("anchor", "t")


# ── Slide builder ─────────────────────────────────────────────────────────────

def build_slide1(prs: Presentation) -> None:
    """
    SLIDE 1 — Title slide
    Full-bleed navy background, centred title + subtitle + a thin teal accent bar.
    """
    slide = prs.slides.add_slide(prs.slide_layouts[6])   # blank

    # Background
    add_rect(slide, 0, 0, SLIDE_W, SLIDE_H, fill=NAVY)

    # Bottom teal accent stripe
    stripe_h = Inches(0.12)
    add_rect(slide, 0, SLIDE_H - stripe_h, SLIDE_W, stripe_h, fill=TEAL)

    # Top teal thin line
    add_rect(slide, 0, Inches(0.5), SLIDE_W, Inches(0.05), fill=TEAL)

    # Decorative left column
    add_rect(slide, 0, 0, Inches(0.55), SLIDE_H, fill=TEAL)

    # Main title
    title_box = slide.shapes.add_textbox(
        Inches(1.1), Inches(2.1), Inches(11), Inches(1.5)
    )
    tf = title_box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.LEFT
    run = p.add_run()
    run.text = "Superset Report Data Validation"
    run.font.size  = Pt(40)
    run.font.bold  = True
    run.font.color.rgb = WHITE
    run.font.name  = "Calibri"

    # Subtitle
    sub_box = slide.shapes.add_textbox(
        Inches(1.1), Inches(3.65), Inches(9), Inches(0.6)
    )
    tf2 = sub_box.text_frame
    p2  = tf2.paragraphs[0]
    p2.alignment = PP_ALIGN.LEFT
    r2  = p2.add_run()
    r2.text = "Automated Validation Framework  |  API & Source of Truth Comparison"
    r2.font.size  = Pt(17)
    r2.font.bold  = False
    r2.font.color.rgb = LIGHT_BLUE
    r2.font.name  = "Calibri"

    # Divider line between title and subtitle
    add_rect(slide, Inches(1.1), Inches(3.55), Inches(8), Inches(0.03), fill=TEAL)

    # Bottom label
    add_textbox(slide, Inches(1.1), Inches(6.8), Inches(10), Inches(0.5),
                "QA Automation  |  Data Validation",
                font_size=11, color=MID_GREY, align=PP_ALIGN.LEFT)


def build_slide2(prs: Presentation) -> None:
    """
    SLIDE 2 — Approach overview (3 horizontal swim-lane boxes + a flow arrow)
    """
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    # Light grey background
    add_rect(slide, 0, 0, SLIDE_W, SLIDE_H, fill=LIGHT_GREY)

    # Top navy header bar
    header_h = Inches(1.05)
    add_rect(slide, 0, 0, SLIDE_W, header_h, fill=NAVY)
    add_textbox(slide, Inches(0.4), Inches(0.22), Inches(12), Inches(0.6),
                "Validation Approach",
                font_size=28, bold=True, color=WHITE, align=PP_ALIGN.LEFT)

    # Left teal accent bar (continues from slide 1 look)
    add_rect(slide, 0, header_h, Inches(0.07), SLIDE_H - header_h, fill=TEAL)

    # ── 3 swim-lane cards ────────────────────────────────────────────────────
    card_top  = Inches(1.3)
    card_h    = Inches(5.5)
    card_w    = Inches(3.8)
    gap       = Inches(0.22)
    left1     = Inches(0.5)
    left2     = left1 + card_w + gap
    left3     = left2 + card_w + gap

    card_configs = [
        # (fill, title, icon_char, bullets)
        (
            NAVY, "Source of Truth\n(Snowflake)", "❶",
            [
                "Connect directly to the Snowflake view\nthat backs the report",
                "Apply the same tenant & date-range\nfilters used by the report",
                "Capture the full dataset as a\npandas DataFrame",
                "Used as the reference baseline\nfor all comparison checks",
            ]
        ),
        (
            TEAL, "Report Data\n(Superset API)", "❷",
            [
                "Authenticate via Superset REST API\n(Bearer token + CSRF)",
                "Auto-discover dashboard & chart IDs\n— no hard-coding needed",
                "POST to /api/v1/chart/data with the\nsame date-range filter",
                "Capture column names, order &\nall data rows returned",
            ]
        ),
        (
            RGBColor(0x70, 0x30, 0xA0), "Automated Checks\n& Reporting", "❸",
            [
                "Compare columns: names present\nand in correct display order",
                "Row-count match: API vs Snowflake\n(within 1% tolerance)",
                "Row-level spot-check: key field\nvalues match the source",
                "Calculated fields, numeric format,\nnull checks & sort order",
            ]
        ),
    ]

    arrow_mid_y = card_top + card_h / 2

    for idx, (left, (fill, title, icon, bullets)) in enumerate(
            zip([left1, left2, left3], card_configs)):

        # Card background
        card = add_rect(slide, left, card_top, card_w, card_h, fill=fill,
                        line_color=WHITE, line_width_pt=0.5)

        # Icon circle
        icon_sz = Inches(0.5)
        icon_circ = slide.shapes.add_shape(
            9,   # OVAL
            left + Inches(0.18), card_top + Inches(0.18),
            icon_sz, icon_sz
        )
        icon_circ.fill.solid()
        icon_circ.fill.fore_color.rgb = WHITE
        icon_circ.line.fill.background()
        add_multi_para(icon_circ, [(icon, 14, True, fill)], align=PP_ALIGN.CENTER)
        set_shape_vertical_anchor_top(icon_circ)

        # Card title
        title_box = slide.shapes.add_textbox(
            left + Inches(0.18), card_top + Inches(0.75),
            card_w - Inches(0.36), Inches(0.85)
        )
        tf = title_box.text_frame
        tf.word_wrap = True
        p  = tf.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT
        run = p.add_run()
        run.text = title
        run.font.size  = Pt(15)
        run.font.bold  = True
        run.font.color.rgb = WHITE
        run.font.name  = "Calibri"

        # Divider under title
        add_rect(slide,
                 left + Inches(0.18),
                 card_top + Inches(1.65),
                 card_w - Inches(0.36),
                 Inches(0.025),
                 fill=RGBColor(0xFF, 0xFF, 0xFF))

        # Bullet points
        bullet_box = slide.shapes.add_textbox(
            left + Inches(0.18), card_top + Inches(1.8),
            card_w - Inches(0.36), card_h - Inches(2.0)
        )
        tf2 = bullet_box.text_frame
        tf2.word_wrap = True
        for b_idx, bullet in enumerate(bullets):
            if b_idx == 0:
                par = tf2.paragraphs[0]
            else:
                par = tf2.add_paragraph()
            par.alignment = PP_ALIGN.LEFT
            par.space_after = Pt(6)
            run2 = par.add_run()
            run2.text = f"  •  {bullet}"
            run2.font.size  = Pt(11)
            run2.font.color.rgb = LIGHT_BLUE
            run2.font.name  = "Calibri"

        # Arrow between cards (not after last)
        if idx < 2:
            arr_left  = left + card_w
            arr_w     = gap
            arr_top   = arrow_mid_y - Inches(0.18)
            arr_h     = Inches(0.36)
            arr_shape = slide.shapes.add_shape(
                13,  # RIGHT_ARROW
                arr_left, arr_top, arr_w, arr_h
            )
            arr_shape.fill.solid()
            arr_shape.fill.fore_color.rgb = TEAL
            arr_shape.line.fill.background()


def build_slide3(prs: Presentation) -> None:
    """
    SLIDE 3 — Outcomes & Benefits (2-column layout)
    Left: what the framework validates (checklist)
    Right: business value / benefits
    """
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    # Background
    add_rect(slide, 0, 0, SLIDE_W, SLIDE_H, fill=LIGHT_GREY)

    # Top navy header bar
    header_h = Inches(1.05)
    add_rect(slide, 0, 0, SLIDE_W, header_h, fill=NAVY)
    add_textbox(slide, Inches(0.4), Inches(0.22), Inches(12), Inches(0.6),
                "Outcomes & Business Benefits",
                font_size=28, bold=True, color=WHITE, align=PP_ALIGN.LEFT)

    # Left teal accent bar
    add_rect(slide, 0, header_h, Inches(0.07), SLIDE_H - header_h, fill=TEAL)

    col_top = Inches(1.25)
    col_h   = Inches(5.8)

    # ── LEFT COLUMN — What is validated ──────────────────────────────────────
    left_x = Inches(0.45)
    col_w  = Inches(5.8)

    add_rect(slide, left_x, col_top, col_w, Inches(0.48), fill=NAVY)
    add_textbox(slide, left_x + Inches(0.15), col_top + Inches(0.08),
                col_w - Inches(0.3), Inches(0.35),
                "What the Framework Validates",
                font_size=14, bold=True, color=WHITE)

    checks = [
        ("Column Validation",
         "Verifies every expected column is present and\n"
         "appears in the correct display order"),
        ("Row Count Accuracy",
         "Confirms the report row count matches the\n"
         "Snowflake source within a defined tolerance"),
        ("Row-Level Data Integrity",
         "Spot-checks individual field values against\n"
         "the source of truth for data accuracy"),
        ("Calculated Field Correctness",
         "Validates derived fields are computed using\n"
         "the correct business logic"),
        ("Sort Order & Date Filter",
         "Ensures default sort order is applied and\n"
         "all records fall within the expected date range"),
        ("Null & Format Checks",
         "Flags missing required values and malformed\n"
         "numeric or currency fields"),
    ]

    check_bg_colors = [LIGHT_BLUE, WHITE, LIGHT_BLUE, WHITE, LIGHT_BLUE, WHITE]

    row_h  = Inches(0.77)
    for i, ((label, desc), bg) in enumerate(zip(checks, check_bg_colors)):
        ry = col_top + Inches(0.48) + i * row_h
        add_rect(slide, left_x, ry, col_w, row_h,
                 fill=bg,
                 line_color=RGBColor(0xCC, 0xCC, 0xCC), line_width_pt=0.3)

        # Green tick
        tick = slide.shapes.add_shape(
            9,  # OVAL
            left_x + Inches(0.1), ry + Inches(0.19),
            Inches(0.38), Inches(0.38)
        )
        tick.fill.solid()
        tick.fill.fore_color.rgb = GREEN
        tick.line.fill.background()
        add_multi_para(tick, [("✓", 11, True, WHITE)], align=PP_ALIGN.CENTER)
        set_shape_vertical_anchor_top(tick)

        # Label + description
        txt_box = slide.shapes.add_textbox(
            left_x + Inches(0.58), ry + Inches(0.07),
            col_w - Inches(0.7), row_h - Inches(0.1)
        )
        tf = txt_box.text_frame
        tf.word_wrap = True
        p1 = tf.paragraphs[0]
        p1.alignment = PP_ALIGN.LEFT
        r1 = p1.add_run()
        r1.text = label
        r1.font.size  = Pt(11)
        r1.font.bold  = True
        r1.font.color.rgb = NAVY
        r1.font.name  = "Calibri"

        p2 = tf.add_paragraph()
        p2.alignment = PP_ALIGN.LEFT
        r2 = p2.add_run()
        r2.text = desc
        r2.font.size  = Pt(9.5)
        r2.font.bold  = False
        r2.font.color.rgb = DARK_GREY
        r2.font.name  = "Calibri"

    # ── RIGHT COLUMN — Business Benefits ─────────────────────────────────────
    right_x = Inches(6.7)
    col_w2  = Inches(6.3)

    add_rect(slide, right_x, col_top, col_w2, Inches(0.48), fill=TEAL)
    add_textbox(slide, right_x + Inches(0.15), col_top + Inches(0.08),
                col_w2 - Inches(0.3), Inches(0.35),
                "Business Benefits",
                font_size=14, bold=True, color=WHITE)

    benefits = [
        ("FF", GREEN,  RGBColor(0x1E, 0x4C, 0x19),
         "Faster Release Confidence",
         "Automated checks run in minutes — no manual spreadsheet\n"
         "comparisons needed before every release."),
        ("RE", TEAL,   RGBColor(0x00, 0x3F, 0x6B),
         "Repeatable & Consistent",
         "Same checks executed identically every run — eliminates\n"
         "human error and reviewer variation."),
        ("SC", NAVY,   RGBColor(0x0D, 0x28, 0x40),
         "Scalable to Any Tabular Report",
         "The framework is report-agnostic — new reports are onboarded\n"
         "by updating column and query configuration only."),
        ("EV", RGBColor(0x70, 0x30, 0xA0), RGBColor(0x3A, 0x19, 0x54),
         "Evidence-Ready Output",
         "Every run produces a timestamped Excel workbook with\n"
         "full test results and raw data for audit trails."),
    ]

    b_h = Inches(1.2)
    b_y = col_top + Inches(0.48)
    for i, (abbr, badge_bg, text_bg, title, desc) in enumerate(benefits):
        card = add_rect(slide, right_x, b_y + i * b_h,
                        col_w2, b_h - Inches(0.06),
                        fill=text_bg,
                        line_color=WHITE, line_width_pt=0.3)

        # Badge
        badge = slide.shapes.add_shape(
            1,
            right_x + Inches(0.12), b_y + i * b_h + Inches(0.28),
            Inches(0.58), Inches(0.58)
        )
        badge.fill.solid()
        badge.fill.fore_color.rgb = badge_bg
        badge.line.fill.background()
        add_multi_para(badge, [(abbr, 11, True, WHITE)], align=PP_ALIGN.CENTER)
        set_shape_vertical_anchor_top(badge)

        # Title + description
        tb = slide.shapes.add_textbox(
            right_x + Inches(0.85), b_y + i * b_h + Inches(0.1),
            col_w2 - Inches(1.0), b_h - Inches(0.2)
        )
        tf = tb.text_frame
        tf.word_wrap = True
        pt = tf.paragraphs[0]
        pt.alignment = PP_ALIGN.LEFT
        rt = pt.add_run()
        rt.text = title
        rt.font.size  = Pt(12)
        rt.font.bold  = True
        rt.font.color.rgb = WHITE
        rt.font.name  = "Calibri"

        pd2 = tf.add_paragraph()
        pd2.alignment = PP_ALIGN.LEFT
        rd = pd2.add_run()
        rd.text = desc
        rd.font.size  = Pt(10)
        rd.font.bold  = False
        rd.font.color.rgb = LIGHT_BLUE
        rd.font.name  = "Calibri"

    # Bottom footer
    add_rect(slide, 0, SLIDE_H - Inches(0.35), SLIDE_W, Inches(0.35), fill=NAVY)
    add_textbox(slide,
                Inches(0.4), SLIDE_H - Inches(0.3),
                Inches(12), Inches(0.28),
                "QA Automation  |  Superset Report Data Validation Framework",
                font_size=9, color=MID_GREY, align=PP_ALIGN.LEFT)


# ── Slide 4 builder ───────────────────────────────────────────────────────────

def _add_cylinder(slide, left, top, width, height,
                  body_color: RGBColor, cap_color: RGBColor) -> None:
    """
    Draw a simplified database-cylinder icon using two overlapping shapes:
    a rectangle (body) with a small ellipse on top (cap).
    """
    cap_h = height * 0.28
    # Body rectangle
    body = slide.shapes.add_shape(1, left, top + cap_h // 2,
                                  width, height - cap_h // 2)
    body.fill.solid()
    body.fill.fore_color.rgb = body_color
    body.line.fill.background()

    # Top ellipse (cap)
    cap = slide.shapes.add_shape(9,   # OVAL
                                 left, top, width, cap_h)
    cap.fill.solid()
    cap.fill.fore_color.rgb = cap_color
    cap.line.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    cap.line.width = Pt(0.75)

    # Bottom ellipse (base, slightly darker)
    base = slide.shapes.add_shape(9, left, top + height - cap_h // 2,
                                  width, cap_h)
    base.fill.solid()
    base.fill.fore_color.rgb = body_color
    base.line.fill.background()


def _add_right_arrow_shape(slide, left, top, width, height,
                           fill: RGBColor) -> None:
    """Draw a solid right-pointing chevron arrow."""
    arrow = slide.shapes.add_shape(
        13,   # RIGHT_ARROW
        left, top, width, height
    )
    arrow.fill.solid()
    arrow.fill.fore_color.rgb = fill
    arrow.line.fill.background()


def build_slide4(prs: Presentation) -> None:
    """
    SLIDE 4 — High Level Architecture
    ─────────────────────────────────
    Layout mirrors the reference screenshot:
      • Navy header bar with title
      • Teal left accent stripe
      • Light-grey outer wrapper box
      • Three column cards: INPUT | PYTHON SCRIPT(S) | OUTPUT
        each with a coloured header band, body text, cylinder icon,
        and a "Step N — Label" caption below
      • Right-arrow connectors between cards
      • Note box at the bottom
      • Navy footer with company / confidential text
    """
    slide = prs.slides.add_slide(prs.slide_layouts[6])   # blank

    # ── Full slide background (very light grey) ───────────────────────────────
    add_rect(slide, 0, 0, SLIDE_W, SLIDE_H, fill=WHITE)

    # ── Left teal accent stripe ───────────────────────────────────────────────
    add_rect(slide, 0, 0, Inches(0.55), SLIDE_H, fill=TEAL)

    # ── Top navy header bar ───────────────────────────────────────────────────
    header_h = Inches(1.05)
    add_rect(slide, 0, 0, SLIDE_W, header_h, fill=NAVY)
    add_textbox(slide,
                Inches(0.75), Inches(0.22),
                Inches(11.5), Inches(0.65),
                "High Level Architecture",
                font_size=30, bold=True, color=WHITE, align=PP_ALIGN.LEFT)

    # ── Outer wrapper box (grey bg, light border) ─────────────────────────────
    wrap_l = Inches(0.65)
    wrap_t = Inches(1.18)
    wrap_w = SLIDE_W - Inches(0.85)
    wrap_h = Inches(5.55)
    outer = add_rect(slide, wrap_l, wrap_t, wrap_w, wrap_h,
                     fill=GREY_PANEL,
                     line_color=RGBColor(0xCC, 0xCC, 0xCC), line_width_pt=0.8)

    # ── Column dimensions ─────────────────────────────────────────────────────
    #   Three equal-width cards with gaps for arrows between them
    card_t   = wrap_t + Inches(0.32)
    card_h   = Inches(4.3)
    card_w   = Inches(3.55)
    gap      = Inches(0.52)          # space for arrow between cards
    card_l1  = wrap_l + Inches(0.28)
    card_l2  = card_l1 + card_w + gap
    card_l3  = card_l2 + card_w + gap

    hdr_h    = Inches(0.52)          # coloured header band height
    body_pad = Inches(0.18)          # inner padding

    # ── Helper: build one column card ─────────────────────────────────────────
    def _build_card(left, hdr_color, body_color, header_text,
                    sub_title, bullets, cyl_body, cyl_cap):

        # Header band
        hdr = add_rect(slide, left, card_t, card_w, hdr_h, fill=hdr_color)
        add_textbox(slide,
                    left + body_pad, card_t + Inches(0.1),
                    card_w - body_pad * 2, hdr_h - Inches(0.08),
                    header_text,
                    font_size=13, bold=True, color=WHITE,
                    align=PP_ALIGN.CENTER)

        # Body card
        body_t = card_t + hdr_h
        body_h = card_h - hdr_h
        add_rect(slide, left, body_t, card_w, body_h, fill=body_color,
                 line_color=RGBColor(0xCC, 0xCC, 0xCC), line_width_pt=0.4)

        # Sub-title inside body
        add_textbox(slide,
                    left + body_pad, body_t + Inches(0.18),
                    card_w - body_pad * 2, Inches(0.35),
                    sub_title,
                    font_size=11, bold=True, color=NAVY,
                    align=PP_ALIGN.CENTER)

        # Horizontal rule under sub-title
        add_rect(slide,
                 left + Inches(0.25),
                 body_t + Inches(0.56),
                 card_w - Inches(0.5), Inches(0.02),
                 fill=RGBColor(0xBB, 0xBB, 0xBB))

        # Bullet lines
        bul_t = body_t + Inches(0.65)
        bul_h = Inches(0.35)
        for bi, line in enumerate(bullets):
            add_textbox(slide,
                        left + Inches(0.22), bul_t + bi * bul_h,
                        card_w - Inches(0.3), bul_h,
                        f"-  {line}",
                        font_size=10.5, bold=False, color=DARK_GREY,
                        align=PP_ALIGN.LEFT)

        # Cylinder icon (centred in lower portion of card)
        cyl_w = Inches(0.95)
        cyl_h = Inches(0.78)
        cyl_l = left + (card_w - cyl_w) / 2
        cyl_t = body_t + body_h - Inches(1.05)
        _add_cylinder(slide, cyl_l, cyl_t, cyl_w, cyl_h, cyl_body, cyl_cap)

    # ── Column 1 — INPUT ──────────────────────────────────────────────────────
    _build_card(
        left       = card_l1,
        hdr_color  = INPUT_HDR,
        body_color = INPUT_BG,
        header_text = "INPUT",
        sub_title  = "Config File",
        bullets    = [
            "Snowflake credentials",
            "Superset credentials",
            "RLS credentials",
            "Date range / filters etc.",
        ],
        cyl_body   = RGBColor(0x5B, 0x9B, 0xD5),
        cyl_cap    = RGBColor(0x9D, 0xC3, 0xE6),
    )

    # ── Arrow INPUT → SCRIPT ──────────────────────────────────────────────────
    arr_t = card_t + card_h / 2 - Inches(0.22)
    _add_right_arrow_shape(slide,
                           card_l1 + card_w + Inches(0.06),
                           arr_t, gap - Inches(0.12), Inches(0.44),
                           fill=TEAL)

    # ── Column 2 — PYTHON SCRIPT(S) ──────────────────────────────────────────
    _build_card(
        left       = card_l2,
        hdr_color  = CYAN_HDR,
        body_color = CYAN_LIGHT,
        header_text = "PYTHON SCRIPT(S)",
        sub_title  = "",
        bullets    = [
            "Data validation scripts",
            "Connectivity & smoke tests",
            "Column & sort order checks",
            "Filter behavior checks",
            "Value-count validation etc.",
        ],
        cyl_body   = RGBColor(0x4B, 0xB0, 0xC4),
        cyl_cap    = RGBColor(0x88, 0xCF, 0xDD),
    )

    # ── Arrow SCRIPT → OUTPUT ─────────────────────────────────────────────────
    _add_right_arrow_shape(slide,
                           card_l2 + card_w + Inches(0.06),
                           arr_t, gap - Inches(0.12), Inches(0.44),
                           fill=TEAL)

    # ── Column 3 — OUTPUT ────────────────────────────────────────────────────
    _build_card(
        left       = card_l3,
        hdr_color  = OUTPUT_HDR,
        body_color = OUTPUT_BG,
        header_text = "OUTPUT",
        sub_title  = "Validation Report Files",
        bullets    = [
            "Excel / CSV files",
            "Validation data between",
            "  Snowflake and report",
            "HTML,  JSON summaries",
        ],
        cyl_body   = RGBColor(0x5A, 0xA3, 0x5E),
        cyl_cap    = RGBColor(0x92, 0xC5, 0x84),
    )

    # ── Step labels below each card ───────────────────────────────────────────
    step_y = card_t + card_h + Inches(0.12)
    steps  = [
        (card_l1, "Step 1 — Configure"),
        (card_l2, "Step 2 — Execute"),
        (card_l3, "Step 3 — Review"),
    ]
    for (sx, label) in steps:
        add_textbox(slide,
                    sx, step_y, card_w, Inches(0.35),
                    label,
                    font_size=11, bold=False, color=STEP_GREY,
                    align=PP_ALIGN.CENTER)

    # ── Note box at the bottom ────────────────────────────────────────────────
    note_t = wrap_t + wrap_h + Inches(0.18)
    note_h = Inches(0.45)
    note_box = add_rect(slide,
                        wrap_l, note_t,
                        wrap_w, note_h,
                        fill=NOTE_BG,
                        line_color=NOTE_BORDER, line_width_pt=0.75)
    add_textbox(slide,
                wrap_l + Inches(0.3), note_t + Inches(0.07),
                wrap_w - Inches(0.6), note_h - Inches(0.1),
                "Credentials and parameters are supplied via a single config file "
                "— no hardcoded values anywhere in the scripts.",
                font_size=10, bold=False, color=NAVY,
                align=PP_ALIGN.CENTER)

    # ── Footer ────────────────────────────────────────────────────────────────
    footer_h = Inches(0.38)
    add_rect(slide, 0, SLIDE_H - footer_h, SLIDE_W, footer_h, fill=FOOTER_BG)
    add_textbox(slide,
                Inches(0.4), SLIDE_H - footer_h + Inches(0.07),
                SLIDE_W - Inches(0.8), footer_h - Inches(0.1),
                "Brightly Software  |  QA Automation  |  Confidential",
                font_size=9, bold=False, color=MID_GREY,
                align=PP_ALIGN.CENTER)


# ── Entry point ───────────────────────────────────────────────────────────────

def main() -> None:
    prs = Presentation()
    prs.slide_width  = SLIDE_W
    prs.slide_height = SLIDE_H

    print("Building Slide 1 — Title ...")
    build_slide1(prs)
    print("Building Slide 2 — Approach Overview ...")
    build_slide2(prs)
    print("Building Slide 3 — Outcomes & Benefits ...")
    build_slide3(prs)
    print("Building Slide 4 — High Level Architecture ...")
    build_slide4(prs)

    prs.save(_OUT)
    print(f"\nPresentation saved -> {_OUT}")


if __name__ == "__main__":
    main()
