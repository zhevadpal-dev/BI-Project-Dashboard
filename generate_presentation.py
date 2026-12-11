"""
Business Intelligence for Managerial Decision-Making
11-Slide Executive PowerPoint Generator (16:9 Widescreen | Lavender & Deep Purple Theme)

Inputs:
  - analysis_results.json
  - cleaning_summary.txt
  - charts/02_*.png .. 08_*.png

Output:
  - BI_Project_Presentation.pptx
"""

import json
from pathlib import Path

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

BASE_DIR = Path(__file__).resolve().parent
RESULTS_JSON = BASE_DIR / "analysis_results.json"
CHARTS_DIR = BASE_DIR / "charts"
OUTPUT_PPTX = BASE_DIR / "BI_Project_Presentation.pptx"

# Lavender & Deep Purple Executive Palette (Matched to Streamlit Dashboard)
C_DARK_BG = RGBColor(0x2E, 0x10, 0x65)      # #2E1065 Cover & Closing BG
C_DARK_CARD = RGBColor(0x3D, 0x1A, 0x7A)    # #3D1A7A Dark slide cards
C_LIGHT_BG = RGBColor(0xF8, 0xF5, 0xFF)     # #F8F5FF Content slide BG
C_SOFT_LAV = RGBColor(0xDD, 0xD0, 0xF8)     # #DDD0F8 Soft lavender accent
C_PALE_LAV = RGBColor(0xED, 0xE4, 0xFF)     # #EDE4FF Callout / pill fill
C_CARD_BORDER = RGBColor(0xE2, 0xD6, 0xFA)  # #E2D6FA Subtle card border
C_VIOLET = RGBColor(0x7C, 0x3A, 0xED)       # #7C3AED Vibrant purple accent
C_DEEP_INK = RGBColor(0x22, 0x11, 0x3B)     # #22113B Headings & KPIs
C_BODY_INK = RGBColor(0x2D, 0x26, 0x38)     # #2D2638 Body text
C_MUTED = RGBColor(0x6B, 0x5B, 0x8A)        # #6B5B8A Footers & captions
C_WHITE = RGBColor(0xFF, 0xFF, 0xFF)        # #FFFFFF

FONT_NAME = "Calibri"
TOTAL_SLIDES = 11


# ---------------------------------------------------------------------------
# Slide & Shape Helpers
# ---------------------------------------------------------------------------
def set_slide_bg(slide, rgb: RGBColor) -> None:
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = rgb


def add_rounded_card(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    fill_rgb: RGBColor = C_WHITE,
    border_rgb: RGBColor | None = C_CARD_BORDER,
    border_pt: float = 1.0,
    radius: float = 0.06,
):
    shape = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        Inches(left),
        Inches(top),
        Inches(width),
        Inches(height),
    )
    shape.adjustments[0] = radius
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_rgb
    if border_rgb is not None:
        shape.line.color.rgb = border_rgb
        shape.line.width = Pt(border_pt)
    else:
        shape.line.fill.background()
    shape.shadow.inherit = False
    return shape


def add_rect(slide, left: float, top: float, width: float, height: float, fill_rgb: RGBColor):
    shape = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        Inches(left),
        Inches(top),
        Inches(width),
        Inches(height),
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_rgb
    shape.line.fill.background()
    shape.shadow.inherit = False
    return shape


def add_textbox(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    text: str,
    font_size: float = 14,
    bold: bool = False,
    color: RGBColor = C_BODY_INK,
    align=PP_ALIGN.LEFT,
    v_anchor=MSO_ANCHOR.TOP,
    line_spacing: float = 1.15,
):
    tb = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = v_anchor
    tf.margin_left = Inches(0.04)
    tf.margin_right = Inches(0.04)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)
    p = tf.paragraphs[0]
    p.alignment = align
    p.line_spacing = line_spacing
    r = p.add_run()
    r.text = text
    r.font.name = FONT_NAME
    r.font.size = Pt(font_size)
    r.font.bold = bold
    r.font.color.rgb = color
    return tb


def add_bullets(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    items: list[tuple[str, str]],
    font_size: float = 13.5,
    lead_color: RGBColor = C_DEEP_INK,
    body_color: RGBColor = C_BODY_INK,
    space_after: float = 10,
):
    tb = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.05)
    tf.margin_right = Inches(0.05)
    tf.margin_top = Inches(0.03)
    tf.margin_bottom = Inches(0.03)

    for idx, (lead, body) in enumerate(items):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.space_after = Pt(space_after)
        p.line_spacing = 1.18

        rb = p.add_run()
        rb.text = "▸ "
        rb.font.name = FONT_NAME
        rb.font.size = Pt(font_size)
        rb.font.bold = True
        rb.font.color.rgb = C_VIOLET

        rl = p.add_run()
        rl.text = lead
        rl.font.name = FONT_NAME
        rl.font.size = Pt(font_size)
        rl.font.bold = True
        rl.font.color.rgb = lead_color

        rt = p.add_run()
        rt.text = body
        rt.font.name = FONT_NAME
        rt.font.size = Pt(font_size)
        rt.font.color.rgb = body_color
    return tb


def add_header_and_footer(slide, title: str, tag: str, slide_num: int) -> None:
    """Apply consistent light-lavender header bar, violet accent, and footer."""
    set_slide_bg(slide, C_LIGHT_BG)

    # Top-left category pill (width adapts cleanly to text)
    pill_w = max(1.80, min(2.65, len(tag) * 0.105 + 0.45))
    pill = add_rounded_card(slide, 0.60, 0.34, pill_w, 0.30, fill_rgb=C_PALE_LAV, border_rgb=None, radius=0.45)
    tf_p = pill.text_frame
    tf_p.vertical_anchor = MSO_ANCHOR.MIDDLE
    p_p = tf_p.paragraphs[0]
    p_p.alignment = PP_ALIGN.CENTER
    r_p = p_p.add_run()
    r_p.text = tag.upper()
    r_p.font.name = FONT_NAME
    r_p.font.size = Pt(9.5)
    r_p.font.bold = True
    r_p.font.color.rgb = C_VIOLET

    # Slide Title
    add_textbox(slide, 0.60, 0.66, 12.1, 0.55, title, font_size=26, bold=True, color=C_DEEP_INK)

    # Vibrant violet underline accent
    add_rect(slide, 0.60, 1.24, 1.35, 0.05, C_VIOLET)
    add_rect(slide, 1.95, 1.255, 10.78, 0.015, C_CARD_BORDER)

    # Footer divider + text + slide number
    add_rect(slide, 0.60, 7.02, 12.13, 0.012, C_CARD_BORDER)
    add_textbox(
        slide, 0.60, 7.07, 9.0, 0.30,
        "Business Intelligence for Managerial Decision-Making  |  Zeynep Naz Hevadpal, Ceyda Senem Yiğit, Ece Yakalı",
        font_size=9.5, color=C_MUTED,
    )
    add_textbox(
        slide, 11.4, 7.07, 1.33, 0.30,
        f"{slide_num} / {TOTAL_SLIDES}",
        font_size=9.5, bold=True, color=C_MUTED, align=PP_ALIGN.RIGHT,
    )


def add_fitted_image(slide, img_name: str, box_left: float, box_top: float, box_w: float, box_h: float) -> None:
    """Embed a PNG proportionally centered inside a bounding box without distortion."""
    img_path = CHARTS_DIR / img_name
    with Image.open(img_path) as im:
        iw, ih = im.size
    aspect = iw / ih
    if box_w / box_h > aspect:
        final_h = box_h
        final_w = box_h * aspect
    else:
        final_w = box_w
        final_h = box_w / aspect
    left = box_left + (box_w - final_w) / 2
    top = box_top + (box_h - final_h) / 2
    slide.shapes.add_picture(str(img_path), Inches(left), Inches(top), width=Inches(final_w), height=Inches(final_h))


# ---------------------------------------------------------------------------
# Build 11-Slide Presentation
# ---------------------------------------------------------------------------
def build_presentation() -> None:
    data = json.loads(RESULTS_JSON.read_text(encoding="utf-8"))
    kpis = data["executive_kpis"]

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank_layout = prs.slide_layouts[6]

    # =======================================================================
    # SLIDE 1: TITLE SLIDE (DARK #2E1065)
    # =======================================================================
    s1 = prs.slides.add_slide(blank_layout)
    set_slide_bg(s1, C_DARK_BG)

    # Subtle decorative geometric accents
    add_rounded_card(s1, 9.9, -0.8, 4.2, 4.2, fill_rgb=C_DARK_CARD, border_rgb=None, radius=0.5)
    add_rounded_card(s1, -1.2, 5.2, 3.6, 3.6, fill_rgb=C_DARK_CARD, border_rgb=None, radius=0.5)
    add_rect(s1, 0.85, 0.85, 0.08, 5.8, C_VIOLET)

    # Faculty / Department badge
    add_textbox(
        s1, 1.20, 1.00, 10.8, 0.50,
        "ISTANBUL UNIVERSITY – FACULTY OF ECONOMICS\nDEPARTMENT OF MANAGEMENT INFORMATION SYSTEMS",
        font_size=12.5, bold=True, color=C_SOFT_LAV, line_spacing=1.25,
    )

    # Main Title
    add_textbox(
        s1, 1.20, 2.05, 10.6, 1.65,
        "Business Intelligence for\nManagerial Decision-Making",
        font_size=42, bold=True, color=C_WHITE, line_spacing=1.12,
    )

    # Subtitle
    add_textbox(
        s1, 1.20, 3.82, 10.2, 0.65,
        "B2B Sales Analytics, Interactive Dashboard & Strategic Insights (2003–2005)",
        font_size=19, color=C_SOFT_LAV,
    )

    # Accent divider
    add_rect(s1, 1.20, 4.65, 2.8, 0.06, C_VIOLET)

    # Students & Instructor block
    add_textbox(
        s1, 1.20, 5.05, 10.5, 0.42,
        "Prepared By:  Zeynep Naz Hevadpal, Ceyda Senem Yiğit, Ece Yakalı",
        font_size=15, bold=True, color=C_WHITE,
    )
    add_textbox(
        s1, 1.20, 5.55, 10.5, 0.40,
        "Instructor: [HOCANIN ADI]   |   Business Intelligence (3rd Year Undergraduate)   |   December 11, 2026",
        font_size=13, color=C_SOFT_LAV,
    )

    # =======================================================================
    # SLIDE 2: BUSINESS CONTEXT & OBJECTIVES (TASK 1)
    # =======================================================================
    s2 = prs.slides.add_slide(blank_layout)
    add_header_and_footer(s2, "Business Context & Project Objectives", "Business Understanding", 2)

    # Top Context Card
    add_rounded_card(s2, 0.60, 1.48, 12.13, 1.95, fill_rgb=C_WHITE, border_rgb=C_CARD_BORDER)
    add_rect(s2, 0.60, 1.48, 0.10, 1.95, C_VIOLET)
    add_textbox(s2, 0.90, 1.62, 11.6, 0.36, "Junior BI Analyst Scenario & Core Managerial Questions", font_size=16, bold=True, color=C_DEEP_INK)
    add_bullets(
        s2, 0.90, 2.02, 11.6, 1.30,
        [
            ("Revenue & Growth: ", "How are annual and seasonal sales evolving across 2003–2005, and when do demand peaks occur?"),
            ("Portfolio & Markets: ", "Which product lines, regions, and B2B key accounts generate the majority of revenue?"),
            ("Operational Risk: ", "How much revenue is exposed to cancelled, disputed, or on-hold orders—and where are data gaps?"),
        ],
        font_size=13, space_after=6,
    )

    # 3 SMART Objective Cards
    add_textbox(s2, 0.60, 3.65, 12.1, 0.35, "Three SMART Project Objectives", font_size=15, bold=True, color=C_DEEP_INK)
    obj_cards = [
        ("01", "Audit & Clean Sales Data", "Deliver a 100% null-free, UTF-8 BI dataset from 2,823 raw records with full date, duplicate, and revenue reconciliation audits."),
        ("02", "Build Interactive BI Suite", "Deploy a 3-page interactive dashboard (Streamlit + Power BI/Tableau blueprint) with real-time 6-dimension cross-filtering."),
        ("03", "Drive Strategic Action", "Translate descriptive analytics into prioritized, KPI-backed recommendations for Q4 capacity, KAM retention, and O2C recovery."),
    ]
    for i, (num, heading, desc) in enumerate(obj_cards):
        x = 0.60 + i * 4.13
        add_rounded_card(s2, x, 4.08, 3.88, 2.65, fill_rgb=C_WHITE, border_rgb=C_CARD_BORDER)
        add_rect(s2, x + 0.20, 4.08, 3.48, 0.08, C_VIOLET)
        badge = add_rounded_card(s2, x + 0.24, 4.34, 0.62, 0.44, fill_rgb=C_PALE_LAV, border_rgb=None, radius=0.25)
        tf = badge.text_frame
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = num
        r.font.name = FONT_NAME
        r.font.size = Pt(14)
        r.font.bold = True
        r.font.color.rgb = C_VIOLET

        add_textbox(s2, x + 0.24, 4.92, 3.40, 0.42, heading, font_size=15.5, bold=True, color=C_DEEP_INK)
        add_textbox(s2, x + 0.24, 5.38, 3.40, 1.20, desc, font_size=12.5, color=C_BODY_INK, line_spacing=1.22)

    # =======================================================================
    # SLIDE 3: DATASET & DATA PREPARATION (TASK 2)
    # =======================================================================
    s3 = prs.slides.add_slide(blank_layout)
    add_header_and_footer(s3, "Dataset Profile & Data Preparation Audit", "Data Preparation", 3)

    # Dataset Summary Banner
    add_rounded_card(s3, 0.60, 1.48, 12.13, 0.78, fill_rgb=C_PALE_LAV, border_rgb=C_CARD_BORDER)
    add_textbox(
        s3, 0.85, 1.66, 11.6, 0.45,
        "Source: Kaggle Sample Sales Data (sales_data_sample.csv)   |   2,823 Line Items   |   307 Orders   |   92 Customers   |   19 Countries   |   Jan 2003 – May 2005",
        font_size=13, bold=True, color=C_DEEP_INK, align=PP_ALIGN.CENTER,
    )

    # 2x2 Grid of 4 Cleaning Steps
    prep_steps = [
        ("1. Encoding & Schema Standardization", "Converted raw Windows-1252 CSV to universal UTF-8 (cleaned_sales_data.csv), preserving European customer names and engineering 7 BI time & audit columns (25 → 32 columns)."),
        ("2. Date Parsing & Calendar Integrity", "Transformed ORDERDATE strings ('M/D/YYYY H:MM') into clean ISO-8601 dates ('YYYY-MM-DD'). Verified 0 invalid dates and 100% alignment with YEAR_ID, MONTH_ID, and QTR_ID."),
        ("3. Missing Values & 'NA' Territory Rescue", "Prevented null coercion of 1,074 'NA' (North America) records by standardizing to 'North America'. Imputed optional address fields (ADDRESSLINE2, STATE, POSTALCODE) → 0 nulls remaining."),
        ("4. Duplicate & Revenue Reconciliation Audit", "Confirmed 0 duplicate rows/keys. Uncovered $100.00 PRICEEACH cap on 1,304 rows (46.2%; $1.74M gap vs. QTY×PRICE). Preserved authoritative SALES & added EFFECTIVE_UNIT_PRICE."),
    ]
    positions = [(0.60, 2.50), (6.80, 2.50), (0.60, 4.72), (6.80, 4.72)]
    for (x, y), (heading, desc) in zip(positions, prep_steps):
        add_rounded_card(s3, x, y, 5.93, 1.98, fill_rgb=C_WHITE, border_rgb=C_CARD_BORDER)
        add_rect(s3, x, y + 0.18, 0.09, 1.62, C_VIOLET)
        add_textbox(s3, x + 0.28, y + 0.20, 5.42, 0.40, heading, font_size=15, bold=True, color=C_DEEP_INK)
        add_textbox(s3, x + 0.28, y + 0.66, 5.42, 1.18, desc, font_size=12.5, color=C_BODY_INK, line_spacing=1.22)

    # =======================================================================
    # SLIDE 4: EXECUTIVE KPI SNAPSHOT (TASK 3)
    # =======================================================================
    s4 = prs.slides.add_slide(blank_layout)
    add_header_and_footer(s4, "Executive KPI Snapshot (2003–2005)", "Descriptive Analytics", 4)

    kpi_items = [
        ("TOTAL REVENUE", f"${kpis['total_sales_usd']/1e6:.2f}M", "Exact: $10,032,629"),
        ("UNIQUE ORDERS", f"{kpis['unique_orders']:,}", "9.2 lines / order"),
        ("AVG ORDER VALUE", f"${kpis['average_order_value_usd']:,.0f}", "Median: $33,693"),
        ("TOTAL UNITS SOLD", f"{kpis['total_units_sold']:,}", "323 units / order"),
        ("ACTIVE CUSTOMERS", f"{kpis['unique_customers']}", "92.6% Shipped Rev"),
    ]
    for i, (lbl, val, sub) in enumerate(kpi_items):
        x = 0.60 + i * 2.47
        add_rounded_card(s4, x, 1.85, 2.27, 2.55, fill_rgb=C_WHITE, border_rgb=C_CARD_BORDER)
        add_rect(s4, x + 0.18, 1.85, 1.91, 0.09, C_VIOLET)
        add_textbox(s4, x + 0.12, 2.12, 2.03, 0.35, lbl, font_size=10, bold=True, color=C_MUTED, align=PP_ALIGN.CENTER)
        add_textbox(s4, x + 0.10, 2.62, 2.07, 0.72, val, font_size=30, bold=True, color=C_DEEP_INK, align=PP_ALIGN.CENTER)
        pill = add_rounded_card(s4, x + 0.22, 3.60, 1.83, 0.42, fill_rgb=C_PALE_LAV, border_rgb=None, radius=0.45)
        tf = pill.text_frame
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = sub
        r.font.name = FONT_NAME
        r.font.size = Pt(10.5)
        r.font.bold = True
        r.font.color.rgb = C_VIOLET

    # Bottom Partial-Year 2005 Advisory & Growth Strip
    add_rounded_card(s4, 0.60, 4.82, 12.13, 1.80, fill_rgb=C_WHITE, border_rgb=C_VIOLET, border_pt=1.5)
    add_textbox(s4, 0.90, 5.02, 11.5, 0.38, "Key Growth Context: Partial-Year 2005 Apples-to-Apples Adjustment", font_size=15, bold=True, color=C_VIOLET)
    add_bullets(
        s4, 0.90, 5.45, 11.5, 1.05,
        [
            ("Full-Year 2004 Expansion: ", "Revenue grew +34.3% YoY ($3.52M in 2003 → $4.72M in 2004) driven by +38.5% higher order volume."),
            ("2005 Partial-Year Note (Jan–May): ", "Headline 2005 sales ($1.79M) cover 5 months only; apples-to-apples Jan–May YTD revenue surged +36.4% YoY."),
        ],
        font_size=13, space_after=6,
    )

    # =======================================================================
    # SLIDE 5: REVENUE SEASONALITY & GROWTH TRAJECTORY
    # =======================================================================
    s5 = prs.slides.add_slide(blank_layout)
    add_header_and_footer(s5, "Revenue Seasonality & Growth Trajectory", "Temporal Analysis", 5)

    add_rounded_card(s5, 0.60, 1.50, 7.95, 5.20, fill_rgb=C_WHITE, border_rgb=C_CARD_BORDER)
    add_fitted_image(s5, "02_monthly_sales_seasonality.png", 0.75, 1.65, 7.65, 4.90)

    add_rounded_card(s5, 8.80, 1.50, 3.93, 5.20, fill_rgb=C_WHITE, border_rgb=C_CARD_BORDER)
    add_rect(s5, 8.80, 1.50, 3.93, 0.09, C_VIOLET)
    add_textbox(s5, 9.05, 1.78, 3.45, 0.42, "Key Temporal Insights", font_size=16, bold=True, color=C_DEEP_INK)
    add_bullets(
        s5, 9.05, 2.32, 3.45, 4.15,
        [
            ("Extreme Q4 Peak: ", "October–November sales surge >3× off-peak levels, peaking at $1.03M (Nov 2003) and $1.09M (Nov 2004)."),
            ("2004 Momentum: ", "Full-year sales rose +34.3% YoY with consistent month-over-month outperformance."),
            ("2005 YTD Surge: ", "Every month from Jan–May 2005 beat prior years (+36.4% YTD; May 2005 up +67.5% YoY)."),
            ("Planning Signal: ", "Q4 2005 requires proactive Q3 inventory & credit capacity expansion."),
        ],
        font_size=12.5, space_after=12,
    )

    # =======================================================================
    # SLIDE 6: PRODUCT LINE PERFORMANCE
    # =======================================================================
    s6 = prs.slides.add_slide(blank_layout)
    add_header_and_footer(s6, "Product Line Portfolio Performance", "Product Analytics", 6)

    add_rounded_card(s6, 0.60, 1.50, 7.95, 5.20, fill_rgb=C_WHITE, border_rgb=C_CARD_BORDER)
    add_fitted_image(s6, "03_product_line_performance.png", 0.75, 1.65, 7.65, 4.90)

    add_rounded_card(s6, 8.80, 1.50, 3.93, 5.20, fill_rgb=C_WHITE, border_rgb=C_CARD_BORDER)
    add_rect(s6, 8.80, 1.50, 3.93, 0.09, C_VIOLET)
    add_textbox(s6, 9.05, 1.78, 3.45, 0.42, "Portfolio Concentration", font_size=16, bold=True, color=C_DEEP_INK)
    add_bullets(
        s6, 9.05, 2.32, 3.45, 4.15,
        [
            ("Flagship Dominance: ", "Classic Cars leads with $3.92M (39.1% share) and the highest average line value ($4,053)."),
            ("Core Automotive Pair: ", "Classic + Vintage Cars ($1.90M, 19.0%) jointly generate 58.1% of total revenue."),
            ("Strong Mid-Tier: ", "Motorcycles (11.6%) and Trucks & Buses (11.2%; $3,747 avg line) anchor diversification."),
            ("Long-Tail Review: ", "Trains contributes only 2.3% ($226.2K) — prime candidate for collector bundling."),
        ],
        font_size=12.5, space_after=12,
    )

    # =======================================================================
    # SLIDE 7: GEOGRAPHIC & REGIONAL INSIGHTS
    # =======================================================================
    s7 = prs.slides.add_slide(blank_layout)
    add_header_and_footer(s7, "Geographic & Regional Sales Insights", "Market Geography", 7)

    add_rounded_card(s7, 0.60, 1.50, 7.95, 5.20, fill_rgb=C_WHITE, border_rgb=C_CARD_BORDER)
    add_fitted_image(s7, "04_top_countries_performance.png", 0.75, 1.65, 7.65, 4.90)

    add_rounded_card(s7, 8.80, 1.50, 3.93, 5.20, fill_rgb=C_WHITE, border_rgb=C_CARD_BORDER)
    add_rect(s7, 8.80, 1.50, 3.93, 0.09, C_VIOLET)
    add_textbox(s7, 9.05, 1.78, 3.45, 0.42, "Regional Leadership", font_size=16, bold=True, color=C_DEEP_INK)
    add_bullets(
        s7, 9.05, 2.32, 3.45, 4.15,
        [
            ("Territory Leaders: ", "EMEA ($4.98M, 49.6%) and North America ($3.85M, 38.4%) generate 88.0% of global sales."),
            ("Top 3 Countries: ", "USA ($3.63M, 36.2%), Spain ($1.22M, 12.1%), and France ($1.11M, 11.1%) dominate national demand."),
            ("Uniform Regional AOV: ", "All 4 territories cluster tightly around ~$32.7K AOV — proving APAC (7.4%) & Japan (4.5%) lack volume, not basket size."),
            ("White Space: ", "Germany ($220.5K, 2.2%) offers immediate European expansion upside."),
        ],
        font_size=12.2, space_after=11,
    )

    # =======================================================================
    # SLIDE 8: CUSTOMER SEGMENTATION & DEAL SIZE
    # =======================================================================
    s8 = prs.slides.add_slide(blank_layout)
    add_header_and_footer(s8, "Customer Segmentation & Deal Size Economics", "B2B Revenue Structure", 8)

    # Two Side-by-Side Chart Cards
    add_rounded_card(s8, 0.60, 1.48, 5.92, 4.05, fill_rgb=C_WHITE, border_rgb=C_CARD_BORDER)
    add_fitted_image(s8, "06_deal_size_distribution.png", 0.72, 1.58, 5.68, 3.85)

    add_rounded_card(s8, 6.81, 1.48, 5.92, 4.05, fill_rgb=C_WHITE, border_rgb=C_CARD_BORDER)
    add_fitted_image(s8, "08_top_customers_pareto.png", 6.93, 1.58, 5.68, 3.85)

    # Bottom 3 Concise Takeaway Pills
    s8_pills = [
        ("Medium Tier Backbone", "60.7% of revenue ($6.09M) at $4,398 avg line."),
        ("Small Tier Overhead", "45.4% of line items yield only 26.3% of sales."),
        ("Key Account Pareto Risk", "Top 2 buyers = 15.6% of total sales (Top 10 = 29.4%)."),
    ]
    for i, (h, b) in enumerate(s8_pills):
        x = 0.60 + i * 4.13
        add_rounded_card(s8, x, 5.75, 3.88, 1.05, fill_rgb=C_PALE_LAV, border_rgb=C_CARD_BORDER)
        add_textbox(s8, x + 0.18, 5.86, 3.52, 0.32, h, font_size=12.5, bold=True, color=C_VIOLET)
        add_textbox(s8, x + 0.18, 6.20, 3.52, 0.50, b, font_size=11.5, color=C_DEEP_INK)

    # =======================================================================
    # SLIDE 9: ORDER OPERATIONS & RISK ANALYSIS
    # =======================================================================
    s9 = prs.slides.add_slide(blank_layout)
    add_header_and_footer(s9, "Order Operations & Fulfillment Risk Analysis", "Operational Health", 9)

    add_rounded_card(s9, 0.60, 1.50, 7.95, 5.20, fill_rgb=C_WHITE, border_rgb=C_CARD_BORDER)
    add_fitted_image(s9, "07_order_status_analysis.png", 0.75, 1.65, 7.65, 4.90)

    add_rounded_card(s9, 8.80, 1.50, 3.93, 5.20, fill_rgb=C_WHITE, border_rgb=C_CARD_BORDER)
    add_rect(s9, 8.80, 1.50, 3.93, 0.09, C_VIOLET)
    add_textbox(s9, 9.05, 1.78, 3.45, 0.42, "Revenue at Risk", font_size=16, bold=True, color=C_DEEP_INK)
    add_bullets(
        s9, 9.05, 2.32, 3.45, 4.15,
        [
            ("Strong Baseline: ", "92.61% of revenue ($9.29M across 286 orders) is successfully Shipped."),
            ("Non-Shipped Exposure: ", "$741.1K (7.39% across 21 orders) remains unshipped — led by Cancelled ($194.5K) & On Hold ($179.0K)."),
            ("Recoverable Pipeline: ", "On Hold, In Process ($144.7K), and Disputed ($72.2K) total $395.9K in actionable O2C risk."),
            ("High-Value Impact: ", "Non-shipped AOV ($35.3K) exceeds global AOV ($32.7K)."),
        ],
        font_size=12.2, space_after=11,
    )

    # =======================================================================
    # SLIDE 10: INTERACTIVE BI DASHBOARD SHOWCASE (TASK 4)
    # =======================================================================
    s10 = prs.slides.add_slide(blank_layout)
    add_header_and_footer(s10, "Interactive 3-Page BI Dashboard Showcase", "BI Dashboard Architecture", 10)

    pages_spec = [
        (
            "Page 1 · Executive Overview",
            [
                ("5 Executive KPIs: ", "Revenue, Orders, AOV, Units, Customers."),
                ("Growth & Seasonality: ", "Monthly seasonality curve + Full-Year / YTD (Jan–May) toggle."),
                ("Portfolio Mix: ", "Product line share & quarterly trajectory."),
            ],
        ),
        (
            "Page 2 · Regional & Customer",
            [
                ("Geo Benchmarking: ", "Territory revenue vs. AOV & Top 10 countries."),
                ("Key Account Focus: ", "Top 12 B2B accounts colored by territory."),
                ("Cross-Matrix: ", "Territory × Product Line heatmap & searchable directory."),
            ],
        ),
        (
            "Page 3 · Order Operations",
            [
                ("Fulfillment Risk: ", "Non-shipped status drill-down & O2C watchlist."),
                ("Deal Economics: ", "Small / Medium / Large revenue vs. volume share."),
                ("ERP Pricing Audit: ", "Authoritative SALES vs. $100-capped QTY×PRICE."),
            ],
        ),
    ]
    for i, (ptitle, pbullets) in enumerate(pages_spec):
        x = 0.60 + i * 4.13
        add_rounded_card(s10, x, 1.52, 3.88, 3.70, fill_rgb=C_WHITE, border_rgb=C_CARD_BORDER)
        add_rect(s10, x, 1.52, 3.88, 0.10, C_VIOLET)
        add_textbox(s10, x + 0.22, 1.78, 3.44, 0.42, ptitle, font_size=15, bold=True, color=C_DEEP_INK)
        add_bullets(s10, x + 0.22, 2.30, 3.44, 2.75, pbullets, font_size=12.2, space_after=10)

    # Bottom Cross-Filtering & Live Link Strip
    add_rounded_card(s10, 0.60, 5.48, 12.13, 1.25, fill_rgb=C_DARK_BG, border_rgb=None)
    add_textbox(
        s10, 0.88, 5.62, 7.6, 0.36,
        "Unified Interactive Capabilities (Streamlit + Power BI / Tableau Blueprint)",
        font_size=14, bold=True, color=C_WHITE,
    )
    add_textbox(
        s10, 0.88, 6.02, 7.8, 0.56,
        "• Real-time 6-dimension floating Filters popover (Year, Quarter, Territory, Product Line, Deal Size, Status)\n"
        "• One-click filtered CSV export + 15 documented DAX & Tableau Calculated Fields (BI_Setup_Guide.md)",
        font_size=11.5, color=C_SOFT_LAV, line_spacing=1.22,
    )
    link_box = add_rounded_card(s10, 8.95, 5.68, 3.50, 0.84, fill_rgb=C_DARK_CARD, border_rgb=C_VIOLET, border_pt=1.5)
    add_textbox(s10, 9.10, 5.76, 3.20, 0.28, "LIVE DASHBOARD URL", font_size=9.5, bold=True, color=C_SOFT_LAV, align=PP_ALIGN.CENTER)
    add_textbox(s10, 9.10, 6.06, 3.20, 0.36, "[Streamlit Link Here]", font_size=12.5, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)

    # =======================================================================
    # SLIDE 11: STRATEGIC RECOMMENDATIONS (DARK #2E1065 — BALANCED & CLEAN)
    # =======================================================================
    s11 = prs.slides.add_slide(blank_layout)
    set_slide_bg(s11, C_DARK_BG)

    add_textbox(s11, 0.65, 0.45, 6.0, 0.30, "MANAGERIAL ROADMAP", font_size=10.5, bold=True, color=C_SOFT_LAV)
    add_textbox(s11, 0.65, 0.78, 12.0, 0.55, "Strategic Recommendations for Senior Management", font_size=28, bold=True, color=C_WHITE)
    add_rect(s11, 0.65, 1.40, 1.60, 0.06, C_VIOLET)

    recs = [
        ("01 · Seasonal Inventory & Q4 Readiness", "Lock Classic & Vintage Car allocations by July and offer Q3 pre-order incentives to absorb the >3× October–November surge (+36.4% YTD pace)."),
        ("02 · Core Product Scaling & Tail Bundling", "Expand high-ticket Classic Cars ($4,053 avg) & Trucks/Buses; bundle low-volume Trains (2.3%) with Vintage Cars to improve inventory velocity."),
        ("03 · Order-to-Cash (O2C) Risk Recovery", "Run weekly watchlist reviews on $741.1K non-shipped orders—automating credit hold approvals ($179K) and resolving disputes ($72K) to unlock cash."),
        ("04 · Key Account Loyalty & Tier Migration", "Assign dedicated KAM & QBRs to Top 2 buyers (15.6% share), expand Germany ($220K), and incentivize Small → Medium deal upgrades."),
    ]
    rec_pos = [(0.65, 1.85), (6.80, 1.85), (0.65, 4.25), (6.80, 4.25)]
    for (x, y), (heading, body) in zip(rec_pos, recs):
        add_rounded_card(s11, x, y, 5.88, 2.10, fill_rgb=C_DARK_CARD, border_rgb=C_VIOLET, border_pt=1.2)
        add_textbox(s11, x + 0.28, y + 0.26, 5.32, 0.42, heading, font_size=16, bold=True, color=C_SOFT_LAV)
        add_textbox(s11, x + 0.28, y + 0.78, 5.32, 1.15, body, font_size=13.5, color=C_WHITE, line_spacing=1.28)

    # Subtle bottom metadata footer
    add_textbox(
        s11, 0.65, 6.88, 10.5, 0.32,
        "Zeynep Naz Hevadpal, Ceyda Senem Yiğit, Ece Yakalı   ·   Istanbul University, Department of MIS   ·   December 11, 2026",
        font_size=10.5, color=C_SOFT_LAV,
    )
    add_textbox(
        s11, 11.4, 6.88, 1.28, 0.32,
        f"11 / {TOTAL_SLIDES}",
        font_size=10.5, bold=True, color=C_SOFT_LAV, align=PP_ALIGN.RIGHT,
    )

    prs.save(str(OUTPUT_PPTX))
    print(f"Saved: {OUTPUT_PPTX.name}")
    print(f"Total slides: {len(prs.slides)}")


if __name__ == "__main__":
    build_presentation()
