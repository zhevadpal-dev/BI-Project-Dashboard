"""
Business Intelligence for Managerial Decision-Making
Comprehensive Academic & Corporate Word Report Generator (Task 1 - Task 6)

Inputs:
  - analysis_results.json
  - cleaning_summary.txt
  - charts/01_*.png .. 08_*.png

Output:
  - BI_Project_Report.docx (3,000-4,000 narrative words, clean academic layout)
"""

import json
from pathlib import Path

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor

BASE_DIR = Path(__file__).resolve().parent
RESULTS_JSON = BASE_DIR / "analysis_results.json"
CLEANING_TXT = BASE_DIR / "cleaning_summary.txt"
CHARTS_DIR = BASE_DIR / "charts"
OUTPUT_DOCX = BASE_DIR / "BI_Project_Report.docx"

# Corporate Academic Palette
NAVY_HEX = "1B365D"
STEEL_HEX = "2E6B9E"
LIGHT_BG_HEX = "F1F5F9"
CALLOUT_BG_HEX = "EFF6FF"
BORDER_HEX = "CBD5E1"

NAVY_RGB = RGBColor(0x1B, 0x36, 0x5D)
STEEL_RGB = RGBColor(0x2E, 0x6B, 0x9E)
TEXT_RGB = RGBColor(0x1E, 0x29, 0x3B)
MUTED_RGB = RGBColor(0x47, 0x55, 0x69)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


# ---------------------------------------------------------------------------
# XML Formatting Helpers
# ---------------------------------------------------------------------------
def set_cell_shading(cell, hex_color: str) -> None:
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=105, bottom=105, left=130, right=130) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, border_color: str = BORDER_HEX) -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'  <w:top w:val="single" w:sz="6" w:space="0" w:color="{NAVY_HEX}"/>'
        f'  <w:bottom w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
        f'  <w:insideH w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>'
        f'  <w:left w:val="none"/>'
        f'  <w:right w:val="none"/>'
        f'  <w:insideV w:val="none"/>'
        f"</w:tblBorders>"
    )
    tblPr.append(borders)


def add_page_number_field(paragraph) -> None:
    run = paragraph.add_run("Page ")
    run.font.name = "Calibri"
    run.font.size = Pt(8.5)
    run.font.color.rgb = MUTED_RGB

    fldSimple = OxmlElement("w:fldSimple")
    fldSimple.set(qn("w:instr"), "PAGE")
    paragraph._p.append(fldSimple)

    run2 = paragraph.add_run(" of ")
    run2.font.name = "Calibri"
    run2.font.size = Pt(8.5)
    run2.font.color.rgb = MUTED_RGB

    fldSimple2 = OxmlElement("w:fldSimple")
    fldSimple2.set(qn("w:instr"), "NUMPAGES")
    paragraph._p.append(fldSimple2)


def add_table_caption(doc: Document, caption: str) -> None:
    """Add a numbered table caption that stays attached to the following table."""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(14)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(caption)
    r.bold = True
    r.font.name = "Calibri"
    r.font.size = Pt(9.8)
    r.font.color.rgb = NAVY_RGB


def add_styled_table(
    doc: Document,
    headers: list[str],
    rows: list[list[str]],
    col_widths=None,
    right_align_cols=None,
    caption: str | None = None,
):
    if caption:
        add_table_caption(doc, caption)

    right_align_cols = set(right_align_cols or [])
    table = doc.add_table(rows=len(rows) + 1, cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    set_table_borders(table)

    # Header row: repeat on page break (tblHeader) + never split (cantSplit)
    hdr_cells = table.rows[0].cells
    trPr = table.rows[0]._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    trPr.append(OxmlElement("w:cantSplit"))
    for j, h in enumerate(headers):
        cell = hdr_cells[j]
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=120, bottom=120, left=130, right=130)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.keep_with_next = True
        if j in right_align_cols:
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        r = p.add_run(h)
        r.bold = True
        r.font.name = "Calibri"
        r.font.size = Pt(9.5)
        r.font.color.rgb = WHITE_RGB

    # Data rows
    for i, row_data in enumerate(rows):
        row_cells = table.rows[i + 1].cells
        trPr_r = table.rows[i + 1]._tr.get_or_add_trPr()
        trPr_r.append(OxmlElement("w:cantSplit"))
        bg = LIGHT_BG_HEX if i % 2 == 1 else "FFFFFF"
        for j, val in enumerate(row_data):
            cell = row_cells[j]
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=105, bottom=105, left=130, right=130)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.12
            if j in right_align_cols:
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            r = p.add_run(str(val))
            r.font.name = "Calibri"
            r.font.size = Pt(9.3)
            r.font.color.rgb = TEXT_RGB
            if j == 0:
                r.bold = True

    if col_widths:
        for row in table.rows:
            for idx, width in enumerate(col_widths):
                row.cells[idx].width = Inches(width)

    # Generous post-table vertical breathing space (16 pt)
    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_before = Pt(0)
    spacer.paragraph_format.space_after = Pt(16)
    return table


def add_callout(doc: Document, title: str, text: str) -> None:
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    trPr = tbl.rows[0]._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))
    cell = tbl.cell(0, 0)
    cell.width = Inches(6.5)
    set_cell_shading(cell, CALLOUT_BG_HEX)
    set_cell_margins(cell, top=130, bottom=130, left=180, right=160)
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'  <w:left w:val="single" w:sz="24" w:space="0" w:color="{NAVY_HEX}"/>'
        f'  <w:top w:val="none"/><w:right w:val="none"/><w:bottom w:val="none"/>'
        f"</w:tcBorders>"
    )
    tcPr.append(tcBorders)

    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.18
    rt = p.add_run(f"{title}: ")
    rt.bold = True
    rt.font.name = "Calibri"
    rt.font.size = Pt(10)
    rt.font.color.rgb = NAVY_RGB
    rb = p.add_run(text)
    rb.font.name = "Calibri"
    rb.font.size = Pt(10)
    rb.font.color.rgb = TEXT_RGB

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(14)


def add_heading_1(doc: Document, text: str) -> None:
    p = doc.add_heading(text, level=1)
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(10)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = "Calibri"
        r.font.size = Pt(15.5)
        r.font.bold = True
        r.font.color.rgb = NAVY_RGB
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'  <w:bottom w:val="single" w:sz="8" w:space="4" w:color="{STEEL_HEX}"/>'
        f"</w:pBdr>"
    )
    pPr.append(pBdr)


def add_heading_2(doc: Document, text: str) -> None:
    p = doc.add_heading(text, level=2)
    p.paragraph_format.space_before = Pt(14)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = "Calibri"
        r.font.size = Pt(12)
        r.font.bold = True
        r.font.color.rgb = STEEL_RGB


def add_body(doc: Document, text: str, bold_prefix: str = "") -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(8)
    p.paragraph_format.line_spacing = 1.18
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    if bold_prefix:
        rp = p.add_run(bold_prefix)
        rp.bold = True
        rp.font.name = "Calibri"
        rp.font.size = Pt(10.5)
        rp.font.color.rgb = NAVY_RGB
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(10.5)
    r.font.color.rgb = TEXT_RGB


def add_bullet(doc: Document, bold_lead: str, text: str) -> None:
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(5)
    p.paragraph_format.line_spacing = 1.16
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    rl = p.add_run(bold_lead)
    rl.bold = True
    rl.font.name = "Calibri"
    rl.font.size = Pt(10.2)
    rl.font.color.rgb = NAVY_RGB
    rt = p.add_run(text)
    rt.font.name = "Calibri"
    rt.font.size = Pt(10.2)
    rt.font.color.rgb = TEXT_RGB


def add_figure(doc: Document, img_name: str, caption: str, width_inches: float = 6.1) -> None:
    img_path = CHARTS_DIR / img_name
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(12)
    p_img.paragraph_format.space_after = Pt(4)
    p_img.paragraph_format.keep_with_next = True
    run = p_img.add_run()
    run.add_picture(str(img_path), width=Inches(width_inches))

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_before = Pt(0)
    p_cap.paragraph_format.space_after = Pt(14)
    rc = p_cap.add_run(caption)
    rc.italic = True
    rc.font.name = "Calibri"
    rc.font.size = Pt(9.3)
    rc.font.color.rgb = MUTED_RGB


# ---------------------------------------------------------------------------
# Main Report Builder
# ---------------------------------------------------------------------------
def build_report() -> None:
    data = json.loads(RESULTS_JSON.read_text(encoding="utf-8"))
    _cleaning_text = CLEANING_TXT.read_text(encoding="utf-8")

    kpis = data["executive_kpis"]
    dq = data["data_quality_summary"]
    ann = data["annual_performance"]
    ytd = data["ytd_jan_may_comparison"]
    prods = data["product_line_performance"]
    ctrys = data["country_performance"]
    terrs = data["territory_performance"]
    deals = data["deal_size_distribution"]
    stats = data["order_status_breakdown"]
    custs = data["top_15_customers"]

    doc = Document()

    # Page margins, Header & Footer (clean cover page via different_first_page_header_footer)
    for sec in doc.sections:
        sec.top_margin = Inches(0.95)
        sec.bottom_margin = Inches(0.95)
        sec.left_margin = Inches(1.0)
        sec.right_margin = Inches(1.0)
        sec.different_first_page_header_footer = True

        # Header (content pages only)
        hdr = sec.header.paragraphs[0]
        hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        rh = hdr.add_run("Business Intelligence for Managerial Decision-Making  |  Semester-End Project Report")
        rh.font.name = "Calibri"
        rh.font.size = Pt(8.5)
        rh.font.color.rgb = MUTED_RGB

        # Footer (content pages only — updated with student names)
        ftr = sec.footer.paragraphs[0]
        ftr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        rf = ftr.add_run("Zeynep Naz Hevadpal, Ceyda Senem Yiğit, Ece Yakalı  |  ")
        rf.font.name = "Calibri"
        rf.font.size = Pt(8.5)
        rf.font.color.rgb = MUTED_RGB
        add_page_number_field(ftr)

    # =======================================================================
    # PAGE 1: CLEAN ACADEMIC COVER PAGE (NO DATA TABLES)
    # =======================================================================
    p_uni = doc.add_paragraph()
    p_uni.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_uni.paragraph_format.space_before = Pt(48)
    p_uni.paragraph_format.space_after = Pt(10)
    r_uni = p_uni.add_run("ISTANBUL UNIVERSITY")
    r_uni.bold = True
    r_uni.font.name = "Calibri"
    r_uni.font.size = Pt(15)
    r_uni.font.color.rgb = NAVY_RGB

    p_fac = doc.add_paragraph()
    p_fac.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_fac.paragraph_format.space_before = Pt(0)
    p_fac.paragraph_format.space_after = Pt(28)
    r_fac = p_fac.add_run("Faculty of Economics\nDepartment of Management Information Systems")
    r_fac.bold = True
    r_fac.font.name = "Calibri"
    r_fac.font.size = Pt(12)
    r_fac.font.color.rgb = STEEL_RGB

    p_course = doc.add_paragraph()
    p_course.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_course.paragraph_format.space_before = Pt(0)
    p_course.paragraph_format.space_after = Pt(46)
    r_course = p_course.add_run("Business Intelligence\n3rd Year – Undergraduate  |  Semester-End Project Assignment")
    r_course.font.name = "Calibri"
    r_course.font.size = Pt(11)
    r_course.font.color.rgb = MUTED_RGB

    # Clean Horizontal Accent Line Above Title
    p_rule_top = doc.add_paragraph()
    p_rule_top.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_rule_top.paragraph_format.space_before = Pt(0)
    p_rule_top.paragraph_format.space_after = Pt(22)
    pPr_t = p_rule_top._p.get_or_add_pPr()
    pPr_t.append(parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="1" w:color="{NAVY_HEX}"/></w:pBdr>'))

    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_before = Pt(6)
    p_title.paragraph_format.space_after = Pt(14)
    r_title = p_title.add_run("Business Intelligence for Managerial Decision-Making")
    r_title.bold = True
    r_title.font.name = "Calibri"
    r_title.font.size = Pt(23)
    r_title.font.color.rgb = NAVY_RGB

    p_sub = doc.add_paragraph()
    p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_sub.paragraph_format.space_before = Pt(0)
    p_sub.paragraph_format.space_after = Pt(22)
    p_sub.paragraph_format.line_spacing = 1.25
    r_sub = p_sub.add_run(
        "End-to-End Sales Data Preparation, Descriptive Analytics,\n"
        "Interactive BI Dashboard Design, and Strategic Recommendations"
    )
    r_sub.font.name = "Calibri"
    r_sub.font.size = Pt(12)
    r_sub.font.color.rgb = STEEL_RGB

    # Clean Horizontal Accent Line Below Subtitle
    p_rule_bot = doc.add_paragraph()
    p_rule_bot.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_rule_bot.paragraph_format.space_before = Pt(0)
    p_rule_bot.paragraph_format.space_after = Pt(72)
    pPr_b = p_rule_bot._p.get_or_add_pPr()
    pPr_b.append(parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="1" w:color="{NAVY_HEX}"/></w:pBdr>'))

    # Centered Academic Metadata Block (Pure Typography — No Tables)
    cover_meta = [
        ("Prepared By (Students)", "Zeynep Naz Hevadpal, Ceyda Senem Yiğit, Ece Yakalı"),
        ("Instructor", "[HOCANIN ADI]"),
        ("Date", "December 11, 2026"),
    ]
    for label, val in cover_meta:
        pm = doc.add_paragraph()
        pm.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pm.paragraph_format.space_before = Pt(6)
        pm.paragraph_format.space_after = Pt(8)
        rl = pm.add_run(f"{label}\n")
        rl.bold = True
        rl.font.name = "Calibri"
        rl.font.size = Pt(10)
        rl.font.color.rgb = STEEL_RGB
        rv = pm.add_run(val)
        rv.font.name = "Calibri"
        rv.font.size = Pt(11.5)
        rv.font.color.rgb = TEXT_RGB

    doc.add_page_break()

    # =======================================================================
    # PAGE 2: TABLE OF CONTENTS & LIST OF FIGURES
    # =======================================================================
    add_heading_1(doc, "Table of Contents")
    add_body(
        doc,
        "This report follows the six-task evaluation framework defined in the Business Intelligence semester-end project assignment, progressing from organizational framing and rigorous ETL auditing to descriptive analytics, interactive dashboard architecture, and strategic managerial recommendations."
    )
    toc_rows = [
        ["Executive Summary", "Concise Synthesis of Findings & Headline Performance KPIs"],
        ["1. Business Understanding (Task 1)", "Organizational Context, Managerial Questions & KPI Framework"],
        ["2. Data Collection and Preparation (Task 2)", "ETL Pipeline, Missing Value Remediation, Date & Revenue Audits"],
        ["3. Descriptive Data Analysis & Visual Findings (Task 3)", "Temporal, Product, Geographic, Deal Size, Fulfillment & Customer Analyses"],
        ["4. Interactive BI Dashboard Architecture (Task 4)", "3-Page Dashboard Design, DAX/Tableau Measures & Cross-Filtering"],
        ["5. Managerial Insights & Strategic Recommendations (Task 5)", "Synthesized Findings & Prioritized 6-Initiative Action Roadmap"],
        ["6. Conclusion, Limitations & Deliverables Alignment (Task 6)", "Key Conclusions, Methodological Caveats & Presentation Readiness"],
        ["References", "Academic Literature & Data Source Citations"],
    ]
    add_styled_table(
        doc,
        ["Section", "Scope & Core Contents"],
        toc_rows,
        col_widths=[2.6, 3.9],
        caption="Table 0.1: Report Structure and Task Mapping",
    )

    add_heading_2(doc, "List of Analytical Figures")
    add_body(
        doc,
        "All eight visualizations embedded in Section 3 were programmatically rendered at 300 DPI directly from the cleansed BI dataset (cleaned_sales_data.csv) using a unified corporate visual standard."
    )
    fig_list = [
        ["Figure 1", "Annual Revenue Performance & Apples-to-Apples YTD Growth (2003–2005)"],
        ["Figure 2", "Monthly Sales Seasonality & Year-over-Year Comparison (2003–2005)"],
        ["Figure 3", "Product Line Performance: Revenue Contribution & Average Line-Item Value"],
        ["Figure 4", "Top 10 Countries by Total Sales Revenue (2003–2005)"],
        ["Figure 5", "Regional (Territory) Sales Performance & Average Order Value"],
        ["Figure 6", "Deal Size Distribution: Revenue vs. Transaction Volume & Ticket Size"],
        ["Figure 7", "Order Fulfillment Status & Non-Shipped Revenue Risk Analysis"],
        ["Figure 8", "Top 10 Key Accounts by Total Sales Revenue (2003–2005)"],
    ]
    add_styled_table(
        doc,
        ["Figure", "Chart Title"],
        fig_list,
        col_widths=[1.1, 5.4],
        caption="Table 0.2: Index of Embedded 300 DPI Analytical Charts",
    )

    doc.add_page_break()

    # =======================================================================
    # PAGE 3: CONCISE EXECUTIVE SUMMARY (~175 WORDS) + KPI SUMMARY TABLE
    # =======================================================================
    add_heading_1(doc, "Executive Summary")
    add_body(
        doc,
        "This project delivers an end-to-end Business Intelligence (BI) solution for a medium-sized B2B specialty collectibles distributor using 2,823 sales line items across 307 unique orders, 92 active accounts, and 19 countries (January 2003 – May 2005). By combining rigorous Python-based ETL data cleansing with a three-page interactive BI dashboard (Streamlit and Power BI/Tableau), the analysis converts raw operational records into reliable executive decision support."
    )
    add_bullet(
        doc,
        "Data Quality Safeguards: ",
        "Prevented a 38.4% regional blind spot by rescuing 1,074 'NA' (North America) records from null coercion, and preserved $1,741,742.06 in revenue accuracy by auditing a $100.00 unit-price cap affecting 46.2% of records."
    )
    add_bullet(
        doc,
        "Sustained Commercial Growth: ",
        "Total revenue reached $10.03M (AOV: $32,680). Full-year sales grew +34.32% in 2004, while apples-to-apples January–May YTD sales accelerated +36.41% in 2005."
    )
    add_bullet(
        doc,
        "Structural Concentrations: ",
        "Classic and Vintage Cars drive 58.1% of revenue, EMEA and North America generate 88.0% of global sales, and peak Q4 (Oct–Nov) demand surges over 3× off-peak levels."
    )
    add_bullet(
        doc,
        "Priority Action Areas: ",
        "Management should protect the top two accounts (15.6% of sales), recover $741.1K in non-shipped orders, scale Q4 inventory readiness, and remediate ERP pricing caps."
    )

    add_body(
        doc,
        "Table 1.0 consolidates the verified baseline KPIs computed from cleaned_sales_data.csv that anchor all subsequent analyses and dashboard views."
    )
    exec_kpi_rows = [
        ["Total Sales Revenue", f"${kpis['total_sales_usd']:,.2f}", "Authoritative SALES sum (Jan 2003 – May 2005)"],
        ["Unique Orders / Line Items", f"{kpis['unique_orders']:,} / {kpis['total_line_items']:,}", f"Average {kpis['average_lines_per_order']:.2f} line items per order"],
        ["Average Order Value (AOV)", f"${kpis['average_order_value_usd']:,.2f}", f"Median order value: ${kpis['median_order_value_usd']:,.2f}"],
        ["Total Units Sold", f"{kpis['total_units_sold']:,}", f"Average {kpis['average_units_per_order']:.1f} units per order"],
        ["Active B2B Customers / Products", f"{kpis['unique_customers']} / {kpis['unique_products']}", "19 countries across 4 commercial territories"],
        ["2004 Full-Year / 2005 YTD Growth", "+34.32% / +36.41%", "Sustained expansion on apples-to-apples Jan–May basis"],
        ["Fulfillment Rate (Shipped Revenue)", f"{kpis['shipped_revenue_share_pct']:.2f}%", f"Non-shipped revenue at risk: ${kpis['non_shipped_revenue_usd']:,.2f} (21 orders)"],
        ["Top 10 Key Account Concentration", f"{kpis['top_10_customers_revenue_share_pct']:.2f}%", "Top 2 accounts alone represent 15.62% of total revenue"],
    ]
    add_styled_table(
        doc,
        ["Executive KPI", "Observed Value", "Managerial Context"],
        exec_kpi_rows,
        col_widths=[2.1, 1.5, 2.9],
        caption="Table 1.0: Verified Executive Performance Baseline (2003–2005)",
    )

    doc.add_page_break()

    # =======================================================================
    # SECTION 1: BUSINESS UNDERSTANDING (TASK 1)
    # =======================================================================
    add_heading_1(doc, "1. Business Understanding (Task 1)")
    add_heading_2(doc, "1.1 Organizational Context and Decision Problem")
    add_body(
        doc,
        "The subject organization operates as a medium-sized wholesale and B2B distribution enterprise specializing in collectible scale models and replica vehicles—spanning Classic Cars, Vintage Cars, Motorcycles, Trucks and Buses, Planes, Ships, and Trains. With commercial operations distributed across 19 countries in four sales territories (EMEA, North America, APAC, and Japan), management relies on order-level ERP extracts to monitor revenue momentum, allocate inventory across product lines, manage regional sales teams, and track order fulfillment health. Historically, reporting relied on static spreadsheet exports that lacked standardized data validation, cross-dimensional filtering, and executive-ready visualization. As transaction volume scaled past 1,300 line items per year in 2004, leadership experienced growing blind spots around seasonal demand spikes, customer dependency risk, and revenue tied up in non-shipped orders."
    )
    add_body(
        doc,
        "In this semester-end Business Intelligence engagement, the analytical team assumes the role of Junior Business Intelligence Analysts tasked with bridging the gap between raw operational data and strategic decision-making. Following established BI methodology (Sharda et al., 2020), the project translates managerial information needs into a structured analytical pipeline: auditing and cleansing source data, quantifying descriptive performance indicators, designing a three-page interactive BI dashboard (implemented both as a live Streamlit application and a reproducible Power BI/Tableau blueprint), and synthesizing evidence-based managerial recommendations."
    )

    add_heading_2(doc, "1.2 Managerial Research Questions")
    add_body(
        doc,
        "To ensure every analytical output directly supports executive decision-making, the project is anchored in six core managerial research questions covering growth, product mix, geography, deal economics, operations, and customer risk:"
    )
    add_bullet(doc, "MQ1 — Revenue Growth & Seasonality: ", "How has total sales revenue evolved across 2003, 2004, and partial-year 2005, and what seasonal patterns dictate inventory and working-capital planning?")
    add_bullet(doc, "MQ2 — Product Portfolio Concentration: ", "Which product lines drive revenue and average ticket value, and where do portfolio diversification or bundling opportunities exist?")
    add_bullet(doc, "MQ3 — Geographic & Regional Performance: ", "How is revenue distributed across countries and sales territories, and do regional Average Order Values (AOV) reveal structural pricing or order-size differences?")
    add_bullet(doc, "MQ4 — Deal Size Economics: ", "How do Small, Medium, and Large transactions balance operational transaction volume against commercial revenue contribution?")
    add_bullet(doc, "MQ5 — Order Fulfillment & Operational Risk: ", "What proportion of revenue is successfully shipped versus exposed to cancellations, credit holds, disputes, or in-process delays?")
    add_bullet(doc, "MQ6 — Key Account Dependency: ", "To what extent is corporate revenue concentrated among top B2B customers, and what retention risks emerge from this Pareto structure?")

    add_heading_2(doc, "1.3 Key Performance Indicator (KPI) Framework")
    add_body(
        doc,
        "To operationalize these six research questions into measurable governance metrics, Table 1.1 maps each analytical dimension to its primary KPIs and intended managerial decision use case."
    )
    kpi_fw_rows = [
        ["Growth & Velocity", "Total Sales, YoY Growth %, YTD (Jan–May) Growth %", "Tracks top-line trajectory while correcting for partial-year 2005 data."],
        ["Order Economics", "Unique Orders, AOV, Avg Line-Item Sales, Units/Order", "Measures basket depth and wholesale purchasing efficiency."],
        ["Portfolio & Market", "Product Line Share %, Territory Share %, Country AOV", "Guides merchandising focus and regional sales resource allocation."],
        ["Operational Health", "Fulfillment Rate %, Non-Shipped Revenue ($), Cancelled/Disputed Count", "Quantifies revenue leakage and fulfillment bottlenecks."],
        ["Data Integrity", "Price-Capped Line Share %, Sales Reconciliation Gap ($)", "Monitors ERP pricing-cap distortions and master-data quality."],
    ]
    add_styled_table(
        doc,
        ["BI Dimension", "Core Metrics", "Managerial Purpose"],
        kpi_fw_rows,
        col_widths=[1.4, 2.3, 2.8],
        caption="Table 1.1: Managerial KPI Framework by Business Intelligence Dimension",
    )

    doc.add_page_break()

    # =======================================================================
    # SECTION 2: DATA COLLECTION AND PREPARATION (TASK 2)
    # =======================================================================
    add_heading_1(doc, "2. Data Collection and Preparation (Task 2)")
    add_heading_2(doc, "2.1 Source Dataset Architecture and Ingestion")
    add_body(
        doc,
        "The raw source file (sales_data_sample.csv) comprises 2,823 line-item records and 25 attributes, falling squarely within the project brief's 1,000–5,000 record guideline. Inspection of byte-level character encoding revealed that the file uses Windows-1252 (CP1252) encoding rather than UTF-8 due to European customer and address characters. Reading the file explicitly with encoding='windows-1252' prevented character decoding failures and preserved international account names and addresses intact. After cleansing and enrichment, the BI-ready dataset was exported to cleaned_sales_data.csv in universal UTF-8 encoding with 32 columns (+7 derived analytical and audit fields) and zero remaining null values."
    )

    add_heading_2(doc, "2.2 Missing Value Audit and the 'NA' Territory Parsing Trap")
    add_body(
        doc,
        "A critical discovery during initial profiling was a classic ETL parsing trap in the TERRITORY column. Under standard pandas/CSV ingestion defaults, the two-letter string 'NA'—used in the source system to denote North America—is automatically coerced into a missing value (NaN). Naive ingestion therefore reported 1,074 missing territory records (38.04% of the dataset), exclusively belonging to the United States (1,004 rows) and Canada (70 rows). By overriding default NA parsing (keep_default_na=False, na_values=['']) and explicitly standardizing 'NA' to 'North America', all 1,074 regional records were preserved and future-proofed against re-misclassification in Power BI, Tableau, or Excel."
    )
    add_body(
        doc,
        "True missing values were confined strictly to optional or country-specific address attributes: ADDRESSLINE2 (2,521 missing; 89.30%), STATE (1,486 missing; 52.64%, largely non-US/Canadian European markets without state subdivisions), and POSTALCODE (76 missing; 2.69%, all located in the USA). Because none of these fields impair financial aggregation, dropping rows would have destroyed valid revenue history. Instead, transparent categorical placeholders ('Not Provided', 'Not Applicable / Unknown', and 'Unknown') were imputed, as documented in Table 2.1."
    )

    mv_rows = [
        ["TERRITORY (Raw 'NA')", "1,074 (False Null)", "0 (True Null)", "Standardized 'NA' -> 'North America' (1,004 USA + 70 Canada)"],
        ["ADDRESSLINE2", "2,521 (89.30%)", "2,521 (89.30%)", "Imputed with 'Not Provided' (optional secondary street line)"],
        ["STATE", "1,486 (52.64%)", "1,486 (52.64%)", "Imputed with 'Not Applicable / Unknown' (mostly EMEA regions)"],
        ["POSTALCODE", "76 (2.69%)", "76 (2.69%)", "Imputed with 'Unknown' (all 76 records belong to USA)"],
        ["All Other 21 Columns", "0 (0.00%)", "0 (0.00%)", "100% complete; no imputation required"],
    ]
    add_styled_table(
        doc,
        ["Column", "Default Parser Nulls", "True Missing Count", "Data Preparation Action Taken"],
        mv_rows,
        col_widths=[1.45, 1.25, 1.25, 2.55],
        caption="Table 2.1: Missing Value Audit and Remediation Evidence",
    )

    add_heading_2(doc, "2.3 Data Type Standardization, Date Integrity, and Duplicate Audit")
    add_body(
        doc,
        "Every column was audited for structural integrity, formatting consistency, and relational uniqueness. In the raw file, ORDERDATE was stored as a text string in 'M/D/YYYY H:MM' format (e.g., '2/24/2003 0:00'). All 2,823 timestamps were verified to occur at midnight (00:00), parsed cleanly into datetime64 objects with zero parse errors, and exported in ISO-8601 format ('YYYY-MM-DD') for seamless BI time-intelligence modeling. Cross-validation between parsed ORDERDATE values and the pre-computed YEAR_ID, MONTH_ID, and QTR_ID columns confirmed 100% alignment (0 mismatches). Duplicate testing verified 0 exact duplicate rows and 0 duplicate composite keys on (ORDERNUMBER, ORDERLINENUMBER), confirming strict line-item granularity. Table 2.2 summarizes all structural quality checks performed."
    )

    audit_rows = [
        ["ORDERDATE Parsing", "String ('M/D/YYYY H:MM')", "ISO Date ('YYYY-MM-DD')", "0 invalid dates; all timestamps at 00:00"],
        ["Calendar Cross-Check", "ORDERDATE vs YEAR/MONTH/QTR", "100% Consistent", "0 mismatches across all 2,823 records"],
        ["Exact Row Duplicates", "Full 25-column check", "0 Duplicates", "No records dropped"],
        ["Composite Key Uniqueness", "(ORDERNUMBER, ORDERLINENUMBER)", "0 Duplicates", "100% unique line-item grain verified"],
        ["Numeric Domain Bounds", "QTY, PRICEEACH, SALES, MSRP", "0 Values <= 0", "All commercial quantities and prices positive"],
        ["Geographic Anomaly Flag", "TERRITORY vs COUNTRY", "Flagged for Review", "Singapore split across APAC (36) & Japan (43); Philippines (26) in Japan"],
    ]
    add_styled_table(
        doc,
        ["Quality Audit Check", "Scope / Raw State", "Verified Result", "Analyst Disposition"],
        audit_rows,
        col_widths=[1.55, 1.6, 1.25, 2.1],
        caption="Table 2.2: Data Type Standardization, Calendar Consistency, and Duplicate Audit",
    )

    add_heading_2(doc, "2.4 Revenue Reconciliation Audit: QUANTITYORDERED × PRICEEACH vs. SALES")
    add_body(
        doc,
        f"A central Task 2 requirement is reconciling computed line revenue (QUANTITYORDERED × PRICEEACH) against reported SALES. Audit results revealed a highly systematic pricing artifact in the source dataset: exactly {dq['exact_match_rows']:,} records ({dq['exact_match_pct']:.2f}%) match to the cent (maximum rounding difference $0.0000), and every single one of those rows has PRICEEACH < $100.00. Conversely, exactly {dq['discrepancy_rows']:,} records ({dq['discrepancy_pct']:.2f}%) exhibit a discrepancy where SALES strictly exceeds QUANTITYORDERED × PRICEEACH—and every single one of these 1,304 records has PRICEEACH capped at exactly $100.00."
    )
    add_body(
        doc,
        f"Across the 1,304 price-capped rows, the discrepancy ranges from ${dq['capped_diff_min']:,.2f} to ${dq['capped_diff_max']:,.2f} per line item (mean ${dq['capped_diff_mean']:,.2f}), summing to a total revenue gap of ${dq['total_discrepancy_usd']:,.2f}—equivalent to {dq['total_discrepancy_pct_of_sales']:.2f}% of total corporate sales. Overwriting SALES with QUANTITYORDERED × PRICEEACH would have artificially erased $1.74M of legitimate wholesale revenue. Instead, original SALES was retained as the authoritative revenue measure, and four transparent audit columns (CALCULATED_SALES, SALES_DIFF, EFFECTIVE_UNIT_PRICE = SALES / QUANTITYORDERED, and IS_PRICEEACH_CAPPED) plus three time-intelligence labels (ORDER_YEAR_MONTH, ORDER_MONTH_NAME, ORDER_QUARTER_LABEL) were appended to cleaned_sales_data.csv, as summarized in Table 2.3."
    )

    recon_rows = [
        ["Uncapped Records (PRICEEACH < $100)", f"{dq['exact_match_rows']:,}", f"{dq['exact_match_pct']:.2f}%", "$0.00", "Exact match between SALES and QTY × PRICEEACH"],
        ["Capped Records (PRICEEACH = $100)", f"{dq['discrepancy_rows']:,}", f"{dq['discrepancy_pct']:.2f}%", f"${dq['total_discrepancy_usd']:,.2f}", "PRICEEACH capped at $100; SALES reflects true uncapped price"],
        ["Total Dataset", "2,823", "100.00%", f"${dq['total_discrepancy_usd']:,.2f}", "Authoritative SALES preserved; EFFECTIVE_UNIT_PRICE engineered"],
    ]
    add_styled_table(
        doc,
        ["Reconciliation Segment", "Row Count", "Share (%)", "Total Gap (USD)", "Analytical Conclusion"],
        recon_rows,
        col_widths=[1.8, 0.8, 0.75, 1.05, 2.1],
        right_align_cols={1, 2, 3},
        caption="Table 2.3: Line-Level Revenue Reconciliation Evidence (SALES vs. QTY × PRICEEACH)",
    )

    add_callout(
        doc,
        "Data Governance Note",
        "An additional master-data anomaly was logged during Task 2: Singapore transactions are split across both APAC (36 rows) and Japan (43 rows), while Philippines (26 rows) is grouped under the Japan territory. Original sales-territory assignments were preserved to avoid altering organizational reporting boundaries without stakeholder sign-off, and this inconsistency is escalated in Section 5 for CRM/ERP remediation."
    )

    doc.add_page_break()

    # =======================================================================
    # SECTION 3: DESCRIPTIVE DATA ANALYSIS & VISUAL FINDINGS (TASK 3)
    # =======================================================================
    add_heading_1(doc, "3. Descriptive Data Analysis and Visual Findings (Task 3)")
    add_body(
        doc,
        "This section presents a comprehensive descriptive analysis of cleaned_sales_data.csv, directly answering all six managerial research questions through statistical aggregations and eight publication-grade (300 DPI) corporate visualizations generated in Python."
    )

    # 3.1 Annual & YTD
    add_heading_2(doc, "3.1 Annual Sales Performance and Apples-to-Apples YTD Growth")
    add_figure(
        doc,
        "01_annual_sales_and_yoy_trend.png",
        "Figure 1: Annual Revenue Performance (2003–2005) and Apples-to-Apples January–May YTD Comparison."
    )
    add_body(
        doc,
        f"As illustrated in Figure 1, full-year corporate revenue expanded robustly by +34.32% YoY, rising from ${ann[0]['total_sales']:,.2f} across {ann[0]['unique_orders']} orders in 2003 to ${ann[1]['total_sales']:,.2f} across {ann[1]['unique_orders']} orders in 2004. Importantly, this expansion was volume-led rather than price-led: order volume increased by +38.46% (from 104 to 144 orders), while AOV remained resilient around $32,807 (compared to $33,817 in 2003). A naive reading of the left panel might mistakenly interpret 2005 revenue (${ann[2]['total_sales']:,.2f}, -62.08% vs. full-year 2004) as a commercial collapse. However, because the 2005 extract terminates on May 31, the right panel isolates January–May YTD performance across all three years. On an apples-to-apples basis, YTD revenue surged +56.46% from 2003 (${ytd[0]['ytd_sales']:,.0f}) to 2004 (${ytd[1]['ytd_sales']:,.0f}) and accelerated a further +36.41% to ${ytd[2]['ytd_sales']:,.0f} in 2005 (59 orders vs. 43 in 2004). Table 3.1 details the exact full-year and YTD metrics."
    )

    ann_table_rows = [
        [str(r["YEAR_ID"]), f"{r['months_covered']} Months", f"${r['total_sales']:,.2f}", f"{r['unique_orders']:,}", f"${r['aov']:,.2f}", f"${y['ytd_sales']:,.2f}", "Baseline" if y["ytd_yoy_growth_pct"] is None else f"+{y['ytd_yoy_growth_pct']:.2f}%"]
        for r, y in zip(ann, ytd)
    ]
    add_styled_table(
        doc,
        ["Year", "Coverage", "Recorded Sales", "Orders", "AOV", "Jan–May YTD", "YTD YoY %"],
        ann_table_rows,
        col_widths=[0.6, 0.85, 1.2, 0.65, 0.95, 1.2, 1.05],
        right_align_cols={2, 3, 4, 5, 6},
        caption="Table 3.1: Annual Revenue, Order Volume, AOV, and Apples-to-Apples YTD Growth (2003–2005)",
    )

    # 3.2 Monthly Seasonality
    add_heading_2(doc, "3.2 Monthly Revenue Trajectory and Q4 Seasonality")
    add_body(
        doc,
        "While annual aggregates confirm strong multi-year expansion, monthly time-series profiling is essential for operational capacity planning, inventory pre-positioning, and working-capital management."
    )
    add_figure(
        doc,
        "02_monthly_sales_seasonality.png",
        "Figure 2: Monthly Sales Seasonality and Year-over-Year Comparison (2003–2005)."
    )
    add_body(
        doc,
        "Figure 2 reveals one of the most actionable operational patterns in the dataset: extreme fourth-quarter seasonality peaking sharply in October and November. In both complete calendar years, monthly revenue remains relatively steady between January and September (averaging $150K–$200K/month in 2003 and $205K–$460K/month in 2004) before surging dramatically in October ($568K in 2003; $553K in 2004) and hitting an annual peak in November ($1.03M in 2003; $1.09M in 2004)—more than three times the typical off-peak monthly run rate. This reflects pre-holiday wholesale restocking by B2B retail and specialty gift distributors. Notably, 2005 monthly sales outperformed both 2003 and 2004 in every single observed month from January through May, with May 2005 reaching $457.9K (+67.5% above May 2004), signaling that Q4 2005 warehouse, supplier, and credit capacity will face unprecedented load."
    )

    # 3.3 Product Lines
    add_heading_2(doc, "3.3 Product Line Portfolio Performance")
    add_figure(
        doc,
        "03_product_line_performance.png",
        "Figure 3: Product Line Revenue Contribution (%) and Average Line-Item Revenue."
    )
    add_body(
        doc,
        f"Portfolio revenue is heavily skewed toward automotive collectibles. Classic Cars is the undisputed flagship category, generating ${prods[0]['total_sales']:,.2f} ({prods[0]['sales_share_pct']:.1f}% of total revenue) across {prods[0]['line_items']:,} line items, while also commanding the highest average line-item ticket at ${prods[0]['avg_line_sales']:,.0f}. Vintage Cars ranks second at ${prods[1]['total_sales']:,.2f} ({prods[1]['sales_share_pct']:.1f}%). Together, these two car categories account for 58.1% of global revenue. A second tier—comprising Motorcycles ($1.17M, 11.6%), Trucks and Buses ($1.13M, 11.2%; second-highest average line value at $3,747), and Planes ($975.0K, 9.7%)—provides healthy mid-tier diversification. At the tail end, Ships ($714.4K, 7.1%) and especially Trains ($226.2K, 2.3%; lowest average ticket at $2,938 across just 77 line items) contribute minimal scale. Table 3.2 provides the complete statistical breakdown across all seven product lines."
    )

    pl_rows = [
        [p["PRODUCTLINE"], f"${p['total_sales']:,.2f}", f"{p['sales_share_pct']:.1f}%", f"{p['line_items']:,}", f"{p['units_sold']:,}", f"${p['avg_line_sales']:,.2f}"]
        for p in prods
    ]
    add_styled_table(
        doc,
        ["Product Line", "Total Sales", "Share", "Lines", "Units Sold", "Avg Line Sales"],
        pl_rows,
        col_widths=[1.5, 1.25, 0.75, 0.7, 1.0, 1.3],
        right_align_cols={1, 2, 3, 4, 5},
        caption="Table 3.2: Product Line Revenue, Volume, and Average Line-Item Value",
    )

    # 3.4 Countries & Territories
    add_heading_2(doc, "3.4 Geographic Performance: Top 10 Countries and Regional Territories")
    add_body(
        doc,
        "Evaluating geographic performance at both the national and territorial levels uncovers where commercial scale is concentrated and whether regional revenue gaps stem from pricing differences or customer acquisition volume."
    )
    add_figure(
        doc,
        "04_top_countries_performance.png",
        "Figure 4: Top 10 Countries by Total Sales Revenue, Global Share, and Order Volume."
    )
    add_body(
        doc,
        f"Geographic revenue exhibits pronounced market concentration. As shown in Figure 4, the United States dominates single-country sales at ${ctrys[0]['total_sales']:,.2f} ({ctrys[0]['sales_share_pct']:.1f}% of global revenue across 112 orders)—nearly three times larger than second-ranked Spain (${ctrys[1]['total_sales']:,.2f}, {ctrys[1]['sales_share_pct']:.1f}%, 36 orders) and third-ranked France (${ctrys[2]['total_sales']:,.2f}, {ctrys[2]['sales_share_pct']:.1f}%, 37 orders). Australia ($630.6K, 6.3%) and the UK ($478.9K, 4.8%) round out the top five. Collectively, the top 10 countries generate 85.8% of total global revenue, while the remaining nine markets (including Germany, Austria, Belgium, Switzerland, and Ireland) contribute only 14.2%, indicating substantial untapped European penetration potential in major economies such as Germany ($220.5K, 2.2%)."
    )

    add_figure(
        doc,
        "05_territory_performance.png",
        "Figure 5: Regional (Territory) Revenue Distribution and Average Order Value (AOV) Benchmarking."
    )
    add_body(
        doc,
        f"Aggregating country sales to regional territories (Figure 5) highlights a pivotal managerial distinction: while the USA is the largest individual country, EMEA is the largest commercial territory overall, generating ${terrs[0]['total_sales']:,.2f} ({terrs[0]['sales_share_pct']:.1f}% share across 151 orders and 13 countries), ahead of North America at ${terrs[1]['total_sales']:,.2f} ({terrs[1]['sales_share_pct']:.1f}% across 119 orders). APAC ($746.1K, 7.4%) and Japan ($455.2K, 4.5%) remain nascent growth regions totaling just 12.0% combined. Remarkably, the right panel reveals that Average Order Value is virtually uniform across all four territories—clustering tightly around the global benchmark of $32,680 (EMEA $32,975; Japan $32,512; APAC $32,440; North America $32,370). This proves that regional revenue disparities are driven by customer acquisition and order frequency rather than weaker basket sizes in Asia-Pacific."
    )

    # 3.5 Deal Size
    add_heading_2(doc, "3.5 Deal Size Segmentation and Ticket Economics")
    add_figure(
        doc,
        "06_deal_size_distribution.png",
        "Figure 6: Deal Size Distribution Comparing Revenue Share, Line-Item Volume Share, and Average Ticket Size."
    )
    add_body(
        doc,
        f"Figure 6 contrasts transaction volume against revenue productivity across the three deal-size tiers. Medium deals form the commercial backbone of the company, representing {deals[1]['volume_share_pct']:.1f}% of line items (1,384 lines) and delivering {deals[1]['sales_share_pct']:.1f}% of total revenue (${deals[1]['total_sales']:,.2f}, average ${deals[1]['avg_line_sales']:,.0f}). Small deals account for {deals[0]['volume_share_pct']:.1f}% of operational line-item volume (1,282 lines) yet generate only {deals[0]['sales_share_pct']:.1f}% of revenue (${deals[0]['total_sales']:,.2f}, average ${deals[0]['avg_line_sales']:,.0f}), creating disproportionate pick-pack-ship administrative overhead per dollar earned. Conversely, Large deals represent only {deals[2]['volume_share_pct']:.1f}% of line items (157 lines) but yield {deals[2]['sales_share_pct']:.1f}% of revenue (${deals[2]['total_sales']:,.2f}) with an average ticket of ${deals[2]['avg_line_sales']:,.0f}—over 4× higher than Small deals. Introducing volume-tiered pricing incentives to migrate Small orders into Medium thresholds represents a high-leverage margin opportunity."
    )

    # 3.6 Order Status
    add_heading_2(doc, "3.6 Order Fulfillment Health and Non-Shipped Revenue Risk")
    add_figure(
        doc,
        "07_order_status_analysis.png",
        "Figure 7: Order Fulfillment Mix (Shipped vs. Non-Shipped) and Non-Shipped Revenue Risk Breakdown."
    )
    add_body(
        doc,
        f"Operational fulfillment performance (Figure 7) is generally solid, with {stats[0]['sales_share_pct']:.2f}% of total revenue (${stats[0]['total_sales']:,.2f} across 286 unique orders) successfully shipped. However, ${kpis['non_shipped_revenue_usd']:,.2f} (7.39% of total revenue across 21 unique orders) sits outside completed shipment status. Within this non-shipped exposure, Cancelled orders represent the largest direct revenue loss at $194,487.48 (4 orders; 1.94% of total sales), followed closely by On Hold orders at $178,979.19 (4 orders; 1.78%), which are typically linked to credit-limit breaches or stockouts. Resolved ($150.7K, 4 orders) and In Process ($144.7K, 6 orders) represent recoverable pipeline revenue, while Disputed orders ($72.2K, 3 orders) pose acute customer-satisfaction and bad-debt risk. Notably, the average value of a non-shipped order ($35,292) exceeds the global AOV ($32,680), underscoring that operational friction disproportionately impacts high-value orders."
    )

    # 3.7 Top Customers
    add_heading_2(doc, "3.7 Key Account Concentration and Customer Portfolio Risk")
    add_figure(
        doc,
        "08_top_customers_pareto.png",
        "Figure 8: Top 10 Key Accounts by Total Revenue and Portfolio Concentration Metrics."
    )
    add_body(
        doc,
        f"Customer-level analysis (Figure 8) reveals a stark two-tier Pareto structure among the company's 92 active B2B accounts. Two mega-distributors tower above the entire customer base: Euro Shopping Channel in Spain (${custs[0]['total_sales']:,.2f}, {custs[0]['sales_share_pct']:.1f}% of global sales across 26 orders) and Mini Gifts Distributors Ltd. in the USA (${custs[1]['total_sales']:,.2f}, {custs[1]['sales_share_pct']:.1f}% across 17 orders). Together, these two buyers account for 15.62% of total corporate revenue—and Euro Shopping Channel alone explains roughly 75% of Spain's entire national revenue. The next eight customers (ranks 3–10, including Australian Collectors Co., Muscle Machine Inc., and La Rochelle Gifts) each contribute between $154K and $201K (1.5%–2.0% each), bringing Top 10 account concentration to {kpis['top_10_customers_revenue_share_pct']:.1f}% and Top 20 concentration to {kpis['top_20_customers_revenue_share_pct']:.1f}%. Losing either of the top two accounts would immediately erase 6.5%–9.1% of global revenue, making dedicated Key Account Management (KAM) and mid-tier account expansion urgent strategic priorities."
    )

    doc.add_page_break()

    # =======================================================================
    # SECTION 4: BI DASHBOARD DEVELOPMENT (TASK 4)
    # =======================================================================
    add_heading_1(doc, "4. Interactive BI Dashboard Architecture (Task 4)")
    add_body(
        doc,
        "To operationalize these empirical findings for recurring managerial review, a three-page interactive BI dashboard was architected and implemented in two complementary formats: (1) a live, interactive Python/Streamlit web application (app.py) powered by transparent Plotly visualizations, a top floating navigation bar, and a unified Filters popover, and (2) a step-by-step enterprise deployment blueprint (BI_Setup_Guide.md) providing 15 standardized Power BI DAX measures, equivalent Tableau Calculated Fields, synchronized slicer specifications, and exact visual drag-and-drop mappings for .pbix / .twbx submission."
    )
    add_body(
        doc,
        "Table 4.1 outlines the functional blueprint of all three dashboard pages, detailing the executive KPI cards, interactive visual components, and specific managerial decisions supported by each view."
    )

    dash_rows = [
        [
            "Page 1:\nExecutive Overview",
            "Total Revenue, Unique Orders, Avg Order Value, Total Units Sold, Active Customers",
            "Monthly Seasonality Line Chart; Full-Year vs. YTD (Jan–May) Toggle Bar Chart; Product Line Horizontal Bar; Quarterly Trajectory Chart",
            "Enables C-suite monitoring of top-line momentum, Q4 seasonality, and partial-year 2005 comparability."
        ],
        [
            "Page 2:\nRegional & Customer Analysis",
            "Leading Territory, Leading Country, Top Key Account, Top 10 Concentration %",
            "Territory Revenue & AOV Benchmark; Top 10 Countries Bar; Top 12 Key Accounts by Territory; Territory × Product Line Heatmap; Searchable Account Directory",
            "Supports regional directors in identifying underpenetrated geographies and managing key-account concentration."
        ],
        [
            "Page 3:\nOrder Operations",
            "Fulfillment Rate %, Non-Shipped Exposure, Cancelled/Disputed Orders, Price-Capped Lines %",
            "Order Status Risk Breakdown (Toggle: Risk Focus vs. All); Deal Size Revenue vs. Volume Chart; SALES vs. Capped QTY×PRICE Audit Chart; Actionable Watchlist Table",
            "Equips operations and finance teams to recover $741.1K in non-shipped orders and audit ERP pricing caps."
        ],
    ]
    add_styled_table(
        doc,
        ["Dashboard Page", "Executive KPI Cards", "Interactive Visual Components", "Managerial Decision Support"],
        dash_rows,
        col_widths=[1.2, 1.5, 2.0, 1.8],
        caption="Table 4.1: Three-Page Interactive BI Dashboard Architecture Blueprint",
    )

    add_body(
        doc,
        "All three pages share six synchronized global filters (Year, Quarter, Territory, Product Line, Deal Size, and Order Status) plus one-click filtered CSV export, allowing executives to slice any metric—for example, isolating Classic Cars in EMEA during Q4 2004 or inspecting On Hold orders in North America—in real time. Consistent visual hierarchy, high-contrast typography, centered legends, and uncluttered single-column card layouts minimize cognitive load in accordance with modern BI dashboard design principles (Few, 2013)."
    )

    doc.add_page_break()

    # =======================================================================
    # SECTION 5: FINDINGS & STRATEGIC RECOMMENDATIONS (TASK 5)
    # =======================================================================
    add_heading_1(doc, "5. Managerial Insights and Strategic Recommendations (Task 5)")
    add_body(
        doc,
        "Synthesizing the empirical evidence from Tasks 2 through 4 yields six prioritized, actionable strategic recommendations designed to accelerate profitable growth, mitigate concentration and fulfillment risks, and strengthen enterprise data governance."
    )

    add_bullet(
        doc,
        "Recommendation 1 — Implement Proactive Q4 Peak-Season Capacity & Inventory Planning: ",
        "Because October–November sales surge more than 3× above off-peak levels (exceeding $1.09M in November 2004) and 2005 YTD volume is tracking +36.41% higher, supply chain leadership should lock in supplier allocations for Classic and Vintage Cars by July, pre-position safety stock in EMEA and US distribution hubs by early September, and introduce early-bird Q3 pre-order incentives (e.g., 2%–3% discount for August commitments) to smooth peak warehouse bottlenecks."
    )
    add_bullet(
        doc,
        "Recommendation 2 — Establish a Formal Key Account Management (KAM) & Concentration De-Risking Program: ",
        "With Euro Shopping Channel (9.1%) and Mini Gifts Distributors Ltd. (6.5%) representing 15.6% of total revenue, executive sponsors should institute quarterly business reviews (QBRs), dedicated fulfillment SLAs, and multi-year volume rebates to safeguard retention. Simultaneously, sales teams should target the mid-tier cohort (ranks 3–20, currently averaging $140K–$200K) and underpenetrated European markets such as Germany ($220.5K) to broaden the revenue base."
    )
    add_bullet(
        doc,
        "Recommendation 3 — Launch a Structured Non-Shipped Revenue Recovery Workflow: ",
        "Management should deploy the Page 3 Actionable Watchlist in weekly Order-to-Cash (O2C) stand-ups to resolve the $741.1K in non-shipped orders—prioritizing the $179.0K in On Hold orders (credit pre-approval automation), $72.2K in Disputed orders (root-cause billing/damage resolution), and $194.5K in Cancelled orders (post-mortem analysis of stockout vs. lead-time cancellations). Recovering even 50% of hold, disputed, and in-process friction unlocks roughly $200K in near-term cash flow."
    )
    add_bullet(
        doc,
        "Recommendation 4 — Optimize Product Portfolio via Core-Line Scaling and Tail Bundling: ",
        "Double down on high-velocity, high-ticket Classic Cars ($4,053 avg line) and Trucks and Buses ($3,747 avg line) through curated seasonal collections. For underperforming Trains (2.3% revenue share, $2,938 avg line) and Ships (7.1%), conduct SKU-level margin reviews and test cross-category collector bundles paired with Vintage Cars rather than carrying slow-moving standalone inventory."
    )
    add_bullet(
        doc,
        "Recommendation 5 — Drive Small-to-Medium Deal Size Migration: ",
        "Small deals consume 45.4% of line-item fulfillment effort while contributing only 26.3% of revenue. Introducing minimum order value (MOV) thresholds for free freight and tiered quantity discounts (e.g., 5% off line items exceeding $3,500) will nudge Small-tier buyers into the high-efficiency Medium tier ($4,398 avg) and lift overall AOV."
    )
    add_bullet(
        doc,
        "Recommendation 6 — Remediate ERP Pricing Caps and Geographic Master-Data Governance: ",
        "IT and Finance must eliminate the legacy $100.00 unit-price ceiling in the PRICEEACH field (which distorted 46.2% of records by $1.74M), enforce an unambiguous region code ('NAM' or 'North America' instead of 'NA') to prevent ETL null-parsing errors, and reconcile APAC vs. Japan territory boundaries for Singapore and the Philippines."
    )

    add_body(
        doc,
        "Table 5.1 translates these six recommendations into an executive implementation roadmap assigning functional ownership, execution horizons, and measurable target outcomes."
    )
    roadmap_rows = [
        ["1. Q4 Peak Readiness", "Supply Chain & Sales", "Short-Term (Q2–Q3)", "Prevent stockouts; smooth Oct–Nov surge (+36% YTD load)"],
        ["2. KAM & Mid-Tier Growth", "Commercial / Sales", "Immediate – Ongoing", "Protect 15.6% top-2 share; grow Germany & ranks 3–20"],
        ["3. O2C Risk Recovery", "Operations & Finance", "Immediate (30 Days)", "Recover >50% of $396K On Hold / In Process / Disputed"],
        ["4. Portfolio Optimization", "Merchandising", "Medium-Term (6 Mos)", "Expand Classic Cars; bundle or rationalize Trains SKUs"],
        ["5. Deal-Size Migration", "Pricing & Sales", "Medium-Term (3–6 Mos)", "Shift Small-tier volume into Medium tier; boost AOV >$35K"],
        ["6. ERP Data Governance", "IT & BI Team", "Immediate (60 Days)", "Remove $100 PRICEEACH cap; fix 'NA' & APAC/Japan codes"],
    ]
    add_styled_table(
        doc,
        ["Strategic Initiative", "Owner", "Horizon", "Target Business Impact"],
        roadmap_rows,
        col_widths=[1.55, 1.25, 1.25, 2.45],
        caption="Table 5.1: Prioritized Strategic Action Roadmap for Senior Management",
    )

    doc.add_page_break()

    # =======================================================================
    # SECTION 6: CONCLUSION, LIMITATIONS & REFERENCES (TASK 6)
    # =======================================================================
    add_heading_1(doc, "6. Conclusion, Limitations, and Presentation Readiness (Task 6)")
    add_body(
        doc,
        "This project demonstrates how disciplined Business Intelligence transforms a raw, error-prone transactional CSV into a reliable decision-support ecosystem. By uncovering and remediating the 'NA' territory parsing trap and the $100 PRICEEACH ceiling during data preparation, the analysis safeguarded $1.74M in revenue accuracy and 38.4% of geographic attribution. Across the 2003–2005 observation window, the business exhibits strong commercial vitality (+34.32% full-year 2004 growth and +36.41% apples-to-apples YTD 2005 growth), remarkably consistent regional AOV (~$32.7K), and a high 92.61% fulfillment rate—tempered by heavy Q4 seasonality, 58.1% product concentration in Classic and Vintage Cars, 15.6% revenue dependence on two key accounts, and $741.1K in non-shipped orders."
    )
    add_body(
        doc,
        "Three methodological limitations should be considered by management when interpreting these results: (1) 2005 data terminates on May 31, preventing full-year 2005 confirmation until Q3–Q4 actuals are ingested; (2) the dataset captures gross top-line SALES and MSRP but omits Cost of Goods Sold (COGS), freight, and discount rates, meaning net margin and profitability analysis could not be performed; and (3) because PRICEEACH is capped at $100.00, future price-elasticity modeling must rely on the engineered EFFECTIVE_UNIT_PRICE column until ERP pricing exports are remediated."
    )
    add_body(
        doc,
        "In full alignment with Task 6 deliverables, all analytical outputs—cleaned_sales_data.csv, cleaning_summary.txt, analysis_results.json, eight 300 DPI corporate charts, the live three-page Streamlit BI application (app.py), and the Power BI/Tableau implementation guide (BI_Setup_Guide.md)—are fully synchronized to support a cohesive 10–12 slide executive management presentation."
    )

    # =======================================================================
    # REFERENCES
    # =======================================================================
    add_heading_1(doc, "References")
    refs = [
        "Few, S. (2013). Information Dashboard Design: Displaying Data for At-a-Glance Monitoring (2nd ed.). Analytics Press.",
        "Kimball, R., & Ross, M. (2013). The Data Warehouse Toolkit: The Definitive Guide to Dimensional Modeling (3rd ed.). Wiley.",
        "Kyanyoga / IBM Sample Sales Data. (2019). Sample Sales Data (sales_data_sample.csv) [Dataset]. Kaggle. https://www.kaggle.com/datasets/kyanyoga/sample-sales-data",
        "Sharda, R., Delen, D., & Turban, E. (2020). Analytics, Data Science, & Artificial Intelligence: Systems for Decision Support (11th ed.). Pearson Education.",
    ]
    for ref in refs:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.35)
        p.paragraph_format.first_line_indent = Inches(-0.35)
        p.paragraph_format.space_after = Pt(6)
        r = p.add_run(ref)
        r.font.name = "Calibri"
        r.font.size = Pt(9.8)
        r.font.color.rgb = TEXT_RGB

    doc.save(str(OUTPUT_DOCX))

    # Word count verification
    para_words = sum(len(p.text.split()) for p in doc.paragraphs)
    table_words = sum(
        len(cell.text.split())
        for t in doc.tables
        for row in t.rows
        for cell in row.cells
    )
    total_words = para_words + table_words
    print(f"Saved: {OUTPUT_DOCX.name}")
    print(f"Narrative paragraph words : {para_words:,}")
    print(f"Table & callout words     : {table_words:,}")
    print(f"Total document words      : {total_words:,}")
    print(f"Tables included           : {len(doc.tables)}")
    print(f"Charts embedded           : 8")


if __name__ == "__main__":
    build_report()
