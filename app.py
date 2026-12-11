"""
Business Intelligence for Managerial Decision-Making
iOS 27 Liquid Glass · Frosted Lavender Mesh Edition (Plotly + Streamlit)

Pages (Top Floating Glass Navigation):
  1. Executive Overview
  2. Regional & Customer Analysis
  3. Order Operations

Data Source: cleaned_sales_data.csv
Run: streamlit run app.py
"""

from html import escape
from pathlib import Path

import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

# ---------------------------------------------------------------------------
# Page Config (No Sidebar)
# ---------------------------------------------------------------------------
st.set_page_config(
    page_title="Sales BI · Frosted Lavender Glass",
    page_icon="◆",
    layout="wide",
    initial_sidebar_state="collapsed",
)

# Theme Palette (Frosted Lavender + Light iOS 27 Liquid Glass)
THEME = {
    "ink": "#22113B",          # Deep dark purple / indigo (primary text)
    "muted": "#553D7A",        # Soft dark lilac (secondary labels)
    "deep_purple": "#4C1D95",
    "violet": "#7C3AED",
    "lavender": "#9F67FF",
    "orchid": "#C084FC",
    "plum": "#2E1065",
    "grid": "rgba(76, 29, 149, 0.10)",
    "axis_line": "rgba(76, 29, 149, 0.18)",
}

# ---------------------------------------------------------------------------
# Master CSS: Frosted Lavender Mesh Gradient + Light iOS 27 Liquid Glass
# ---------------------------------------------------------------------------
st.markdown(
    """
    <style>
        /* Typography */
        html, body, [class*="css"], .stApp, button, input, select, textarea {
            font-family: -apple-system, BlinkMacSystemFont, 'SF Pro Display', 'Inter', sans-serif !important;
        }

        /* Hide Default Streamlit Chrome & Sidebar Completely (Top Floating Nav + Popover Filters) */
        #MainMenu, footer, header[data-testid="stHeader"],
        [data-testid="stToolbar"], [data-testid="stDecoration"],
        [data-testid="stStatusWidget"], [data-testid="stSidebar"],
        [data-testid="collapsedControl"], [data-testid="stSidebarCollapsedControl"] {
            display: none !important;
            visibility: hidden !important;
        }

        /* Popover Filters Trigger Pill Button (Matches Top Floating Nav Pills) */
        [data-testid="stPopover"] button,
        button[data-testid="stPopoverButton"] {
            background: rgba(255, 255, 255, 0.75) !important;
            color: #22113B !important;
            border: 1px solid rgba(255, 255, 255, 0.88) !important;
            border-radius: 999px !important;
            font-weight: 600 !important;
            font-size: 0.92rem !important;
            padding: 0.52rem 1.1rem !important;
            backdrop-filter: blur(16px) !important;
            box-shadow: 0 4px 14px rgba(90, 45, 140, 0.12) !important;
            transition: all 0.2s ease !important;
        }
        [data-testid="stPopover"] button p,
        button[data-testid="stPopoverButton"] p {
            color: #22113B !important;
            font-weight: 600 !important;
        }
        [data-testid="stPopover"] button:hover,
        button[data-testid="stPopoverButton"]:hover {
            background: rgba(255, 255, 255, 0.94) !important;
            border-color: rgba(124, 58, 237, 0.35) !important;
            transform: translateY(-1px);
        }

        /* Popover Floating Lavender Glass Sheet */
        [data-testid="stPopoverBody"] {
            background: rgba(248, 244, 255, 0.92) !important;
            backdrop-filter: blur(24px) saturate(150%) !important;
            -webkit-backdrop-filter: blur(24px) saturate(150%) !important;
            border-radius: 20px !important;
            border: 1px solid rgba(124, 58, 237, 0.24) !important;
            box-shadow: 0 16px 42px rgba(90, 45, 140, 0.20) !important;
            padding: 1.1rem 1.2rem !important;
            min-width: 340px !important;
        }
        [data-testid="stPopoverBody"] label,
        [data-testid="stPopoverBody"] p,
        [data-testid="stPopoverBody"] h3,
        [data-testid="stPopoverBody"] h4 {
            color: #22113B !important;
        }

        /* Frosted Lavender Mesh Gradient Background */
        [data-testid="stAppViewContainer"] {
            background-color: #C9A9EA !important;
            background-image:
                radial-gradient(ellipse 56% 54% at 4% 6%, #9862C8 0%, #AA78D6 36%, transparent 72%),
                radial-gradient(ellipse 58% 56% at 95% 94%, #9862C8 0%, #AB79D8 38%, transparent 74%),
                radial-gradient(ellipse 54% 50% at 96% 5%, #F1ECFA 0%, #E7DCF7 38%, transparent 72%),
                radial-gradient(ellipse 54% 50% at 5% 96%, #F1ECFA 0%, #E6DAF6 36%, transparent 70%),
                radial-gradient(ellipse 62% 58% at 50% 50%, #B88EE0 0%, transparent 75%),
                linear-gradient(135deg, #9862C8 0%, #B88EE0 50%, #F1ECFA 100%) !important;
            background-attachment: fixed !important;
            background-size: cover !important;
            position: relative;
        }

        /* Subtle Frosted Glass Micro-Grain Texture */
        [data-testid="stAppViewContainer"]::before {
            content: "";
            position: fixed;
            inset: 0;
            pointer-events: none;
            z-index: 0;
            opacity: 0.04;
            mix-blend-mode: soft-light;
            background-image: url("data:image/svg+xml,%3Csvg viewBox='0 0 220 220' xmlns='http://www.w3.org/2000/svg'%3E%3Cfilter id='n'%3E%3CfeTurbulence type='fractalNoise' baseFrequency='0.85' numOctaves='3' stitchTiles='stitch'/%3E%3C/filter%3E%3Crect width='100%25' height='100%25' filter='url(%23n)'/%3E%3C/svg%3E");
        }

        [data-testid="stMain"] {
            background: transparent !important;
            position: relative;
            z-index: 1;
        }

        .block-container {
            padding-top: 1.75rem !important;
            padding-bottom: 3.5rem !important;
            padding-left: 2.4rem !important;
            padding-right: 2.4rem !important;
            max-width: 1500px !important;
        }

        /* Generous Vertical Breathing Room Between Main Rows & Sections */
        [data-testid="stMainBlockContainer"] > div > [data-testid="stVerticalBlock"] {
            gap: 28px !important;
        }
        [data-testid="stHorizontalBlock"] {
            margin-bottom: 28px !important;
        }

        /* High-Contrast Default Text Colors */
        h1, h2, h3, h4, p, span, label, div {
            color: #22113B;
        }

        /* Light iOS 27 Liquid Glass Card Container (via st.container(border=True)) */
        [data-testid="stVerticalBlockBorderWrapper"] {
            background: linear-gradient(
                145deg,
                rgba(255, 255, 255, 0.56) 0%,
                rgba(255, 255, 255, 0.38) 100%
            ) !important;
            backdrop-filter: blur(24px) saturate(150%) !important;
            -webkit-backdrop-filter: blur(24px) saturate(150%) !important;
            border-radius: 24px !important;
            border: 1px solid rgba(255, 255, 255, 0.65) !important;
            box-shadow:
                0 8px 32px rgba(90, 45, 140, 0.12),
                inset 0 1px 0 rgba(255, 255, 255, 0.85) !important;
            padding: 24px 28px !important;
            margin-bottom: 28px !important;
        }
        [data-testid="stVerticalBlockBorderWrapper"] [data-testid="stHorizontalBlock"] {
            margin-bottom: 0 !important;
        }

        /* Floating Glass Navigation Pill Buttons */
        div.stButton > button {
            border-radius: 999px !important;
            font-weight: 600 !important;
            font-size: 0.92rem !important;
            letter-spacing: -0.01em !important;
            padding: 0.55rem 1.15rem !important;
            transition: all 0.22s cubic-bezier(0.22, 1, 0.36, 1) !important;
        }

        /* Active Tab Pill (Pure White Glass + Deep Purple Ink) */
        div.stButton > button[kind="primary"] {
            background: linear-gradient(
                180deg,
                rgba(255, 255, 255, 0.96) 0%,
                rgba(246, 241, 255, 0.92) 100%
            ) !important;
            color: #22113B !important;
            border: 1px solid rgba(255, 255, 255, 0.95) !important;
            box-shadow:
                0 4px 16px rgba(90, 45, 140, 0.16),
                inset 0 1px 0 rgba(255, 255, 255, 1) !important;
        }
        div.stButton > button[kind="primary"] p {
            color: #22113B !important;
            font-weight: 700 !important;
        }

        /* Inactive Tab Pill */
        div.stButton > button[kind="secondary"] {
            background: rgba(255, 255, 255, 0.28) !important;
            color: #3A2260 !important;
            border: 1px solid rgba(255, 255, 255, 0.52) !important;
            backdrop-filter: blur(12px) !important;
        }
        div.stButton > button[kind="secondary"] p {
            color: #3A2260 !important;
        }
        div.stButton > button[kind="secondary"]:hover {
            background: rgba(255, 255, 255, 0.58) !important;
            border-color: rgba(255, 255, 255, 0.85) !important;
            transform: translateY(-1px);
        }

        /* Glass Download Button */
        div.stDownloadButton > button {
            background: rgba(255, 255, 255, 0.62) !important;
            color: #22113B !important;
            border: 1px solid rgba(255, 255, 255, 0.80) !important;
            border-radius: 999px !important;
            font-weight: 600 !important;
            backdrop-filter: blur(16px) !important;
            box-shadow: 0 4px 14px rgba(90, 45, 140, 0.10) !important;
        }
        div.stDownloadButton > button:hover {
            background: rgba(255, 255, 255, 0.88) !important;
        }

        /* Multiselect & Text Inputs — Permanent Frosted White-Lavender Override */
        [data-testid="stPopoverBody"] [data-baseweb="select"] > div,
        [data-baseweb="select"] > div,
        [data-baseweb="base-input"],
        [data-baseweb="input"] > div {
            background: rgba(255, 255, 255, 0.85) !important;
            background-color: rgba(255, 255, 255, 0.85) !important;
            border: 1px solid rgba(124, 58, 237, 0.25) !important;
            border-radius: 14px !important;
            color: #22113B !important;
            backdrop-filter: blur(16px) !important;
            box-shadow: 0 2px 10px rgba(90, 45, 140, 0.06) !important;
        }
        [data-testid="stSidebar"] [data-baseweb="select"] > div:hover,
        [data-baseweb="select"] > div:hover,
        [data-baseweb="base-input"]:hover {
            border-color: rgba(124, 58, 237, 0.55) !important;
            background: rgba(255, 255, 255, 0.90) !important;
        }
        [data-baseweb="select"] input,
        [data-baseweb="base-input"] input,
        [data-baseweb="input"] input {
            color: #22113B !important;
            background: transparent !important;
        }
        [data-baseweb="select"] input::placeholder,
        [data-baseweb="base-input"] input::placeholder,
        [data-baseweb="input"] input::placeholder {
            color: #553D7A !important;
        }
        [data-baseweb="select"] svg {
            fill: #553D7A !important;
            color: #553D7A !important;
        }

        /* Frosted Lavender Dropdown Popover & Menu */
        [data-baseweb="popover"],
        [data-baseweb="popover"] > div,
        [role="listbox"],
        ul[data-baseweb="menu"] {
            background: #FAF7FF !important;
            background-color: #FAF7FF !important;
            color: #22113B !important;
            border: 1px solid rgba(124, 58, 237, 0.24) !important;
            border-radius: 16px !important;
            box-shadow: 0 12px 32px rgba(90, 45, 140, 0.18) !important;
        }
        [role="listbox"] li,
        li[role="option"],
        li[role="option"] div,
        li[role="option"] span {
            color: #22113B !important;
            background-color: transparent !important;
        }
        li[role="option"]:hover,
        li[role="option"][aria-selected="true"] {
            background-color: rgba(124, 58, 237, 0.14) !important;
        }
        li[role="option"]:hover span,
        li[role="option"][aria-selected="true"] span {
            color: #4C1D95 !important;
            font-weight: 600 !important;
        }

        /* Radio Toggle Styling — Centered inside Single-Column Cards */
        [data-testid="stRadio"] > div {
            align-items: center !important;
            justify-content: center !important;
        }
        div[role="radiogroup"] {
            gap: 0.6rem !important;
            justify-content: center !important;
            margin-bottom: 0.5rem !important;
        }
        div[role="radiogroup"] label {
            background: rgba(255, 255, 255, 0.55) !important;
            border: 1px solid rgba(255, 255, 255, 0.78) !important;
            border-radius: 999px !important;
            padding: 0.35rem 1.0rem !important;
        }

        /* Glass Expander */
        [data-testid="stExpander"] {
            background: rgba(255, 255, 255, 0.36) !important;
            border: 1px solid rgba(255, 255, 255, 0.62) !important;
            border-radius: 18px !important;
            backdrop-filter: blur(18px) !important;
        }
        [data-testid="stExpander"] summary {
            color: #22113B !important;
            font-weight: 600 !important;
        }

        /* Custom Light iOS 27 KPI Glass Cards */
        .glass-kpi {
            background: linear-gradient(
                145deg,
                rgba(255, 255, 255, 0.58) 0%,
                rgba(255, 255, 255, 0.40) 100%
            );
            backdrop-filter: blur(24px) saturate(150%);
            -webkit-backdrop-filter: blur(24px) saturate(150%);
            border-radius: 24px;
            border: 1px solid rgba(255, 255, 255, 0.68);
            box-shadow:
                0 8px 32px rgba(90, 45, 140, 0.12),
                inset 0 1px 0 rgba(255, 255, 255, 0.88);
            padding: 1.1rem 1.25rem;
            min-height: 126px;
            display: flex;
            flex-direction: column;
            justify-content: space-between;
            transition: transform 0.2s ease, box-shadow 0.2s ease;
        }
        .glass-kpi:hover {
            transform: translateY(-2px);
            box-shadow: 0 12px 36px rgba(90, 45, 140, 0.18);
        }
        .glass-kpi-label {
            font-size: 0.76rem;
            font-weight: 700;
            letter-spacing: 0.045em;
            text-transform: uppercase;
            color: #553D7A;
        }
        .glass-kpi-value {
            font-size: 1.78rem;
            font-weight: 700;
            letter-spacing: -0.025em;
            color: #22113B;
            line-height: 1.15;
            margin: 0.35rem 0;
        }
        .glass-badge {
            display: inline-block;
            width: fit-content;
            padding: 0.22rem 0.65rem;
            border-radius: 999px;
            font-size: 0.75rem;
            font-weight: 600;
            backdrop-filter: blur(10px);
        }
        .badge-pos {
            background: rgba(16, 185, 129, 0.16);
            border: 1px solid rgba(16, 185, 129, 0.34);
            color: #065F46;
        }
        .badge-neu {
            background: rgba(124, 58, 237, 0.12);
            border: 1px solid rgba(124, 58, 237, 0.24);
            color: #4C1D95;
        }
        .badge-warn {
            background: rgba(217, 119, 6, 0.15);
            border: 1px solid rgba(217, 119, 6, 0.34);
            color: #92400E;
        }
        .badge-risk {
            background: rgba(225, 29, 72, 0.14);
            border: 1px solid rgba(225, 29, 72, 0.32);
            color: #9F1239;
        }

        /* Section & Chart Titles — Centered & Balanced for Single-Column Editorial Layout */
        .chart-title {
            font-size: 1.30rem;
            font-weight: 700;
            color: #22113B;
            letter-spacing: -0.02em;
            text-align: center;
            margin-bottom: 0.25rem;
        }
        .chart-subtitle {
            font-size: 0.90rem;
            color: #553D7A;
            text-align: center;
            margin-bottom: 0.90rem;
        }

        /* Executive Glass Callout Banner */
        .glass-banner {
            background: linear-gradient(
                120deg,
                rgba(255, 255, 255, 0.56) 0%,
                rgba(241, 236, 250, 0.44) 100%
            );
            backdrop-filter: blur(24px) saturate(150%);
            border-radius: 20px;
            border: 1px solid rgba(255, 255, 255, 0.72);
            box-shadow: 0 8px 28px rgba(90, 45, 140, 0.10);
            padding: 18px 26px;
            margin: 0 auto 28px auto;
            max-width: 1000px;
            text-align: center;
            font-size: 0.94rem;
            line-height: 1.58;
            color: #22113B;
        }
        .glass-banner strong {
            color: #4C1D95;
        }

        /* Top Floating Navigation Bar — Compact Equal Padding & Perfect Vertical Alignment */
        [data-testid="stVerticalBlockBorderWrapper"]:has(.nav-brand) {
            padding: 12px 24px !important;
            border-radius: 999px !important;
        }
        [data-testid="stVerticalBlockBorderWrapper"]:has(.nav-brand) [data-testid="stHorizontalBlock"] {
            align-items: center !important;
            margin-bottom: 0 !important;
        }
        [data-testid="stVerticalBlockBorderWrapper"]:has(.nav-brand) [data-testid="stElementContainer"],
        [data-testid="stVerticalBlockBorderWrapper"]:has(.nav-brand) [data-testid="stMarkdownContainer"],
        [data-testid="stVerticalBlockBorderWrapper"]:has(.nav-brand) [data-testid="stMarkdownContainer"] p {
            margin-bottom: 0 !important;
            padding-bottom: 0 !important;
        }
        .nav-brand {
            font-size: 1.52rem;
            font-weight: 700;
            color: #22113B;
            letter-spacing: -0.025em;
            line-height: 1.1;
            margin: 0;
            padding: 0;
            display: flex;
            align-items: center;
            white-space: nowrap;
        }

        /* Frosted White-Lavender Glass HTML Data Tables */
        .glass-table-wrap {
            max-height: 440px;
            overflow-y: auto;
            border-radius: 18px;
            border: 1px solid rgba(255, 255, 255, 0.68);
            background: rgba(255, 255, 255, 0.46);
            backdrop-filter: blur(20px);
            box-shadow: inset 0 1px 0 rgba(255, 255, 255, 0.85);
            margin-top: 10px;
        }
        table.glass-table {
            width: 100%;
            border-collapse: collapse;
            font-size: 0.90rem;
            color: #22113B;
        }
        table.glass-table thead th {
            position: sticky;
            top: 0;
            z-index: 2;
            background: rgba(241, 236, 250, 0.95);
            backdrop-filter: blur(16px);
            color: #4C1D95;
            font-weight: 700;
            text-transform: uppercase;
            font-size: 0.76rem;
            letter-spacing: 0.045em;
            padding: 0.85rem 1.05rem;
            text-align: left;
            border-bottom: 1px solid rgba(76, 29, 149, 0.16);
        }
        table.glass-table thead th.num,
        table.glass-table tbody td.num {
            text-align: right;
            font-variant-numeric: tabular-nums;
        }
        table.glass-table tbody td {
            padding: 0.68rem 0.95rem;
            border-bottom: 1px solid rgba(76, 29, 149, 0.08);
            color: #22113B;
        }
        table.glass-table tbody tr {
            transition: background 0.16s ease;
        }
        table.glass-table tbody tr:hover {
            background: rgba(159, 103, 255, 0.16);
        }
        .status-pill {
            display: inline-block;
            padding: 0.18rem 0.62rem;
            border-radius: 999px;
            font-size: 0.74rem;
            font-weight: 600;
            background: rgba(124, 58, 237, 0.12);
            border: 1px solid rgba(124, 58, 237, 0.25);
            color: #4C1D95;
        }
        .st-cancelled { background: rgba(225, 29, 72, 0.14); border-color: rgba(225, 29, 72, 0.34); color: #9F1239; }
        .st-onhold    { background: rgba(217, 119, 6, 0.15); border-color: rgba(217, 119, 6, 0.34); color: #92400E; }
        .st-disputed  { background: rgba(76, 29, 149, 0.16); border-color: rgba(76, 29, 149, 0.35); color: #2E1065; }
        .st-resolved  { background: rgba(16, 185, 129, 0.15); border-color: rgba(16, 185, 129, 0.34); color: #065F46; }
        .st-inprocess { background: rgba(124, 58, 237, 0.14); border-color: rgba(124, 58, 237, 0.30); color: #4C1D95; }

        /* Highest-Priority Portal-Safe Override for Multiselect Tags */
        html body [data-baseweb="tag"],
        html body [data-baseweb="popover"] [data-baseweb="tag"],
        html body [data-testid="stPopoverBody"] [data-baseweb="tag"],
        html body [data-testid="stMultiSelect"] [data-baseweb="tag"] {
            background: #DDD0F8 !important;
            background-color: #DDD0F8 !important;
            border: 1px solid #C4B0F0 !important;
            color: #2E1065 !important;
            border-radius: 8px !important;
            box-shadow: none !important;
        }
        html body [data-baseweb="tag"] *,
        html body [data-baseweb="tag"] span,
        html body [data-baseweb="tag"] svg,
        html body [data-baseweb="tag"] path {
            color: #2E1065 !important;
            fill: #2E1065 !important;
        }
    </style>
    """,
    unsafe_allow_html=True,
)


# ---------------------------------------------------------------------------
# Data Loading & Formatting Helpers
# ---------------------------------------------------------------------------
DATA_PATH = Path(__file__).resolve().parent / "cleaned_sales_data.csv"


@st.cache_data
def load_data() -> pd.DataFrame:
    df = pd.read_csv(DATA_PATH, encoding="utf-8", parse_dates=["ORDERDATE"])
    df["YEAR_STR"] = df["YEAR_ID"].astype(str)
    df["QTR_LABEL"] = "Q" + df["QTR_ID"].astype(str)
    return df


def fmt_currency(val: float) -> str:
    if abs(val) >= 1_000_000:
        return f"${val / 1_000_000:,.2f}M"
    if abs(val) >= 1_000:
        return f"${val / 1_000:,.1f}K"
    return f"${val:,.0f}"


def kpi_card(label: str, value: str, badge_text: str, badge_kind: str = "neu") -> str:
    return f"""
    <div class="glass-kpi">
        <div class="glass-kpi-label">{escape(label)}</div>
        <div class="glass-kpi-value">{escape(value)}</div>
        <div class="glass-badge badge-{badge_kind}">{escape(badge_text)}</div>
    </div>
    """


def style_plotly(fig: go.Figure, height: int = 440, show_legend: bool = True) -> go.Figure:
    """Apply transparent light-lavender iOS 27 Liquid Glass styling with centered top legends."""
    fig.update_layout(
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        height=height,
        margin=dict(l=16, r=20, t=34 if show_legend else 16, b=14),
        font=dict(
            family="-apple-system, BlinkMacSystemFont, 'SF Pro Display', 'Inter', sans-serif",
            color=THEME["ink"],
            size=13.5,
        ),
        showlegend=show_legend,
        legend=dict(
            orientation="h",
            yanchor="bottom",
            y=1.03,
            xanchor="center",
            x=0.5,
            bgcolor="rgba(0,0,0,0)",
            font=dict(color=THEME["ink"], size=13),
            title_text="",
        ),
        hoverlabel=dict(
            bgcolor="rgba(255, 255, 255, 0.96)",
            bordercolor="rgba(124, 58, 237, 0.35)",
            font=dict(color=THEME["ink"], size=13),
        ),
    )
    fig.update_xaxes(
        showgrid=False,
        zeroline=False,
        linecolor=THEME["axis_line"],
        tickfont=dict(color=THEME["ink"], size=13),
        title_font=dict(color=THEME["ink"], size=13.5),
    )
    fig.update_yaxes(
        showgrid=True,
        gridcolor=THEME["grid"],
        zeroline=False,
        linecolor=THEME["axis_line"],
        tickfont=dict(color=THEME["ink"], size=13),
        title_font=dict(color=THEME["ink"], size=13.5),
    )
    return fig


def centered_slot():
    """Return a centered single-column slot (1:10:1) for balanced wide-screen cards."""
    _, center, _ = st.columns([1, 10, 1])
    return center


def render_glass_table(df_tbl: pd.DataFrame, num_cols: set[str] | None = None, status_col: str | None = None) -> None:
    """Render a frosted white-lavender glass HTML table with lilac hover glow."""
    num_cols = num_cols or set()
    headers_html = "".join(
        f'<th class="{"num" if col in num_cols else ""}">{escape(str(col))}</th>'
        for col in df_tbl.columns
    )
    status_class_map = {
        "Cancelled": "st-cancelled",
        "On Hold": "st-onhold",
        "Disputed": "st-disputed",
        "Resolved": "st-resolved",
        "In Process": "st-inprocess",
    }
    rows_html = []
    for _, row in df_tbl.iterrows():
        cells = []
        for col in df_tbl.columns:
            val = str(row[col])
            cls = "num" if col in num_cols else ""
            if status_col and col == status_col:
                sc = status_class_map.get(val, "")
                cell_content = f'<span class="status-pill {sc}">{escape(val)}</span>'
            else:
                cell_content = escape(val)
            cells.append(f'<td class="{cls}">{cell_content}</td>')
        rows_html.append(f"<tr>{''.join(cells)}</tr>")

    html = f"""
    <div class="glass-table-wrap">
        <table class="glass-table">
            <thead><tr>{headers_html}</tr></thead>
            <tbody>{''.join(rows_html)}</tbody>
        </table>
    </div>
    """
    st.markdown(html, unsafe_allow_html=True)


# ---------------------------------------------------------------------------
# Load Data & Initialize Page State
# ---------------------------------------------------------------------------
df_raw = load_data()

PAGES = [
    "Executive Overview",
    "Regional & Customer Analysis",
    "Order Operations",
]
if "active_page" not in st.session_state:
    st.session_state["active_page"] = PAGES[0]


# ---------------------------------------------------------------------------
# TOP FLOATING iOS 27 LIQUID GLASS NAVIGATION BAR + FLOATING FILTERS POPOVER
# ---------------------------------------------------------------------------
years_avail = sorted(df_raw["YEAR_ID"].unique().tolist())
qtrs_avail = ["Q1", "Q2", "Q3", "Q4"]
territories_avail = sorted(df_raw["TERRITORY"].unique().tolist())
products_avail = sorted(df_raw["PRODUCTLINE"].unique().tolist())
deals_avail = ["Small", "Medium", "Large"]
statuses_avail = sorted(df_raw["STATUS"].unique().tolist())

with st.container(border=True):
    nav_brand, _, nav_b1, nav_b2, nav_b3, _, nav_flt = st.columns(
        [1.15, 0.30, 1.15, 1.55, 1.05, 0.30, 1.15],
        vertical_alignment="center",
    )
    with nav_brand:
        st.markdown('<div class="nav-brand">◆ Sales BI</div>', unsafe_allow_html=True)
    with nav_b1:
        if st.button(
            "Executive Overview",
            key="nav_exec",
            type="primary" if st.session_state["active_page"] == PAGES[0] else "secondary",
            width="stretch",
        ):
            st.session_state["active_page"] = PAGES[0]
            st.rerun()
    with nav_b2:
        if st.button(
            "Regional & Customer Analysis",
            key="nav_reg",
            type="primary" if st.session_state["active_page"] == PAGES[1] else "secondary",
            width="stretch",
        ):
            st.session_state["active_page"] = PAGES[1]
            st.rerun()
    with nav_b3:
        if st.button(
            "Order Operations",
            key="nav_ops",
            type="primary" if st.session_state["active_page"] == PAGES[2] else "secondary",
            width="stretch",
        ):
            st.session_state["active_page"] = PAGES[2]
            st.rerun()
    with nav_flt:
        with st.popover("Filters", width="stretch"):
            st.markdown("#### Global Dashboard Filters")
            sel_years = st.multiselect("Year", options=years_avail, default=years_avail)
            sel_qtrs = st.multiselect("Quarter", options=qtrs_avail, default=qtrs_avail)
            sel_territories = st.multiselect("Territory", options=territories_avail, default=territories_avail)
            sel_products = st.multiselect("Product Line", options=products_avail, default=products_avail)
            sel_deals = st.multiselect("Deal Size", options=deals_avail, default=deals_avail)
            sel_statuses = st.multiselect("Order Status", options=statuses_avail, default=statuses_avail)
            st.divider()
            scope_slot = st.empty()
            export_slot = st.empty()

# Apply global filters
df = df_raw[
    df_raw["YEAR_ID"].isin(sel_years)
    & df_raw["QTR_LABEL"].isin(sel_qtrs)
    & df_raw["TERRITORY"].isin(sel_territories)
    & df_raw["PRODUCTLINE"].isin(sel_products)
    & df_raw["DEALSIZE"].isin(sel_deals)
    & df_raw["STATUS"].isin(sel_statuses)
].copy()

with scope_slot:
    if not df.empty:
        st.caption(
            f"**Active Scope:** {len(df):,} rows · {df['ORDERNUMBER'].nunique():,} orders "
            f"({df['ORDERDATE'].min().strftime('%Y-%m-%d')} → {df['ORDERDATE'].max().strftime('%Y-%m-%d')})"
        )
    else:
        st.caption("**Active Scope:** 0 rows")

with export_slot:
    st.download_button(
        label=f"Export Filtered CSV ({len(df):,} rows)",
        data=df.to_csv(index=False).encode("utf-8"),
        file_name="filtered_sales_data.csv",
        mime="text/csv",
        width="stretch",
    )

if df.empty:
    st.markdown(
        '<div class="glass-banner"><strong>No Matching Records:</strong> Click <strong>Filters</strong> in the top bar to broaden your selections.</div>',
        unsafe_allow_html=True,
    )
    st.stop()


# Shared KPI Metrics
total_sales = float(df["SALES"].sum())
unique_orders = int(df["ORDERNUMBER"].nunique())
aov = total_sales / unique_orders if unique_orders else 0.0
total_units = int(df["QUANTITYORDERED"].sum())
unique_customers = int(df["CUSTOMERNAME"].nunique())
avg_lines_per_order = len(df) / unique_orders if unique_orders else 0.0
shipped_sales = float(df.loc[df["STATUS"] == "Shipped", "SALES"].sum())
shipped_pct = (shipped_sales / total_sales * 100) if total_sales else 0.0

page = st.session_state["active_page"]


# ===========================================================================
# PAGE 1: EXECUTIVE OVERVIEW
# ===========================================================================
if page == "Executive Overview":
    k1, k2, k3, k4, k5 = st.columns(5, gap="medium")
    k1.markdown(kpi_card("Total Revenue", fmt_currency(total_sales), f"Exact: ${total_sales:,.0f}", "pos"), unsafe_allow_html=True)
    k2.markdown(kpi_card("Unique Orders", f"{unique_orders:,}", f"{avg_lines_per_order:.1f} lines / order", "neu"), unsafe_allow_html=True)
    k3.markdown(kpi_card("Avg Order Value", f"${aov:,.0f}", f"Line avg: ${total_sales / len(df):,.0f}", "neu"), unsafe_allow_html=True)
    k4.markdown(kpi_card("Total Units Sold", f"{total_units:,}", f"{total_units / unique_orders:,.0f} units / order", "neu"), unsafe_allow_html=True)
    k5.markdown(kpi_card("Active Customers", f"{unique_customers:,}", f"Shipped: {shipped_pct:.1f}%", "pos"), unsafe_allow_html=True)

    if 2005 in sel_years:
        st.markdown(
            """
            <div class="glass-banner">
                <strong>Partial-Year Advisory (2005):</strong> The 2005 extract covers <strong>January–May</strong> (5 months).
                Switch to <em>YTD (Jan–May)</em> in the right-hand card to verify the sustained <strong>+36.4% YoY</strong> expansion.
            </div>
            """,
            unsafe_allow_html=True,
        )

    # Card 1: Monthly Revenue Seasonality
    with centered_slot():
        with st.container(border=True):
            st.markdown('<div class="chart-title">Monthly Revenue Seasonality (2003–2005)</div>', unsafe_allow_html=True)
            st.markdown('<div class="chart-subtitle">Highlighting October–November pre-holiday wholesale peak</div>', unsafe_allow_html=True)

            month_order = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
            monthly = (
                df.groupby(["YEAR_STR", "MONTH_ID", "ORDER_MONTH_NAME"], as_index=False)
                .agg(SALES=("SALES", "sum"), ORDERS=("ORDERNUMBER", "nunique"), UNITS=("QUANTITYORDERED", "sum"))
                .sort_values(["YEAR_STR", "MONTH_ID"])
            )
            year_colors = {"2003": THEME["orchid"], "2004": THEME["deep_purple"], "2005": THEME["violet"]}
            fig_m = go.Figure()
            for yr in sorted(monthly["YEAR_STR"].unique()):
                sub = monthly[monthly["YEAR_STR"] == yr]
                fig_m.add_trace(
                    go.Scatter(
                        x=sub["ORDER_MONTH_NAME"],
                        y=sub["SALES"],
                        mode="lines+markers",
                        name=yr,
                        line=dict(color=year_colors.get(yr, THEME["plum"]), width=3.2 if yr != "2003" else 2.4, dash="dot" if yr == "2003" else "solid"),
                        marker=dict(size=8, line=dict(width=1.5, color="#FFFFFF")),
                        customdata=sub[["ORDERS", "UNITS"]],
                        hovertemplate="<b>%{x} " + yr + "</b><br>Revenue: $%{y:,.0f}<br>Orders: %{customdata[0]:,}<br>Units: %{customdata[1]:,}<extra></extra>",
                    )
                )
            fig_m.update_xaxes(categoryorder="array", categoryarray=month_order)
            fig_m.update_yaxes(tickprefix="$", tickformat=",.0f")
            style_plotly(fig_m, height=440)
            st.plotly_chart(fig_m, width="stretch", config={"displayModeBar": False})

    # Card 2: Annual vs. Apples-to-Apples YTD
    with centered_slot():
        with st.container(border=True):
            st.markdown('<div class="chart-title">Annual vs. Apples-to-Apples YTD</div>', unsafe_allow_html=True)
            st.markdown('<div class="chart-subtitle">Toggle between full recorded years and January–May YTD comparability</div>', unsafe_allow_html=True)
            mode = st.radio(
                "Mode",
                ["Full Recorded Year", "YTD (Jan–May)"],
                horizontal=True,
                label_visibility="collapsed",
            )
            if mode == "Full Recorded Year":
                ann_df = df.groupby("YEAR_STR", as_index=False).agg(SALES=("SALES", "sum"), ORDERS=("ORDERNUMBER", "nunique"))
            else:
                ann_df = df[df["MONTH_ID"] <= 5].groupby("YEAR_STR", as_index=False).agg(SALES=("SALES", "sum"), ORDERS=("ORDERNUMBER", "nunique"))

            fig_ann = go.Figure(
                go.Bar(
                    x=ann_df["YEAR_STR"],
                    y=ann_df["SALES"],
                    width=0.45,
                    marker=dict(
                        color=[THEME["lavender"], THEME["deep_purple"], THEME["violet"]][: len(ann_df)],
                        line=dict(color="rgba(255,255,255,0.65)", width=1),
                        cornerradius=12,
                    ),
                    text=[fmt_currency(v) for v in ann_df["SALES"]],
                    textposition="outside",
                    textfont=dict(color=THEME["ink"], size=13, weight="bold"),
                    customdata=ann_df[["ORDERS"]],
                    hovertemplate="<b>%{x}</b><br>Revenue: $%{y:,.0f}<br>Orders: %{customdata[0]:,}<extra></extra>",
                )
            )
            fig_ann.update_xaxes(type="category")
            fig_ann.update_yaxes(tickprefix="$", tickformat=",.0f", range=[0, ann_df["SALES"].max() * 1.22 if len(ann_df) else 1])
            style_plotly(fig_ann, height=430, show_legend=False)
            st.plotly_chart(fig_ann, width="stretch", config={"displayModeBar": False})

    # Card 3: Product Line Revenue Contribution
    with centered_slot():
        with st.container(border=True):
            st.markdown('<div class="chart-title">Product Line Revenue Contribution</div>', unsafe_allow_html=True)
            st.markdown('<div class="chart-subtitle">Sorted by total sales revenue & portfolio share</div>', unsafe_allow_html=True)

            pl_df = (
                df.groupby("PRODUCTLINE", as_index=False)
                .agg(SALES=("SALES", "sum"), UNITS=("QUANTITYORDERED", "sum"), AVG_LINE=("SALES", "mean"))
                .sort_values("SALES", ascending=True)
            )
            pl_df["SHARE"] = pl_df["SALES"] / total_sales * 100
            bar_cols = [
                THEME["deep_purple"] if i == len(pl_df) - 1
                else THEME["violet"] if i >= len(pl_df) - 3
                else THEME["lavender"]
                for i in range(len(pl_df))
            ]

            fig_pl = go.Figure(
                go.Bar(
                    y=pl_df["PRODUCTLINE"],
                    x=pl_df["SALES"],
                    orientation="h",
                    marker=dict(color=bar_cols, cornerradius=10),
                    text=[f"{fmt_currency(v)} ({s:.1f}%)" for v, s in zip(pl_df["SALES"], pl_df["SHARE"])],
                    textposition="outside",
                    textfont=dict(color=THEME["ink"], size=12.5),
                    customdata=pl_df[["UNITS", "AVG_LINE"]],
                    hovertemplate="<b>%{y}</b><br>Revenue: $%{x:,.0f}<br>Units: %{customdata[0]:,}<br>Avg Line: $%{customdata[1]:,.0f}<extra></extra>",
                )
            )
            fig_pl.update_xaxes(tickprefix="$", tickformat=",.0f", showgrid=True, gridcolor=THEME["grid"], range=[0, pl_df["SALES"].max() * 1.25])
            fig_pl.update_yaxes(showgrid=False)
            style_plotly(fig_pl, height=440, show_legend=False)
            st.plotly_chart(fig_pl, width="stretch", config={"displayModeBar": False})

    # Card 4: Quarterly Revenue Trajectory
    with centered_slot():
        with st.container(border=True):
            st.markdown('<div class="chart-title">Quarterly Revenue Trajectory</div>', unsafe_allow_html=True)
            st.markdown('<div class="chart-subtitle">Chronological quarter-by-quarter revenue momentum</div>', unsafe_allow_html=True)

            qtr_df = (
                df.groupby(["YEAR_ID", "QTR_ID", "ORDER_QUARTER_LABEL"], as_index=False)
                .agg(SALES=("SALES", "sum"), ORDERS=("ORDERNUMBER", "nunique"))
                .sort_values(["YEAR_ID", "QTR_ID"])
            )
            fig_q = go.Figure(
                go.Bar(
                    x=qtr_df["ORDER_QUARTER_LABEL"],
                    y=qtr_df["SALES"],
                    marker=dict(
                        color=[THEME["deep_purple"] if "Q4" in lbl else THEME["lavender"] for lbl in qtr_df["ORDER_QUARTER_LABEL"]],
                        cornerradius=10,
                    ),
                    text=[fmt_currency(v) for v in qtr_df["SALES"]],
                    textposition="outside",
                    textfont=dict(color=THEME["ink"], size=12),
                    customdata=qtr_df[["ORDERS"]],
                    hovertemplate="<b>%{x}</b><br>Revenue: $%{y:,.0f}<br>Orders: %{customdata[0]:,}<extra></extra>",
                )
            )
            fig_q.update_xaxes(type="category")
            fig_q.update_yaxes(tickprefix="$", tickformat=",.0f", range=[0, qtr_df["SALES"].max() * 1.18 if len(qtr_df) else 1])
            style_plotly(fig_q, height=440, show_legend=False)
            st.plotly_chart(fig_q, width="stretch", config={"displayModeBar": False})

    top_pl = pl_df.iloc[-1]
    peak_m = monthly.sort_values("SALES", ascending=False).iloc[0]
    st.markdown(
        f"""
        <div class="glass-banner">
            <strong>Executive Signal:</strong> <strong>{escape(top_pl['PRODUCTLINE'])}</strong> leads portfolio revenue at
            <strong>{fmt_currency(top_pl['SALES'])}</strong> (<strong>{top_pl['SHARE']:.1f}%</strong> share).
            Peak monthly revenue occurred in <strong>{escape(peak_m['ORDER_MONTH_NAME'])} {escape(peak_m['YEAR_STR'])}</strong>
            at <strong>{fmt_currency(peak_m['SALES'])}</strong> across <strong>{int(peak_m['ORDERS'])}</strong> orders.
        </div>
        """,
        unsafe_allow_html=True,
    )


# ===========================================================================
# PAGE 2: REGIONAL & CUSTOMER ANALYSIS
# ===========================================================================
elif page == "Regional & Customer Analysis":
    terr_df = (
        df.groupby("TERRITORY", as_index=False)
        .agg(SALES=("SALES", "sum"), ORDERS=("ORDERNUMBER", "nunique"), CUSTOMERS=("CUSTOMERNAME", "nunique"))
        .sort_values("SALES", ascending=False)
    )
    terr_df["SHARE"] = terr_df["SALES"] / total_sales * 100
    terr_df["AOV"] = terr_df["SALES"] / terr_df["ORDERS"]

    ctry_df = (
        df.groupby("COUNTRY", as_index=False)
        .agg(SALES=("SALES", "sum"), ORDERS=("ORDERNUMBER", "nunique"), CUSTOMERS=("CUSTOMERNAME", "nunique"))
        .sort_values("SALES", ascending=False)
    )
    ctry_df["SHARE"] = ctry_df["SALES"] / total_sales * 100
    ctry_df["AOV"] = ctry_df["SALES"] / ctry_df["ORDERS"]

    cust_df = (
        df.groupby(["CUSTOMERNAME", "COUNTRY", "TERRITORY"], as_index=False)
        .agg(SALES=("SALES", "sum"), ORDERS=("ORDERNUMBER", "nunique"), UNITS=("QUANTITYORDERED", "sum"))
        .sort_values("SALES", ascending=False)
    )
    cust_df["SHARE"] = cust_df["SALES"] / total_sales * 100
    cust_df["AOV"] = cust_df["SALES"] / cust_df["ORDERS"]
    top10_share = cust_df.head(10)["SHARE"].sum()

    rk1, rk2, rk3, rk4 = st.columns(4, gap="medium")
    rk1.markdown(kpi_card("Leading Territory", terr_df.iloc[0]["TERRITORY"], f"{fmt_currency(terr_df.iloc[0]['SALES'])} ({terr_df.iloc[0]['SHARE']:.1f}%)", "pos"), unsafe_allow_html=True)
    rk2.markdown(kpi_card("Leading Country", ctry_df.iloc[0]["COUNTRY"], f"{fmt_currency(ctry_df.iloc[0]['SALES'])} ({ctry_df.iloc[0]['SHARE']:.1f}%)", "neu"), unsafe_allow_html=True)
    rk3.markdown(kpi_card("Top Key Account", cust_df.iloc[0]["CUSTOMERNAME"][:20], f"{fmt_currency(cust_df.iloc[0]['SALES'])} · {int(cust_df.iloc[0]['ORDERS'])} orders", "warn"), unsafe_allow_html=True)
    rk4.markdown(kpi_card("Top 10 Concentration", f"{top10_share:.1f}%", f"Across {len(cust_df)} active accounts", "neu"), unsafe_allow_html=True)

    # Card 1: Territory Revenue & AOV Benchmark
    with centered_slot():
        with st.container(border=True):
            st.markdown('<div class="chart-title">Territory Revenue & AOV Benchmark</div>', unsafe_allow_html=True)
            st.markdown('<div class="chart-subtitle">Bars show total revenue; markers show regional Average Order Value (right axis)</div>', unsafe_allow_html=True)

            fig_t = go.Figure()
            fig_t.add_trace(
                go.Bar(
                    x=terr_df["TERRITORY"],
                    y=terr_df["SALES"],
                    width=0.45,
                    name="Revenue",
                    marker=dict(color=[THEME["deep_purple"], THEME["violet"], THEME["lavender"], THEME["orchid"]][: len(terr_df)], cornerradius=12),
                    text=[fmt_currency(v) for v in terr_df["SALES"]],
                    textposition="outside",
                    textfont=dict(color=THEME["ink"], size=12.5, weight="bold"),
                    hovertemplate="<b>%{x}</b><br>Revenue: $%{y:,.0f}<extra></extra>",
                )
            )
            fig_t.add_trace(
                go.Scatter(
                    x=terr_df["TERRITORY"],
                    y=terr_df["AOV"],
                    name="AOV (Right Axis)",
                    yaxis="y2",
                    mode="lines+markers",
                    line=dict(color=THEME["plum"], width=2.6, dash="dot"),
                    marker=dict(size=10, color="#FFFFFF", line=dict(width=2.4, color=THEME["plum"])),
                    hovertemplate="<b>%{x}</b><br>AOV: $%{y:,.0f}<extra></extra>",
                )
            )
            style_plotly(fig_t, height=440)
            fig_t.update_layout(
                yaxis=dict(tickprefix="$", tickformat=",.0f", range=[0, terr_df["SALES"].max() * 1.22]),
                yaxis2=dict(
                    overlaying="y",
                    side="right",
                    showgrid=False,
                    tickprefix="$",
                    tickformat=",.0f",
                    tickfont=dict(color=THEME["plum"], size=12.5),
                    range=[0, terr_df["AOV"].max() * 1.35],
                ),
            )
            st.plotly_chart(fig_t, width="stretch", config={"displayModeBar": False})

    # Card 2: Top 10 Countries by Revenue
    with centered_slot():
        with st.container(border=True):
            st.markdown('<div class="chart-title">Top 10 Countries by Revenue</div>', unsafe_allow_html=True)
            st.markdown('<div class="chart-subtitle">Revenue volume, global share, and order count across top markets</div>', unsafe_allow_html=True)

            top10_c = ctry_df.head(10).sort_values("SALES", ascending=True)
            fig_c = go.Figure(
                go.Bar(
                    y=top10_c["COUNTRY"],
                    x=top10_c["SALES"],
                    orientation="h",
                    marker=dict(
                        color=[THEME["deep_purple"] if c == "USA" else THEME["violet"] if c in ("Spain", "France") else THEME["lavender"] for c in top10_c["COUNTRY"]],
                        cornerradius=10,
                    ),
                    text=[f"{fmt_currency(v)} ({s:.1f}%)" for v, s in zip(top10_c["SALES"], top10_c["SHARE"])],
                    textposition="outside",
                    textfont=dict(color=THEME["ink"], size=12.5),
                    customdata=top10_c[["ORDERS", "CUSTOMERS", "AOV"]],
                    hovertemplate="<b>%{y}</b><br>Revenue: $%{x:,.0f}<br>Orders: %{customdata[0]:,}<br>Accounts: %{customdata[1]:,}<br>AOV: $%{customdata[2]:,.0f}<extra></extra>",
                )
            )
            fig_c.update_xaxes(tickprefix="$", tickformat=",.0f", showgrid=True, gridcolor=THEME["grid"], range=[0, top10_c["SALES"].max() * 1.24])
            fig_c.update_yaxes(showgrid=False)
            style_plotly(fig_c, height=450, show_legend=False)
            st.plotly_chart(fig_c, width="stretch", config={"displayModeBar": False})

    # Card 3: Top 12 Key Accounts by Territory
    with centered_slot():
        with st.container(border=True):
            st.markdown('<div class="chart-title">Top 12 Key Accounts by Territory</div>', unsafe_allow_html=True)
            st.markdown('<div class="chart-subtitle">Pareto concentration across B2B distributors</div>', unsafe_allow_html=True)

            top12 = cust_df.head(12).sort_values("SALES", ascending=True)
            terr_color_map = {
                "EMEA": THEME["deep_purple"],
                "North America": THEME["violet"],
                "APAC": THEME["lavender"],
                "Japan": THEME["orchid"],
            }
            fig_ka = px.bar(
                top12,
                y="CUSTOMERNAME",
                x="SALES",
                color="TERRITORY",
                orientation="h",
                color_discrete_map=terr_color_map,
                hover_data={"COUNTRY": True, "ORDERS": True, "AOV": ":$,.0f", "SHARE": ":.2f"},
            )
            fig_ka.update_traces(marker_cornerradius=8)
            fig_ka.update_xaxes(tickprefix="$", tickformat=",.0f", showgrid=True, gridcolor=THEME["grid"], title="")
            fig_ka.update_yaxes(showgrid=False, title="")
            style_plotly(fig_ka, height=460)
            st.plotly_chart(fig_ka, width="stretch", config={"displayModeBar": False})

    # Card 4: Territory x Product Line Heatmap
    with centered_slot():
        with st.container(border=True):
            st.markdown('<div class="chart-title">Territory × Product Line Heatmap</div>', unsafe_allow_html=True)
            st.markdown('<div class="chart-subtitle">Cross-dimensional revenue density matrix</div>', unsafe_allow_html=True)

            piv = df.pivot_table(index="PRODUCTLINE", columns="TERRITORY", values="SALES", aggfunc="sum", fill_value=0)
            fig_hm = go.Figure(
                go.Heatmap(
                    z=piv.values,
                    x=piv.columns.tolist(),
                    y=piv.index.tolist(),
                    colorscale=[
                        [0.0, "rgba(241, 236, 250, 0.55)"],
                        [0.35, "rgba(192, 132, 252, 0.72)"],
                        [0.70, "rgba(124, 58, 237, 0.85)"],
                        [1.0, "rgba(76, 29, 149, 0.96)"],
                    ],
                    text=[[fmt_currency(val) if val > 0 else "—" for val in row] for row in piv.values],
                    texttemplate="%{text}",
                    textfont=dict(size=12.5, color="#FFFFFF"),
                    hovertemplate="<b>%{y} · %{x}</b><br>Revenue: $%{z:,.0f}<extra></extra>",
                    showscale=False,
                )
            )
            style_plotly(fig_hm, height=450, show_legend=False)
            fig_hm.update_yaxes(showgrid=False)
            st.plotly_chart(fig_hm, width="stretch", config={"displayModeBar": False})

    # Card 5: Key Account Directory Table
    with centered_slot():
        with st.container(border=True):
            st.markdown('<div class="chart-title">Key Account Directory</div>', unsafe_allow_html=True)
            st.markdown('<div class="chart-subtitle">Searchable B2B customer ledger ranked by total sales revenue</div>', unsafe_allow_html=True)
            search_q = st.text_input("Search accounts", placeholder="Filter by customer name or country (e.g., Euro Shopping, USA, France)...", label_visibility="collapsed")
            disp = cust_df.copy()
            if search_q.strip():
                disp = disp[
                    disp["CUSTOMERNAME"].str.contains(search_q, case=False, na=False)
                    | disp["COUNTRY"].str.contains(search_q, case=False, na=False)
                ]
            tbl_disp = pd.DataFrame({
                "Customer Name": disp["CUSTOMERNAME"],
                "Country": disp["COUNTRY"],
                "Territory": disp["TERRITORY"],
                "Orders": disp["ORDERS"].map("{:,}".format),
                "Units": disp["UNITS"].map("{:,}".format),
                "Total Sales": disp["SALES"].map("${:,.2f}".format),
                "AOV": disp["AOV"].map("${:,.0f}".format),
                "Share": disp["SHARE"].map("{:.2f}%".format),
            })
            render_glass_table(tbl_disp, num_cols={"Orders", "Units", "Total Sales", "AOV", "Share"})


# ===========================================================================
# PAGE 3: ORDER OPERATIONS
# ===========================================================================
else:
    non_shipped = df[df["STATUS"] != "Shipped"]
    non_shipped_sales = float(non_shipped["SALES"].sum())
    non_shipped_orders = int(non_shipped["ORDERNUMBER"].nunique())
    risk_orders = int(df.loc[df["STATUS"].isin(["Cancelled", "Disputed"]), "ORDERNUMBER"].nunique())
    capped_pct = float(df["IS_PRICEEACH_CAPPED"].mean() * 100)
    price_gap = float(df["SALES_DIFF"].sum())

    ok1, ok2, ok3, ok4 = st.columns(4, gap="medium")
    ok1.markdown(kpi_card("Fulfillment Rate", f"{shipped_pct:.2f}%", f"{fmt_currency(shipped_sales)} shipped", "pos"), unsafe_allow_html=True)
    ok2.markdown(kpi_card("Non-Shipped Exposure", fmt_currency(non_shipped_sales), f"{non_shipped_orders} orders in watchlist", "warn"), unsafe_allow_html=True)
    ok3.markdown(kpi_card("Cancelled / Disputed", f"{risk_orders}", "Immediate O2C priority", "risk"), unsafe_allow_html=True)
    ok4.markdown(kpi_card("Price-Capped Lines", f"{capped_pct:.1f}%", f"Gap vs QTY×PRICE: {fmt_currency(price_gap)}", "neu"), unsafe_allow_html=True)

    # Card 1: Order Status Revenue & Risk Breakdown
    with centered_slot():
        with st.container(border=True):
            st.markdown('<div class="chart-title">Order Status Revenue & Risk Breakdown</div>', unsafe_allow_html=True)
            st.markdown('<div class="chart-subtitle">Switch between non-shipped risk exposure and full fulfillment distribution</div>', unsafe_allow_html=True)
            st_mode = st.radio("Status Scope", ["Non-Shipped Risk Focus", "All Statuses"], horizontal=True, label_visibility="collapsed")
            st_df = (
                df.groupby("STATUS", as_index=False)
                .agg(SALES=("SALES", "sum"), ORDERS=("ORDERNUMBER", "nunique"))
                .sort_values("SALES", ascending=True)
            )
            st_df["SHARE"] = st_df["SALES"] / total_sales * 100
            plot_st = st_df[st_df["STATUS"] != "Shipped"] if st_mode == "Non-Shipped Risk Focus" else st_df

            st_color_map = {
                "Shipped": THEME["deep_purple"],
                "Cancelled": THEME["plum"],
                "On Hold": THEME["violet"],
                "Resolved": THEME["lavender"],
                "In Process": THEME["orchid"],
                "Disputed": "#6D28D9",
            }
            fig_st = go.Figure(
                go.Bar(
                    y=plot_st["STATUS"],
                    x=plot_st["SALES"],
                    orientation="h",
                    marker=dict(color=[st_color_map.get(s, THEME["violet"]) for s in plot_st["STATUS"]], cornerradius=10),
                    text=[f"{fmt_currency(v)} ({int(o)} orders)" for v, o in zip(plot_st["SALES"], plot_st["ORDERS"])],
                    textposition="outside",
                    textfont=dict(color=THEME["ink"], size=12.5),
                    customdata=plot_st[["SHARE"]],
                    hovertemplate="<b>%{y}</b><br>Revenue: $%{x:,.0f}<br>Share: %{customdata[0]:.2f}%<extra></extra>",
                )
            )
            fig_st.update_xaxes(tickprefix="$", tickformat=",.0f", showgrid=True, gridcolor=THEME["grid"], range=[0, plot_st["SALES"].max() * 1.28 if len(plot_st) else 1])
            fig_st.update_yaxes(showgrid=False)
            style_plotly(fig_st, height=430, show_legend=False)
            st.plotly_chart(fig_st, width="stretch", config={"displayModeBar": False})

    # Card 2: Deal Size: Revenue vs. Line-Item Share
    with centered_slot():
        with st.container(border=True):
            st.markdown('<div class="chart-title">Deal Size: Revenue vs. Line-Item Share</div>', unsafe_allow_html=True)
            st.markdown('<div class="chart-subtitle">Contrasting administrative volume against revenue yield across deal tiers</div>', unsafe_allow_html=True)

            ds_df = (
                df.groupby("DEALSIZE", as_index=False)
                .agg(SALES=("SALES", "sum"), LINES=("ORDERLINENUMBER", "count"), AVG_LINE=("SALES", "mean"))
            )
            ds_df["REV_SHARE"] = ds_df["SALES"] / total_sales * 100
            ds_df["VOL_SHARE"] = ds_df["LINES"] / len(df) * 100
            order_ds = ["Small", "Medium", "Large"]
            ds_df["DEALSIZE"] = pd.Categorical(ds_df["DEALSIZE"], categories=order_ds, ordered=True)
            ds_df = ds_df.sort_values("DEALSIZE")

            fig_ds = go.Figure()
            fig_ds.add_trace(
                go.Bar(
                    x=ds_df["DEALSIZE"],
                    y=ds_df["REV_SHARE"],
                    name="Revenue Share (%)",
                    marker=dict(color=THEME["deep_purple"], cornerradius=10),
                    text=[f"{v:.1f}%" for v in ds_df["REV_SHARE"]],
                    textposition="outside",
                    textfont=dict(color=THEME["ink"], size=12.5),
                    hovertemplate="<b>%{x}</b><br>Revenue Share: %{y:.1f}%<extra></extra>",
                )
            )
            fig_ds.add_trace(
                go.Bar(
                    x=ds_df["DEALSIZE"],
                    y=ds_df["VOL_SHARE"],
                    name="Line-Item Share (%)",
                    marker=dict(color=THEME["orchid"], cornerradius=10),
                    text=[f"{v:.1f}%" for v in ds_df["VOL_SHARE"]],
                    textposition="outside",
                    textfont=dict(color=THEME["muted"], size=12.5),
                    hovertemplate="<b>%{x}</b><br>Line-Item Share: %{y:.1f}%<extra></extra>",
                )
            )
            fig_ds.update_layout(barmode="group")
            fig_ds.update_yaxes(ticksuffix="%", range=[0, 76])
            style_plotly(fig_ds, height=440)
            st.plotly_chart(fig_ds, width="stretch", config={"displayModeBar": False})

    # Card 3: Revenue Reconciliation Audit
    with centered_slot():
        with st.container(border=True):
            st.markdown('<div class="chart-title">Revenue Reconciliation Audit: Authoritative SALES vs. Capped (QTY × PRICEEACH)</div>', unsafe_allow_html=True)
            st.markdown('<div class="chart-subtitle">Quantifying the $100.00 ERP unit-price ceiling across product lines</div>', unsafe_allow_html=True)

            aud_df = (
                df.groupby("PRODUCTLINE", as_index=False)
                .agg(SALES=("SALES", "sum"), CALC=("CALCULATED_SALES", "sum"), GAP=("SALES_DIFF", "sum"))
                .sort_values("SALES", ascending=False)
            )
            fig_aud = go.Figure()
            fig_aud.add_trace(
                go.Bar(
                    x=aud_df["PRODUCTLINE"],
                    y=aud_df["SALES"],
                    name="Authoritative SALES",
                    marker=dict(color=THEME["deep_purple"], cornerradius=10),
                    hovertemplate="<b>%{x}</b><br>Authoritative SALES: $%{y:,.0f}<extra></extra>",
                )
            )
            fig_aud.add_trace(
                go.Bar(
                    x=aud_df["PRODUCTLINE"],
                    y=aud_df["CALC"],
                    name="QTY × PRICEEACH (Capped at $100)",
                    marker=dict(color=THEME["orchid"], cornerradius=10),
                    customdata=aud_df[["GAP"]],
                    hovertemplate="<b>%{x}</b><br>Capped Calc: $%{y:,.0f}<br>Understatement Gap: $%{customdata[0]:,.0f}<extra></extra>",
                )
            )
            fig_aud.update_layout(barmode="group")
            fig_aud.update_yaxes(tickprefix="$", tickformat=",.0f")
            style_plotly(fig_aud, height=440)
            st.plotly_chart(fig_aud, width="stretch", config={"displayModeBar": False})

    # Card 4: Actionable Non-Shipped Orders Watchlist
    with centered_slot():
        with st.container(border=True):
            st.markdown('<div class="chart-title">Actionable Non-Shipped Orders Watchlist</div>', unsafe_allow_html=True)
            st.markdown('<div class="chart-subtitle">Priority Order-to-Cash (O2C) queue sorted by exposed order value</div>', unsafe_allow_html=True)

            if non_shipped.empty:
                st.markdown('<div class="glass-banner"><strong>All Clear:</strong> Every order in the current filter scope has status <strong>Shipped</strong>.</div>', unsafe_allow_html=True)
            else:
                wl = (
                    non_shipped.groupby(
                        ["ORDERNUMBER", "ORDERDATE", "STATUS", "CUSTOMERNAME", "COUNTRY", "TERRITORY"],
                        as_index=False,
                    )
                    .agg(ORDER_SALES=("SALES", "sum"), LINES=("ORDERLINENUMBER", "count"), UNITS=("QUANTITYORDERED", "sum"))
                    .sort_values("ORDER_SALES", ascending=False)
                )
                wl_disp = pd.DataFrame({
                    "Order #": wl["ORDERNUMBER"].astype(str),
                    "Order Date": wl["ORDERDATE"].dt.strftime("%Y-%m-%d"),
                    "Status": wl["STATUS"],
                    "Customer": wl["CUSTOMERNAME"],
                    "Country": wl["COUNTRY"],
                    "Territory": wl["TERRITORY"],
                    "Lines": wl["LINES"].map("{:,}".format),
                    "Units": wl["UNITS"].map("{:,}".format),
                    "Order Value": wl["ORDER_SALES"].map("${:,.2f}".format),
                })
                render_glass_table(wl_disp, num_cols={"Lines", "Units", "Order Value"}, status_col="Status")
