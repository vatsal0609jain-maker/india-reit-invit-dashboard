"""Institutional-Grade Listed Indian REIT & InvIT Analytics Dashboard.

Reads strictly from the prebuilt SQLite database (`data/reit_invit.db`) via
`@st.cache_data` and `src/compute_metrics.py`, ensuring instantaneous startup
on Streamlit Community Cloud with zero live network calls on page load.
"""

from __future__ import annotations

import html
import os
from datetime import date, datetime, timedelta
from typing import Any, Callable, Dict, List, Optional, Tuple

import numpy as np
import pandas as pd
import plotly.graph_objects as go
import streamlit as st
from dateutil.relativedelta import relativedelta

from src.compute_metrics import (
    DB_PATH,
    RISK_FREE_RATE,
    compute_all_metrics,
    load_database_tables,
)
from src.export_excel import build_personal_return_excel, generate_audit_excel
from src.fetch_data import PROFILES_PATH, fetch_data
from src.personal_calculator import (
    TaxConfig,
    calculate_personal_return,
    get_historical_close,
    get_trust_date_bounds,
)

# ---------------------------------------------------------------------------
# Page Configuration
# ---------------------------------------------------------------------------
st.set_page_config(
    page_title="Indian REIT & InvIT Analytics",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ---------------------------------------------------------------------------
# Institutional Theme-Locked CSS (Zero Streamlit Red/Pink Bleeding)
# ---------------------------------------------------------------------------
CUSTOM_CSS = """
<style>
/* Hide default Streamlit colored top bar while keeping sidebar toggle functional */
[data-testid="stDecoration"] {
    display: none !important;
}
[data-testid="stHeader"] {
    background: rgba(233, 239, 246, 0.90) !important;
    backdrop-filter: blur(6px);
    height: 2.6rem;
}

/* Reclaim full canvas width & lock soft cool-slate background */
[data-testid="stAppViewContainer"] {
    background-color: #E9EFF6 !important;
    color: #0F172A;
    font-family: -apple-system, BlinkMacSystemFont, "Inter", "Segoe UI", Roboto, sans-serif;
}
.block-container {
    padding: 1.1rem 2.2rem 2.5rem 2.2rem !important;
    max-width: 100% !important;
}

/* Dark-Navy Sidebar (#0F172A) */
[data-testid="stSidebar"] {
    background-color: #0F172A !important;
    border-right: 1px solid #1E293B;
}
[data-testid="stSidebar"] * {
    color: #E2E8F0;
}
[data-testid="stSidebar"] h1,
[data-testid="stSidebar"] h2,
[data-testid="stSidebar"] h3 {
    color: #F8FAFC !important;
}
[data-testid="stSidebar"] hr {
    border-color: #1E293B;
    margin: 0.85rem 0;
}
.sidebar-brand {
    padding: 0.15rem 0 0.65rem 0;
}
.sidebar-brand-title {
    font-size: 1.06rem;
    font-weight: 700;
    color: #F8FAFC !important;
    letter-spacing: -0.015em;
    line-height: 1.25;
}
.sidebar-brand-sub {
    font-size: 0.75rem;
    color: #94A3B8 !important;
    margin-top: 0.28rem;
}
.sidebar-pill {
    display: flex;
    justify-content: space-between;
    align-items: center;
    background: #1E293B;
    border: 1px solid #334155;
    border-radius: 7px;
    padding: 0.40rem 0.68rem;
    font-size: 0.75rem;
    color: #CBD5E1 !important;
    margin: 0.28rem 0;
    width: 100%;
}
.sidebar-pill strong {
    color: #F8FAFC !important;
    font-weight: 600;
}
.sidebar-section-label {
    font-size: 0.69rem;
    text-transform: uppercase;
    letter-spacing: 0.08em;
    color: #94A3B8 !important;
    font-weight: 600;
    margin-bottom: 0.45rem;
}
.weight-row {
    display: flex;
    justify-content: space-between;
    font-size: 0.78rem;
    padding: 0.25rem 0;
    border-bottom: 1px solid #1E293B;
    color: #CBD5E1 !important;
}
.weight-row span:last-child {
    color: #38BDF8 !important;
    font-weight: 600;
}
[data-testid="stSidebar"] [data-testid="stExpander"] {
    background-color: #1E293B !important;
    border: 1px solid #334155 !important;
    border-radius: 8px !important;
}
[data-testid="stSidebar"] code {
    background-color: #020617 !important;
    color: #38BDF8 !important;
    font-size: 0.74rem;
}
[data-testid="stSidebar"] .stButton > button,
[data-testid="stSidebar"] .stButton > button * {
    background-color: #FFFFFF !important;
    color: #0F172A !important;
    border-color: #CBD5E1 !important;
}
[data-testid="stSidebar"] .stButton > button:hover,
[data-testid="stSidebar"] .stButton > button:hover * {
    background-color: #E2E8F0 !important;
    color: #0F172A !important;
}

/* Deep-Navy Hero Banner */
.hero-banner {
    background: linear-gradient(135deg, #0F172A 0%, #1E293B 100%);
    border-radius: 10px;
    padding: 1.2rem 1.55rem;
    margin-bottom: 0.9rem;
    border: 1px solid #1E293B;
    box-shadow: 0 3px 12px rgba(15, 23, 42, 0.14);
    display: flex;
    justify-content: space-between;
    align-items: center;
    flex-wrap: wrap;
    gap: 0.8rem;
}
.hero-title {
    font-size: 1.46rem;
    font-weight: 700;
    color: #FFFFFF;
    letter-spacing: -0.02em;
    margin: 0;
}
.hero-subtitle {
    font-size: 0.84rem;
    color: #CBD5E1;
    margin: 0.22rem 0 0 0;
}
.hero-pills {
    display: flex;
    gap: 0.48rem;
    flex-wrap: wrap;
}
.hero-pill {
    background: rgba(30, 41, 59, 0.85);
    border: 1px solid rgba(148, 163, 184, 0.30);
    color: #E2E8F0;
    border-radius: 999px;
    padding: 0.30rem 0.78rem;
    font-size: 0.75rem;
    font-weight: 500;
    white-space: nowrap;
}
.hero-pill strong {
    color: #38BDF8;
    font-weight: 600;
}

/* Pure White Elevated Cards (Zero Double-Box Borders) */
[data-testid="stVerticalBlockBorderWrapper"] {
    background-color: #FFFFFF !important;
    border: 1px solid #CBD5E1 !important;
    border-radius: 10px !important;
    box-shadow: 0 1px 3px rgba(15, 23, 42, 0.06) !important;
    padding: 1.1rem 1.25rem !important;
}
[data-testid="stVerticalBlockBorderWrapper"] > div {
    padding: 0 !important;
}

/* KPI Cards */
.kpi-card {
    background: #FFFFFF;
    border: 1px solid #CBD5E1;
    border-radius: 10px;
    padding: 0.95rem 1.15rem;
    box-shadow: 0 1px 3px rgba(15, 23, 42, 0.06);
    height: 100%;
}
.kpi-label {
    font-size: 11px;
    text-transform: uppercase;
    letter-spacing: 0.06em;
    color: #64748B;
    font-weight: 600;
    margin-bottom: 0.32rem;
}
.kpi-value {
    font-size: 24px;
    font-weight: 700;
    color: #0F172A;
    line-height: 1.15;
    letter-spacing: -0.02em;
}
.kpi-sub {
    font-size: 0.76rem;
    color: #64748B;
    margin-top: 0.28rem;
}
.kpi-card-eq {
    background: #FFFFFF;
    border: 1px solid #CBD5E1;
    border-radius: 10px;
    padding: 0.95rem 1.15rem;
    box-shadow: 0 1px 3px rgba(15, 23, 42, 0.06);
    min-height: 126px;
    display: flex;
    flex-direction: column;
    justify-content: space-between;
}
.decision-strip {
    background: #FFFFFF;
    border: 1px solid #CBD5E1;
    border-left: 4px solid #0F172A;
    border-radius: 10px;
    padding: 0.85rem 1.15rem;
    box-shadow: 0 1px 3px rgba(15, 23, 42, 0.05);
    font-size: 0.88rem;
    color: #1E293B;
    line-height: 1.5;
    margin-bottom: 0.75rem;
}
.hint-inline {
    font-size: 11px;
    color: #64748B;
    white-space: nowrap;
    margin-top: -0.42rem;
    margin-bottom: 0.2rem;
}

/* Return Calculator -> Overview: Equal-height flush side-by-side cards (zero scrollbars) */
.st-key-rc_overview_row [data-testid="stHorizontalBlock"] {
    align-items: stretch !important;
}
.st-key-rc_overview_row [data-testid="stColumn"] {
    display: flex !important;
    flex-direction: column !important;
    align-self: stretch !important;
}
.st-key-rc_overview_row [data-testid="stColumn"] > [data-testid="stVerticalBlock"],
.st-key-rc_overview_row [data-testid="stColumn"] > div,
.st-key-rc_overview_row [data-testid="stColumn"] [data-testid="stVerticalBlockBorderWrapper"] {
    flex: 1 1 auto !important;
    height: 100% !important;
    display: flex !important;
    flex-direction: column !important;
}
.st-key-rc_ov_left_card,
.st-key-rc_ov_right_card {
    flex: 1 1 auto !important;
    height: 100% !important;
    background-color: #FFFFFF !important;
    border: 1px solid #CBD5E1 !important;
    border-radius: 10px !important;
    box-shadow: 0 1px 3px rgba(15, 23, 42, 0.06) !important;
    padding: 1.1rem 1.25rem !important;
    overflow: visible !important;
}
.st-key-rc_ov_left_card > [data-testid="stVerticalBlockBorderWrapper"],
.st-key-rc_ov_right_card > [data-testid="stVerticalBlockBorderWrapper"] {
    background: transparent !important;
    border: none !important;
    box-shadow: none !important;
    padding: 0 !important;
}
.rc-summary-table,
.rc-summary-table tr,
.rc-summary-table td,
.rc-summary-table th {
    border-left: none !important;
    border-right: none !important;
}

/* Inline Mini KPI Pills inside Tab 3 Control Bar */
.inline-kpi {
    background: #F8FAFC;
    border: 1px solid #E2E8F0;
    border-radius: 8px;
    padding: 0.45rem 0.75rem;
    height: 100%;
}
.inline-kpi-label {
    font-size: 10.5px;
    text-transform: uppercase;
    letter-spacing: 0.05em;
    color: #64748B;
    font-weight: 600;
}
.inline-kpi-val {
    font-size: 1.02rem;
    font-weight: 700;
    color: #0F172A;
    margin-top: 0.08rem;
}

/* Card Typography */
.card-title {
    font-size: 0.96rem;
    font-weight: 700;
    color: #0F172A;
    margin: 0 0 0.14rem 0;
    letter-spacing: -0.01em;
}
.card-sub {
    font-size: 0.78rem;
    color: #64748B;
    margin: 0 0 0.72rem 0;
}

/* Override ALL Streamlit Default Red/Pink Widget Accents -> Navy (#0F172A) */
[data-testid="stSegmentedControl"] button,
[data-baseweb="button-group"] button {
    border: 1px solid #CBD5E1 !important;
    background-color: #F8FAFC !important;
    color: #334155 !important;
    font-weight: 600 !important;
    font-size: 0.82rem !important;
    transition: all 0.15s ease;
}
[data-testid="stSegmentedControl"] button:hover,
[data-baseweb="button-group"] button:hover {
    border-color: #0F172A !important;
    color: #0F172A !important;
}
[data-testid="stBaseButton-segmented_controlActive"],
[data-testid="stSegmentedControl"] button[aria-pressed="true"],
[data-baseweb="button-group"] button[aria-pressed="true"] {
    background-color: #0F172A !important;
    border-color: #0F172A !important;
    color: #FFFFFF !important;
}
[data-testid="stBaseButton-segmented_controlActive"] *,
[data-testid="stSegmentedControl"] button[aria-pressed="true"] *,
[data-baseweb="button-group"] button[aria-pressed="true"] * {
    color: #FFFFFF !important;
}

/* Selectbox & Text Input neutral slate borders + navy focus */
[data-baseweb="select"] > div,
[data-baseweb="input"] > div {
    background-color: #FFFFFF !important;
    border: 1px solid #CBD5E1 !important;
    border-radius: 7px !important;
}
[data-baseweb="select"] > div:focus-within,
[data-baseweb="input"] > div:focus-within {
    border-color: #0F172A !important;
    box-shadow: 0 0 0 1px #0F172A !important;
}
/* Widget labels subtle executive styling */
.stSelectbox label,
.stTextInput label,
.stNumberInput label,
.stDateInput label,
.stSegmentedControl label {
    font-size: 0.75rem !important;
    font-weight: 600 !important;
    color: #475569 !important;
    margin-bottom: 0.22rem !important;
}

/* Clean Zero-Scroll 6-Tab Bar (Light Bottom Track + 2.5px Navy Active Underline) */
.stTabs [data-baseweb="tab-list"] {
    gap: 1.10rem !important;
    background: transparent !important;
    border-bottom: 1.5px solid #CBD5E1 !important;
    padding-bottom: 0 !important;
    margin-top: 0.35rem;
    margin-bottom: 0.85rem;
}
.stTabs [data-baseweb="tab"] {
    background: transparent !important;
    border: none !important;
    border-radius: 0 !important;
    padding: 0.52rem 0.12rem 0.62rem 0.12rem !important;
    font-size: 0.86rem !important;
    font-weight: 600 !important;
    color: #475569 !important;
    white-space: nowrap !important;
}
.stTabs [data-baseweb="tab"]:hover {
    color: #0F172A !important;
}
.stTabs [aria-selected="true"] {
    background: transparent !important;
    color: #0F172A !important;
    font-weight: 700 !important;
}
.stTabs [data-baseweb="tab-highlight"] {
    background-color: #0F172A !important;
    height: 2.5px !important;
}
.stTabs [data-baseweb="tab-border"] {
    background-color: #CBD5E1 !important;
}

/* Primary & Standard Buttons */
.stButton > button {
    background-color: #FFFFFF !important;
    color: #0F172A !important;
    border: 1px solid #CBD5E1 !important;
    border-radius: 7px !important;
    font-weight: 600 !important;
    font-size: 0.82rem !important;
}
.stButton > button:hover {
    border-color: #0F172A !important;
    background-color: #F8FAFC !important;
}
.stButton > button[kind="primary"],
.stButton > button[data-testid="stBaseButton-primary"] {
    background-color: #0F172A !important;
    color: #FFFFFF !important;
    border: 1px solid #0F172A !important;
}
.stButton > button[kind="primary"]:hover,
.stButton > button[data-testid="stBaseButton-primary"]:hover {
    background-color: #1E293B !important;
    border-color: #1E293B !important;
}
.stDownloadButton > button {
    background-color: #0F172A !important;
    color: #FFFFFF !important;
    border: 1px solid #0F172A !important;
    border-radius: 8px !important;
    font-weight: 600 !important;
    padding: 0.58rem 1.2rem !important;
}
.stDownloadButton > button:hover {
    background-color: #1E293B !important;
    border-color: #1E293B !important;
}

/* Modal Badges & Mini KPI Cards */
.badge-reit {
    display: inline-block;
    background: #DBEAFE;
    color: #1D4ED8;
    border: 1px solid #93C5FD;
    padding: 0.15rem 0.55rem;
    border-radius: 999px;
    font-size: 0.72rem;
    font-weight: 600;
    margin-right: 0.35rem;
}
.badge-invit {
    display: inline-block;
    background: #CCFBF1;
    color: #0F766E;
    border: 1px solid #5EEAD4;
    padding: 0.15rem 0.55rem;
    border-radius: 999px;
    font-size: 0.72rem;
    font-weight: 600;
    margin-right: 0.35rem;
}
.badge-neutral {
    display: inline-block;
    background: #F1F5F9;
    color: #334155;
    border: 1px solid #CBD5E1;
    padding: 0.15rem 0.55rem;
    border-radius: 999px;
    font-size: 0.72rem;
    font-weight: 500;
    margin-right: 0.35rem;
}
.modal-kpi {
    background: #F8FAFC;
    border: 1px solid #E2E8F0;
    border-radius: 8px;
    padding: 0.72rem 0.85rem;
}
.modal-kpi-label {
    font-size: 10.5px;
    text-transform: uppercase;
    letter-spacing: 0.05em;
    color: #64748B;
    font-weight: 600;
}
.modal-kpi-val {
    font-size: 1.18rem;
    font-weight: 700;
    color: #0F172A;
    margin-top: 0.15rem;
}
.modal-kpi-sub {
    font-size: 0.72rem;
    color: #64748B;
    margin-top: 0.12rem;
}

/* Indian Tax Reference Card */
.tax-ref-card {
    background: #FFFFFF;
    border: 1px solid #CBD5E1;
    border-left: 4px solid #0F172A;
    border-radius: 10px;
    padding: 1.0rem 1.25rem;
    box-shadow: 0 1px 3px rgba(15, 23, 42, 0.06);
    font-size: 0.83rem;
    color: #1E293B;
    line-height: 1.5;
}
.tax-ref-card ul {
    margin: 0.45rem 0 0 0;
    padding-left: 1.15rem;
}
.tax-ref-card li {
    margin-bottom: 0.32rem;
}

/* Institutional HTML Comparison Matrix & Verbatim Disclosure Table */
.ic-table-wrap {
    width: 100%;
    overflow-x: auto;
}
.ic-table {
    width: 100%;
    border-collapse: collapse;
    font-size: 0.83rem;
    color: #0F172A;
}
.ic-table thead th {
    background-color: #0F172A;
    color: #FFFFFF;
    font-weight: 600;
    text-align: right;
    padding: 0.68rem 0.85rem;
    border-bottom: 1px solid #1E293B;
    white-space: nowrap;
}
.ic-table thead th:first-child {
    text-align: left;
    width: 28%;
}
.ic-table tbody tr.sec-row td {
    background-color: #F1F5F9;
    color: #334155;
    font-size: 0.70rem;
    font-weight: 700;
    text-transform: uppercase;
    letter-spacing: 0.08em;
    padding: 0.48rem 0.85rem;
    border-top: 1px solid #CBD5E1;
    border-bottom: 1px solid #CBD5E1;
}
.ic-table tbody tr.data-row td {
    padding: 0.56rem 0.85rem;
    border-bottom: 1px solid #E2E8F0;
    text-align: right;
    vertical-align: middle;
    word-wrap: break-word;
    white-space: normal;
}
.ic-table tbody tr.data-row td:first-child {
    text-align: left;
    font-weight: 500;
    color: #334155;
}
.ic-table tbody tr.data-row:hover td {
    background-color: #F8FAFC;
}
.ic-table tbody tr.data-row td.best-cell {
    background-color: #ECFDF5 !important;
    color: #065F46 !important;
    font-weight: 600 !important;
}
.disc-table {
    width: 100%;
    border-collapse: collapse;
    font-size: 0.80rem;
    color: #1E293B;
}
.disc-table th {
    background: #F1F5F9;
    color: #334155;
    font-weight: 600;
    text-align: left;
    padding: 0.5rem 0.7rem;
    border-bottom: 1px solid #CBD5E1;
    white-space: nowrap;
}
.disc-table td {
    padding: 0.5rem 0.7rem;
    border-bottom: 1px solid #E2E8F0;
    vertical-align: top;
    line-height: 1.4;
}
</style>
"""
st.markdown(CUSTOM_CSS, unsafe_allow_html=True)

# ---------------------------------------------------------------------------
# Institutional Color Constants & Human Source Map
# ---------------------------------------------------------------------------
NAVY = "#0F172A"
SLATE = "#64748B"
REIT_BLUE = "#1D4ED8"
INVIT_TEAL = "#0D9488"
EMERALD = "#047857"
ROSE = "#BE123C"
AMBER = "#D97706"
TAX_INTEREST = "#1E3A8A"
TAX_DIVIDEND = "#0D9488"
TAX_CAP_REPAY = "#D97706"
TAX_OTHER = "#94A3B8"
COMPARE_PALETTE = [NAVY, "#2563EB", INVIT_TEAL, AMBER]

SOURCE_LABEL_MAP = {
    "nse_corp_actions": "NSE Official",
    "trust_profiles": "SEBI Filing",
    "yfinance": "Yahoo Finance",
}


# ---------------------------------------------------------------------------
# Cached SQLite Data Loader (Zero Live Network Calls on Page Load)
# ---------------------------------------------------------------------------
def _get_data_mtimes() -> Tuple[float, float]:
    """Return file modification timestamps for DB and profiles to bust cache automatically."""
    db_mtime = os.path.getmtime(DB_PATH) if DB_PATH.exists() else 0.0
    profiles_mtime = os.path.getmtime(PROFILES_PATH) if PROFILES_PATH.exists() else 0.0
    return db_mtime, profiles_mtime


@st.cache_data(ttl=600)
def load_dashboard_data(
    db_mtime: float,
    profiles_mtime: float,
) -> Tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    """Load SQLite tables and computed metrics exclusively from `data/reit_invit.db`."""
    _ = (db_mtime, profiles_mtime)
    trusts_df, prices_df, dists_df = load_database_tables(DB_PATH)
    metrics_df, tri_panel_df = compute_all_metrics(
        db_path=DB_PATH, risk_free_rate=RISK_FREE_RATE
    )
    return trusts_df, prices_df, dists_df, metrics_df, tri_panel_df


@st.cache_data(ttl=600)
def build_cached_excel_bytes(
    db_mtime: float,
    profiles_mtime: float,
) -> Tuple[bytes, Dict[str, int]]:
    """Generate and cache the 4-sheet auditable Excel workbook in memory."""
    trusts_df, prices_df, dists_df, metrics_df, tri_panel_df = load_dashboard_data(
        db_mtime, profiles_mtime
    )
    buf, counts = generate_audit_excel(
        db_path=DB_PATH,
        risk_free_rate=RISK_FREE_RATE,
        metrics_df=metrics_df,
        tri_panel_df=tri_panel_df,
        trusts_df=trusts_df,
        prices_df=prices_df,
        dists_df=dists_df,
    )
    return buf.getvalue(), counts


# ---------------------------------------------------------------------------
# Formatting & Styling Helpers
# ---------------------------------------------------------------------------
def _is_nan(val: Any) -> bool:
    return val is None or (isinstance(val, (float, np.floating)) and np.isnan(val))


def _fmt_inr(val: Any, decimals: int = 2, zero_as_dash: bool = False) -> str:
    if _is_nan(val):
        return "—"
    fval = float(val)
    if zero_as_dash and abs(fval) < 1e-4:
        return "—"
    return f"₹{fval:,.{decimals}f}"


def _fmt_pct(val: Any, signed: bool = False, decimals: int = 1, suffix: str = "") -> str:
    if _is_nan(val):
        return "—"
    fmt = f"+.{decimals}f" if signed else f".{decimals}f"
    return f"{float(val):{fmt}}%{suffix}"


def _fmt_num(val: Any, decimals: int = 2) -> str:
    if _is_nan(val):
        return "—"
    return f"{float(val):.{decimals}f}"


def _human_source(raw: Any) -> str:
    return SOURCE_LABEL_MAP.get(str(raw), str(raw))


def _color_signed_cell(val: Any) -> str:
    if not isinstance(val, str) or val == "—":
        return "color: #94A3B8;"
    clean = val.replace("%", "").replace("*", "").replace(",", "").strip()
    try:
        num = float(clean)
    except ValueError:
        return "color: #0F172A;"
    if num > 0:
        return f"color: {EMERALD}; font-weight: 600;"
    if num < 0:
        return f"color: {ROSE}; font-weight: 600;"
    return "color: #475569;"


def _color_nav_discount_cell(val: Any) -> str:
    if not isinstance(val, str) or val == "—":
        return "color: #94A3B8;"
    clean = val.replace("%", "").strip()
    try:
        num = float(clean)
    except ValueError:
        return "color: #0F172A;"
    if num < 0:
        return f"color: {EMERALD}; font-weight: 600;"
    if num > 5:
        return f"color: {ROSE}; font-weight: 600;"
    return "color: #475569;"


def _apply_filters_and_rank(
    metrics_df: pd.DataFrame,
    asset_class: str,
    sub_sector: str,
    sort_by: str,
    search_text: str,
) -> pd.DataFrame:
    """Filter universe and dynamically re-assign strictly numeric integer Ranks."""
    df = metrics_df.copy()

    if asset_class == "REITs":
        df = df[df["category"] == "REIT"]
    elif asset_class == "InvITs":
        df = df[df["category"] == "InvIT"]

    if sub_sector != "All Sub-Sectors":
        if sub_sector == "Power Transmission":
            df = df[df["sub_sector"].str.contains("Power Transmission", case=False, na=False)]
        else:
            df = df[df["sub_sector"] == sub_sector]

    q = search_text.strip().lower()
    if q:
        mask = (
            df["name"].str.lower().str.contains(q, na=False)
            | df["short_name"].str.lower().str.contains(q, na=False)
            | df["nse_symbol"].str.lower().str.contains(q, na=False)
            | df["active_ticker"].fillna("").str.lower().str.contains(q, na=False)
        )
        df = df[mask]

    sort_map: Dict[str, Tuple[str, bool]] = {
        "Composite Score": ("composite_score", False),
        "TTM/Ann Yield": ("annualized_yield_pct", False),
        "1Y Total Return": ("tr_1y_cagr_pct", False),
        "3Y TR CAGR": ("tr_3y_cagr_pct", False),
        "NAV Discount": ("nav_premium_discount_pct", True),
        "Net Debt / GAV": ("net_debt_to_gav_pct", True),
    }
    sort_col, ascending = sort_map.get(sort_by, ("composite_score", False))
    df = df.sort_values(
        by=[sort_col, "composite_score", "trust_id"],
        ascending=[ascending, False, True],
        na_position="last",
    ).reset_index(drop=True)

    df["display_rank"] = np.arange(1, len(df) + 1, dtype=int)
    return df


def _smart_scatter_text_positions(
    df: pd.DataFrame, x_col: str, y_col: str, x_thresh: float, y_thresh: float
) -> List[str]:
    """Alternate label anchors for nearby scatter points so labels never collide."""
    positions: List[str] = []
    placed: List[Tuple[float, float]] = []
    cycle = ["top center", "bottom center", "middle right", "middle left"]

    for _, r in df.iterrows():
        x_val = float(r[x_col])
        y_val = float(r[y_col])
        name = str(r["short_name"])

        # Explicit disambiguation for tightly clustered points near the 0% NAV line
        if name == "Cube Highways":
            pos = "bottom right" if x_col == "nav_premium_discount_pct" else "top right"
        elif name == "Indus Infra":
            pos = "top right" if x_col == "nav_premium_discount_pct" else "top center"
        elif name == "PGInvIT":
            pos = "top right" if x_col == "nav_premium_discount_pct" else "top center"
        elif name == "Embassy REIT":
            pos = "bottom center"
        elif name == "Brookfield REIT":
            pos = "top center"
        else:
            collisions = sum(
                1
                for px, py in placed
                if abs(x_val - px) < x_thresh and abs(y_val - py) < y_thresh
            )
            pos = cycle[collisions % len(cycle)]

        positions.append(pos)
        placed.append((x_val, y_val))
    return positions


# ---------------------------------------------------------------------------
# Interactive Trust Profile Modal (`@st.dialog`)
# ---------------------------------------------------------------------------
@st.dialog("Trust Profile", width="large")
def render_trust_profile_modal(
    trust_row: pd.Series,
    tri_panel_df: pd.DataFrame,
    dists_df: pd.DataFrame,
) -> None:
    """Render institutional Trust Profile modal with transparent TRI chart & NSE payouts."""
    tid = str(trust_row["trust_id"])
    cat = str(trust_row["category"])
    cat_badge = "badge-reit" if cat == "REIT" else "badge-invit"

    # 1. Header Strip
    st.markdown(
        f"""
        <div style="margin-bottom:0.65rem;">
            <div style="font-size:1.25rem; font-weight:700; color:#0F172A; margin-bottom:0.35rem;">
                {html.escape(str(trust_row['name']))}
            </div>
            <div style="margin-bottom:0.55rem;">
                <span class="{cat_badge}">{cat}</span>
                <span class="badge-neutral">{html.escape(str(trust_row['sub_sector']))}</span>
                <span class="badge-neutral">Rating: {html.escape(str(trust_row['credit_rating']))}</span>
                <span class="badge-neutral">Ticker: {html.escape(str(trust_row['active_ticker']))}</span>
                <span class="badge-neutral">Listed: {html.escape(str(trust_row['listing_date']))}</span>
            </div>
            <div style="font-size:0.78rem; color:#475569; margin-bottom:0.45rem;">
                <strong>Sponsor:</strong> {html.escape(str(trust_row['sponsor']))}
            </div>
            <div style="font-size:0.83rem; color:#1E293B; line-height:1.48; background:#F8FAFC;
                        border:1px solid #E2E8F0; border-radius:8px; padding:0.65rem 0.85rem;">
                {html.escape(str(trust_row['portfolio_summary']))}
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    # 2. Four Mini Metric Cards
    c1, c2, c3, c4 = st.columns(4)
    pd_str = _fmt_pct(trust_row["nav_premium_discount_pct"], signed=True, decimals=1)
    yld_val = (
        f"{float(trust_row['annualized_yield_pct']):.2f}%*"
        if bool(trust_row["is_partial_ttm"])
        else _fmt_pct(trust_row["ttm_yield_pct"], decimals=2)
    )
    yld_sub = (
        f"Realized 2Q: {_fmt_inr(trust_row['ttm_dpu_inr'])} ({_fmt_pct(trust_row['ttm_yield_pct'], decimals=2)})"
        if bool(trust_row["is_partial_ttm"])
        else f"TTM DPU: {_fmt_inr(trust_row['ttm_dpu_inr'])} ({int(trust_row['ttm_dist_count'])} payouts)"
    )

    if cat == "REIT":
        op_val = f"{float(trust_row['operational_metric_value']):.1f}%"
        op_sub = f"Occupancy · WALE {_fmt_num(trust_row['wale_years'], 1)}y"
    else:
        op_val = f"{float(trust_row['operational_metric_value']):.1f} yrs"
        op_sub = "Avg. Residual Life"

    with c1:
        st.markdown(
            f"""<div class="modal-kpi">
                <div class="modal-kpi-label">Price vs. NAV</div>
                <div class="modal-kpi-val">{_fmt_inr(trust_row['latest_price_inr'])}</div>
                <div class="modal-kpi-sub">NAV {_fmt_inr(trust_row['published_nav_inr'])} ({pd_str})</div>
            </div>""",
            unsafe_allow_html=True,
        )
    with c2:
        st.markdown(
            f"""<div class="modal-kpi">
                <div class="modal-kpi-label">Distribution Yield</div>
                <div class="modal-kpi-val">{yld_val}</div>
                <div class="modal-kpi-sub">{yld_sub}</div>
            </div>""",
            unsafe_allow_html=True,
        )
    with c3:
        st.markdown(
            f"""<div class="modal-kpi">
                <div class="modal-kpi-label">Net Debt / GAV</div>
                <div class="modal-kpi-val">{_fmt_pct(trust_row['net_debt_to_gav_pct'], decimals=1)}</div>
                <div class="modal-kpi-sub">{html.escape(str(trust_row['credit_rating']))}</div>
            </div>""",
            unsafe_allow_html=True,
        )
    with c4:
        st.markdown(
            f"""<div class="modal-kpi">
                <div class="modal-kpi-label">Operational KPI</div>
                <div class="modal-kpi-val">{op_val}</div>
                <div class="modal-kpi-sub">{op_sub}</div>
            </div>""",
            unsafe_allow_html=True,
        )

    st.markdown("<div style='height:0.55rem;'></div>", unsafe_allow_html=True)

    # 3. Transparent Plotly Dual-Line Performance Attribution Chart
    t_tri = tri_panel_df[tri_panel_df["trust_id"] == tid].copy()
    if not t_tri.empty:
        t_tri["dt"] = pd.to_datetime(t_tri["date"])
        t_tri = t_tri.sort_values("dt")
        max_dt = t_tri["dt"].iloc[-1]
        cutoff_1y = max_dt - pd.DateOffset(years=1)
        window = t_tri[t_tri["dt"] >= cutoff_1y].copy()
        if len(window) < 5:
            window = t_tri.copy()

        base_price = float(window["close"].iloc[0])
        base_tri = float(window["tri"].iloc[0])
        window["price_idx"] = (window["close"] / base_price) * 100.0
        window["tri_idx"] = (window["tri"] / base_tri) * 100.0
        dist_alpha_pts = float(window["tri_idx"].iloc[-1] - window["price_idx"].iloc[-1])

        y_min = min(float(window["price_idx"].min()), float(window["tri_idx"].min()))
        y_max = max(float(window["price_idx"].max()), float(window["tri_idx"].max()))
        y_pad = max((y_max - y_min) * 0.14, 2.0)

        fig = go.Figure()
        fig.add_trace(
            go.Scatter(
                x=window["dt"],
                y=window["price_idx"],
                mode="lines",
                name="Raw Price Index",
                line=dict(color=SLATE, width=2, dash="dot"),
                hovertemplate="Date: %{x|%d %b %Y}<br>Price Index: %{y:.2f}<extra></extra>",
            )
        )
        fig.add_trace(
            go.Scatter(
                x=window["dt"],
                y=window["tri_idx"],
                mode="lines",
                name="Total Return Index (Reinvested)",
                line=dict(color=NAVY, width=2.6),
                fill="tonexty",
                fillcolor="rgba(13, 148, 136, 0.14)",
                hovertemplate="Date: %{x|%d %b %Y}<br>TRI Index: %{y:.2f}<extra></extra>",
            )
        )
        horizon_lbl = (
            "Trailing 1Y"
            if window["dt"].iloc[0] <= cutoff_1y + pd.Timedelta(days=15)
            else "Since Listing"
        )
        fig.update_layout(
            title=dict(
                text=f"{horizon_lbl} Attribution — Distribution Alpha: +{dist_alpha_pts:.1f} pts",
                font=dict(size=13, color=NAVY),
                x=0,
            ),
            height=295,
            margin=dict(l=48, r=20, t=46, b=36),
            paper_bgcolor="rgba(0,0,0,0)",
            plot_bgcolor="rgba(0,0,0,0)",
            legend=dict(
                traceorder="normal",
                orientation="h",
                yanchor="bottom",
                y=1.01,
                xanchor="right",
                x=1,
                font=dict(size=11),
            ),
            xaxis=dict(showgrid=False, linecolor="#CBD5E1"),
            yaxis=dict(
                title="Indexed (Base = 100)",
                range=[y_min - y_pad, y_max + y_pad],
                gridcolor="#E2E8F0",
                zeroline=False,
            ),
            hovermode="x unified",
        )
        st.plotly_chart(fig, width="stretch", config={"displayModeBar": False})

    # 4. Clean 6-Quarter Official NSE Distribution Table (2 decimals, '—' for zero)
    st.markdown("**Recent Distributions (Last 6 Quarters)**")
    t_dists = (
        dists_df[dists_df["trust_id"] == tid]
        .sort_values("ex_date", ascending=False)
        .head(6)
        .copy()
    )
    if t_dists.empty:
        st.info("No historical distributions available for this trust.")
    else:
        disp = pd.DataFrame(
            {
                "Ex-Date": t_dists["ex_date"],
                "Total DPU": t_dists["amount_inr"].map(lambda v: _fmt_inr(v, 2)),
                "Interest": t_dists["interest_inr"].map(lambda v: _fmt_inr(v, 2, zero_as_dash=True)),
                "Dividend": t_dists["dividend_inr"].map(lambda v: _fmt_inr(v, 2, zero_as_dash=True)),
                "Cap Repay": t_dists["capital_repayment_inr"].map(lambda v: _fmt_inr(v, 2, zero_as_dash=True)),
                "Other": t_dists["other_inr"].map(lambda v: _fmt_inr(v, 2, zero_as_dash=True)),
                "Source": t_dists["source"].map(_human_source),
            }
        )
        st.dataframe(disp, width="stretch", hide_index=True)

    st.caption(f"Data Note: {trust_row['data_source_note']}")


# ---------------------------------------------------------------------------
# Custom Institutional HTML Comparison Matrix Builder (Tab 4)
# ---------------------------------------------------------------------------
def _render_ic_comparison_html(
    selected_names: List[str],
    selected_rows_map: Dict[str, pd.Series],
) -> str:
    """Build clean zero-truncation institutional HTML comparison matrix with best-peer highlight."""
    # Tuple: (metric_label, formatter, raw_extractor_for_best, best_direction: 'high'|'low'|None)
    sections: List[Tuple[str, List[Tuple[str, Callable[[pd.Series], str], Optional[Callable[[pd.Series], float]], Optional[str]]]]] = [
        (
            "Pricing & Yield",
            [
                ("Universe Rank", lambda r: f"{int(r['rank'])}", lambda r: float(r["rank"]), "low"),
                ("Category & Sub-Sector", lambda r: f"{r['category']} · {r['sub_sector']}", None, None),
                ("Latest Price (₹)", lambda r: _fmt_inr(r["latest_price_inr"]), None, None),
                ("TTM DPU (₹)", lambda r: _fmt_inr(r["ttm_dpu_inr"]), None, None),
                (
                    "TTM / Annualized Yield",
                    lambda r: f"{float(r['annualized_yield_pct']):.2f}%*"
                    if bool(r["is_partial_ttm"])
                    else _fmt_pct(r["ttm_yield_pct"], decimals=2),
                    lambda r: float(r["annualized_yield_pct"]),
                    "high",
                ),
            ],
        ),
        (
            "Return Attribution",
            [
                ("1Y Price Return", lambda r: _fmt_pct(r["price_return_1y_pct"], signed=True, decimals=1), lambda r: float(r["price_return_1y_pct"]), "high"),
                ("1Y Cash Distribution Return", lambda r: _fmt_pct(r["cash_dist_return_1y_pct"], signed=True, decimals=1), lambda r: float(r["cash_dist_return_1y_pct"]), "high"),
                ("1Y Total Return (TRI)", lambda r: _fmt_pct(r["tr_1y_cagr_pct"], signed=True, decimals=1), lambda r: float(r["tr_1y_cagr_pct"]), "high"),
                ("3Y Price CAGR", lambda r: _fmt_pct(r["price_cagr_3y_pct"], signed=True, decimals=1), lambda r: float(r["price_cagr_3y_pct"]), "high"),
                ("3Y Total Return CAGR (TRI)", lambda r: _fmt_pct(r["tr_3y_cagr_pct"], signed=True, decimals=1), lambda r: float(r["tr_3y_cagr_pct"]), "high"),
            ],
        ),
        (
            "Valuation & Leverage",
            [
                ("Published NAV (₹)", lambda r: _fmt_inr(r["published_nav_inr"]), None, None),
                ("Prem / Disc to NAV", lambda r: _fmt_pct(r["nav_premium_discount_pct"], signed=True, decimals=1), lambda r: float(r["nav_premium_discount_pct"]), "low"),
                ("Net Debt / GAV", lambda r: _fmt_pct(r["net_debt_to_gav_pct"], decimals=1), lambda r: float(r["net_debt_to_gav_pct"]), "low"),
                ("Credit Rating", lambda r: str(r["credit_rating"]), None, None),
            ],
        ),
        (
            "Operational KPIs",
            [
                (
                    "Occupancy / Residual Life",
                    lambda r: f"{float(r['operational_metric_value']):.1f}% Occupancy"
                    if r["category"] == "REIT"
                    else f"{float(r['operational_metric_value']):.1f} Yrs Life",
                    None,
                    None,
                ),
                ("WALE (Years, REITs)", lambda r: _fmt_num(r["wale_years"], 1), lambda r: float(r["wale_years"]), "high"),
            ],
        ),
        (
            "Risk & Sharpe",
            [
                ("Annualized Volatility (1Y)", lambda r: _fmt_pct(r["annualized_volatility_pct"], decimals=1), lambda r: float(r["annualized_volatility_pct"]), "low"),
                ("Sharpe Ratio (1Y)", lambda r: _fmt_num(r["sharpe_ratio"], 2), lambda r: float(r["sharpe_ratio"]), "high"),
                ("Max Drawdown (1Y)", lambda r: _fmt_pct(r["max_drawdown_1y_pct"], signed=True, decimals=1), lambda r: float(r["max_drawdown_1y_pct"]), "high"),
                ("Composite Score (0–100)", lambda r: _fmt_num(r["composite_score"], 1), lambda r: float(r["composite_score"]), "high"),
            ],
        ),
        (
            "TTM Tax Split",
            [
                ("Interest Share", lambda r: _fmt_pct(r["ttm_interest_pct"], decimals=1), None, None),
                ("Dividend Share", lambda r: _fmt_pct(r["ttm_dividend_pct"], decimals=1), None, None),
                ("Capital Repayment Share", lambda r: _fmt_pct(r["ttm_capital_repayment_pct"], decimals=1), None, None),
                ("Other / Treasury Share", lambda r: _fmt_pct(r["ttm_other_pct"], decimals=1), None, None),
            ],
        ),
    ]

    col_count = 1 + len(selected_names)
    header_cells = "".join(f"<th>{html.escape(name)}</th>" for name in selected_names)
    body_parts: List[str] = []

    for sec_title, rows in sections:
        body_parts.append(
            f"<tr class='sec-row'><td colspan='{col_count}'>{html.escape(sec_title)}</td></tr>"
        )
        for metric_lbl, fmt_fn, raw_fn, direction in rows:
            best_names: set[str] = set()
            if raw_fn is not None and direction in ("high", "low"):
                valid_pairs: List[Tuple[str, float]] = []
                for name in selected_names:
                    v = raw_fn(selected_rows_map[name])
                    if not _is_nan(v):
                        valid_pairs.append((name, float(v)))
                if len(valid_pairs) >= 2:
                    target = (
                        max(v for _, v in valid_pairs)
                        if direction == "high"
                        else min(v for _, v in valid_pairs)
                    )
                    best_names = {n for n, v in valid_pairs if abs(v - target) <= 1e-6}

            cells = [f"<td>{html.escape(metric_lbl)}</td>"]
            for name in selected_names:
                val_str = html.escape(fmt_fn(selected_rows_map[name]))
                cls = " class='best-cell'" if name in best_names else ""
                cells.append(f"<td{cls}>{val_str}</td>")
            body_parts.append(f"<tr class='data-row'>{''.join(cells)}</tr>")

    return (
        "<div class='ic-table-wrap'>"
        "<table class='ic-table'>"
        f"<thead><tr><th>Metric</th>{header_cells}</tr></thead>"
        f"<tbody>{''.join(body_parts)}</tbody>"
        "</table></div>"
    )


# ---------------------------------------------------------------------------
# Tab 5 — Personal Return & Multi-Tranche Post-Tax XIRR Calculator
# ---------------------------------------------------------------------------
def _fmt_inr_ind(
    val: Any,
    decimals: int = 0,
    signed: bool = False,
    zero_as_dash: bool = False,
) -> str:
    """Format INR currency with Indian comma grouping and proper sign prefix (-₹67, +₹7,045)."""
    if _is_nan(val):
        return "—"
    num = float(val)
    if zero_as_dash and abs(num) < 1e-4:
        return "—"
    sign = ""
    if num < 0:
        sign = "-"
    elif signed and num > 0:
        sign = "+"
    abs_val = abs(num)
    fixed = f"{abs_val:.{decimals}f}"
    int_part, dot, dec_part = fixed.partition(".")
    if len(int_part) > 3:
        last3 = int_part[-3:]
        rest = int_part[:-3]
        groups: List[str] = []
        while len(rest) > 2:
            groups.append(rest[-2:])
            rest = rest[:-2]
        if rest:
            groups.append(rest)
        int_fmt = ",".join(reversed(groups)) + "," + last3
    else:
        int_fmt = int_part
    return f"{sign}₹{int_fmt}{dot}{dec_part}"


def _color_cf_cell(val: Any) -> str:
    """Color negative cash outflows in rose and positive inflows in emerald."""
    if not isinstance(val, str) or val == "—":
        return "color: #94A3B8;"
    if val.startswith("-"):
        return f"color: {ROSE}; font-weight: 600;"
    if val.startswith("+"):
        return f"color: {EMERALD}; font-weight: 600;"
    return "color: #0F172A;"


def _render_simple_summary_html(res: Dict[str, Any], tax_cfg: TaxConfig) -> str:
    """Build fixed-layout 2-column Simple Return & Tax Summary HTML table (zero wrapping/overflow)."""
    # Build concise single-line muted cash-head mix note
    mix_parts: List[str] = []
    if res["interest_earned_inr"] > 0.5:
        mix_parts.append(f"Int {_fmt_inr_ind(res['interest_earned_inr'], 0)}")
    if res["dividend_earned_inr"] > 0.5:
        mix_parts.append(f"Div {_fmt_inr_ind(res['dividend_earned_inr'], 0)}")
    if res["cap_repay_earned_inr"] > 0.5:
        mix_parts.append(f"Cap {_fmt_inr_ind(res['cap_repay_earned_inr'], 0)}")
    mix_note = (
        f"<div style='font-size:11px; color:#64748B; font-weight:400; white-space:nowrap; margin-top:2px;'>"
        f"{' · '.join(mix_parts)}</div>"
        if mix_parts
        else ""
    )

    net_pos = res["post_tax_total_return_inr"] >= 0
    net_bg = "#ECFDF5" if net_pos else "#FFF1F2"
    net_fg = "#065F46" if net_pos else "#BE123C"

    xirr_str = (
        f"{res['post_tax_xirr_pct']:.1f}% p.a."
        if res["post_tax_xirr_pct"] is not None
        else "N/A (<15d)"
    )
    exit_lbl = (
        "Exit Capital Gains Tax"
        if tax_cfg.include_exit_cg_tax
        else "Exit Capital Gains Tax (Excl.)"
    )

    c1_style = (
        "width:66%; text-align:left; padding:6px 10px; border:none; "
        "border-bottom:1px solid #E2E8F0; color:#334155;"
    )
    c2_style = (
        "width:34%; text-align:right; white-space:nowrap; font-variant-numeric:tabular-nums; "
        "padding:6px 10px; border:none; border-bottom:1px solid #E2E8F0; color:#0F172A;"
    )
    sec_style = (
        "background:#F1F5F9; color:#475569; font-size:10.5px; font-weight:700; "
        "text-transform:uppercase; letter-spacing:0.07em; padding:5px 10px; "
        "border:none; border-top:1px solid #CBD5E1; border-bottom:1px solid #CBD5E1; text-align:left;"
    )

    def _row(label_html: str, val_str: str, bold: bool = False, bg: str = "", fg: str = "") -> str:
        w = "font-weight:700;" if bold else "font-weight:500;"
        bg_css = f"background:{bg};" if bg else "background:#FFFFFF;"
        fg_css = f"color:{fg};" if fg else ""
        return (
            f"<tr>"
            f"<td style='{c1_style} {w} {bg_css} {fg_css}'>{label_html}</td>"
            f"<td style='{c2_style} {w} {bg_css} {fg_css}'>{html.escape(val_str)}</td>"
            f"</tr>"
        )

    rows_html = "".join(
        [
            f"<tr><td colspan='2' style='{sec_style}'>RETURNS &amp; CASH FLOWS</td></tr>",
            _row("Total Invested", _fmt_inr_ind(res["total_invested_inr"], 0)),
            _row("Current Market Value", _fmt_inr_ind(res["current_value_inr"], 0)),
            _row(
                "Price Gain / Loss",
                _fmt_inr_ind(res["unrealized_price_gain_inr"], 0, signed=True),
                fg=EMERALD if res["unrealized_price_gain_inr"] >= 0 else ROSE,
            ),
            _row(
                f"Cash Payouts Received{mix_note}",
                _fmt_inr_ind(res["gross_cash_flow_inr"], 0),
            ),
            _row(
                "Pre-Tax Total Profit",
                f"{_fmt_inr_ind(res['pre_tax_total_return_inr'], 0, signed=True)} ({res['pre_tax_total_return_pct']:+.1f}%)",
                bold=True,
                bg="#F8FAFC",
            ),
            f"<tr><td colspan='2' style='{sec_style}'>TAXES &amp; NET PROFIT</td></tr>",
            _row(
                "Tax on Cash Payouts",
                _fmt_inr_ind(-res["distribution_tax_inr"], 0, zero_as_dash=True),
                fg=ROSE if res["distribution_tax_inr"] > 0 else "#64748B",
            ),
            _row(
                html.escape(exit_lbl),
                _fmt_inr_ind(-res["exit_cg_tax_inr"], 0, zero_as_dash=True),
                fg=ROSE if res["exit_cg_tax_inr"] > 0 else "#64748B",
            ),
            _row(
                "Net Post-Tax Profit",
                f"{_fmt_inr_ind(res['post_tax_total_return_inr'], 0, signed=True)} ({res['post_tax_total_return_pct']:+.1f}%)",
                bold=True,
                bg=net_bg,
                fg=net_fg,
            ),
            _row(
                "Post-Tax IRR (XIRR)",
                xirr_str,
                bold=True,
                bg="#F8FAFC",
                fg=net_fg,
            ),
        ]
    )

    return (
        "<table class='rc-summary-table' style='table-layout:fixed; width:100%; border-collapse:collapse; "
        "border:none; background:#FFFFFF; font-size:13px; line-height:1.3;'>"
        f"<tbody>{rows_html}</tbody></table>"
    )


def _render_return_calculator_tab(
    metrics_df: pd.DataFrame,
    prices_df: pd.DataFrame,
    dists_df: pd.DataFrame,
) -> None:
    """Render Tab 5 — Simplified, Guided Personal Return & Multi-Tranche XIRR Calculator."""
    all_names = metrics_df["short_name"].tolist()
    name_to_id = dict(zip(metrics_df["short_name"], metrics_df["trust_id"]))
    default_idx = all_names.index("Embassy REIT") if "Embassy REIT" in all_names else 0

    if "rc_extra_tranches" not in st.session_state:
        st.session_state["rc_extra_tranches"] = {}

    # -----------------------------------------------------------------------
    # Card 1 — Clean, Guided Input Card ("Your Investment")
    # -----------------------------------------------------------------------
    with st.container(border=True):
        st.markdown(
            "<div class='card-title'>Your Investment</div>"
            "<div class='card-sub'>Enter your purchase details to calculate total returns, cash payouts received, taxes, and annualized IRR.</div>",
            unsafe_allow_html=True,
        )

        top_c1, top_c2, top_c3, top_c4 = st.columns([1.6, 1.1, 1.1, 0.9], vertical_alignment="top")
        with top_c1:
            sel_trust_name = st.selectbox(
                "Trust Name",
                options=all_names,
                index=default_idx,
                key="rc_trust_select",
            )

        sel_tid = name_to_id[sel_trust_name]
        min_dt, latest_dt, _ = get_trust_date_bounds(sel_tid, prices_df=prices_df)

        def_init_dt = max(min_dt, latest_dt - relativedelta(months=18))
        def_add_dt = max(min_dt, latest_dt - relativedelta(months=4))

        # Sync defaults cleanly whenever selected trust changes
        if st.session_state.get("rc_active_trust_id") != sel_tid:
            st.session_state["rc_active_trust_id"] = sel_tid
            st.session_state["rc_init_date"] = def_init_dt
            st.session_state["rc_prev_init_date"] = def_init_dt
            _, init_close = get_historical_close(sel_tid, def_init_dt, prices_df=prices_df)
            st.session_state["rc_init_price"] = float(init_close)
            st.session_state["rc_init_units"] = int(st.session_state.get("rc_init_units", 100))

            st.session_state["rc_add_date"] = def_add_dt
            st.session_state["rc_prev_add_date"] = def_add_dt
            _, add_close = get_historical_close(sel_tid, def_add_dt, prices_df=prices_df)
            st.session_state["rc_add_price"] = float(add_close)
            st.session_state["rc_add_units"] = 50

        # Clamp dates safely inside [min_dt, latest_dt]
        curr_init_dt = st.session_state.get("rc_init_date", def_init_dt)
        if curr_init_dt < min_dt or curr_init_dt > latest_dt:
            st.session_state["rc_init_date"] = def_init_dt
        curr_add_dt = st.session_state.get("rc_add_date", def_add_dt)
        if curr_add_dt < min_dt or curr_add_dt > latest_dt:
            st.session_state["rc_add_date"] = def_add_dt

        with top_c2:
            init_date = st.date_input(
                "Purchase Date",
                min_value=min_dt,
                max_value=latest_dt,
                key="rc_init_date",
            )

        _, init_hist_close = get_historical_close(sel_tid, init_date, prices_df=prices_df)
        if st.session_state.get("rc_prev_init_date") != init_date:
            st.session_state["rc_prev_init_date"] = init_date
            st.session_state["rc_init_price"] = float(init_hist_close)

        with top_c3:
            init_price = st.number_input(
                "Purchase Price (₹)",
                min_value=0.01,
                step=1.0,
                format="%.2f",
                key="rc_init_price",
            )
            st.markdown(
                f"<div class='hint-inline'>Market close: ₹{init_hist_close:,.2f}</div>",
                unsafe_allow_html=True,
            )

        with top_c4:
            init_units = st.number_input(
                "Units Purchased",
                min_value=1,
                step=10,
                key="rc_init_units",
            )

        extra_tranches_map: Dict[str, List[Dict[str, Any]]] = st.session_state["rc_extra_tranches"]
        trust_extras: List[Dict[str, Any]] = extra_tranches_map.get(sel_tid, [])

        # Clean Optional Additional Purchases Expander (Collapsed when empty)
        with st.expander(
            f"+ Add Additional Purchases ({len(trust_extras)} added)",
            expanded=bool(trust_extras),
        ):
            st.markdown(
                "<div style='font-size:0.79rem; color:#475569; margin-bottom:0.5rem;'>"
                "Bought more units later? Add each purchase below—all returns, cash flows, taxes, and IRR update automatically.</div>",
                unsafe_allow_html=True,
            )
            ac1, ac2, ac3, ac4 = st.columns([1.2, 0.9, 1.2, 1.0], vertical_alignment="top")
            with ac1:
                add_date = st.date_input(
                    "Purchase Date",
                    min_value=min_dt,
                    max_value=latest_dt,
                    key="rc_add_date",
                )

            _, add_hist_close = get_historical_close(sel_tid, add_date, prices_df=prices_df)
            if st.session_state.get("rc_prev_add_date") != add_date:
                st.session_state["rc_prev_add_date"] = add_date
                st.session_state["rc_add_price"] = float(add_hist_close)

            with ac2:
                add_units = st.number_input(
                    "Units",
                    min_value=1,
                    step=10,
                    key="rc_add_units",
                )
            with ac3:
                add_price = st.number_input(
                    "Purchase Price (₹)",
                    min_value=0.01,
                    step=1.0,
                    format="%.2f",
                    key="rc_add_price",
                )
                st.markdown(
                    f"<div class='hint-inline'>Market close: ₹{add_hist_close:,.2f}</div>",
                    unsafe_allow_html=True,
                )
            with ac4:
                st.markdown("<div style='height:1.68rem;'></div>", unsafe_allow_html=True)
                add_clicked = st.button(
                    "+ Add Purchase",
                    type="primary",
                    width="stretch",
                    key="rc_add_tranche_btn",
                )

            if add_clicked:
                trust_extras = [
                    *trust_extras,
                    {
                        "purchase_date": add_date,
                        "units": float(add_units),
                        "purchase_price": float(add_price),
                    },
                ]
                extra_tranches_map[sel_tid] = trust_extras
                st.rerun()

            if trust_extras:
                st.markdown(
                    "<div style='font-size:0.78rem; font-weight:700; color:#0F172A; margin:0.55rem 0 0.3rem 0;'>"
                    "Your Purchases</div>",
                    unsafe_allow_html=True,
                )
                # Row #1 (Initial purchase)
                r0_c1, r0_c2, r0_c3, r0_c4, r0_c5, r0_c6 = st.columns([0.55, 1.15, 0.85, 1.0, 1.15, 0.85], vertical_alignment="center")
                r0_c1.markdown("**#1**")
                r0_c2.markdown(f"{init_date.strftime('%d %b %Y')}")
                r0_c3.markdown(f"{int(init_units)} units")
                r0_c4.markdown(f"₹{float(init_price):,.2f}")
                r0_c5.markdown(f"**{_fmt_inr_ind(float(init_units) * float(init_price), 0)}**")
                r0_c6.markdown("<span style='font-size:11px; color:#64748B;'>Initial</span>", unsafe_allow_html=True)

                # Additional purchases (#2+) with per-row Remove button
                for idx_ex, ex in enumerate(trust_extras):
                    rc1, rc2, rc3, rc4, rc5, rc6 = st.columns([0.55, 1.15, 0.85, 1.0, 1.15, 0.85], vertical_alignment="center")
                    u_lbl = int(ex["units"]) if float(ex["units"]).is_integer() else round(float(ex["units"]), 2)
                    rc1.markdown(f"**#{idx_ex + 2}**")
                    rc2.markdown(f"{ex['purchase_date'].strftime('%d %b %Y')}")
                    rc3.markdown(f"{u_lbl} units")
                    rc4.markdown(f"₹{float(ex['purchase_price']):,.2f}")
                    rc5.markdown(f"**{_fmt_inr_ind(ex['units'] * ex['purchase_price'], 0)}**")
                    if rc6.button("Remove", key=f"rc_remove_row_{sel_tid}_{idx_ex}", width="stretch"):
                        extra_tranches_map[sel_tid] = [
                            item for j, item in enumerate(trust_extras) if j != idx_ex
                        ]
                        st.rerun()

        # Compact Tax Settings Expander (Collapsed by default)
        slab_cur = st.session_state.get("rc_tax_slab", 30.0)
        cess_cur = st.session_state.get("rc_include_cess", True)
        exit_cur = st.session_state.get("rc_include_exit_cg", True)
        tax_exp_lbl = (
            f"Tax Settings · Slab: {int(slab_cur)}%{' + 4% Cess' if cess_cur else ''} · "
            f"Exit Tax: {'Included' if exit_cur else 'Excluded'}"
        )
        with st.expander(tax_exp_lbl, expanded=False):
            tc1, tc2, tc3 = st.columns([1.0, 1.7, 1.3])
            with tc1:
                slab_rate_pct = st.selectbox(
                    "Marginal Tax Slab (%)",
                    options=[30.0, 20.0, 15.0, 10.0, 5.0, 0.0],
                    index=0,
                    format_func=lambda v: f"{int(v)}%",
                    key="rc_tax_slab",
                )
            with tc2:
                dividend_tax_mode = st.selectbox(
                    "Dividend Tax Mode",
                    options=[
                        "Exempt (FY27 Rule)",
                        "Auto (Taxable pre-Apr 2026 / Exempt FY27+)",
                        "Taxable at Slab (115BAA SPV)",
                    ],
                    index=0,
                    key="rc_div_tax_mode",
                )
            with tc3:
                include_cess = st.checkbox(
                    "Include 4% Health & Education Cess",
                    value=True,
                    key="rc_include_cess",
                )
                include_exit_cg_tax = st.checkbox(
                    "Include Exit Capital Gains Tax (MTM)",
                    value=True,
                    key="rc_include_exit_cg",
                )
                apply_ltcg_exemption = st.checkbox(
                    "Apply ₹1.25L Sec 112A LTCG Exemption",
                    value=False,
                    key="rc_apply_ltcg_ex",
                )

    all_tranches: List[Dict[str, Any]] = [
        {
            "purchase_date": init_date,
            "units": float(init_units),
            "purchase_price": float(init_price),
        },
        *trust_extras,
    ]
    tax_cfg = TaxConfig(
        slab_rate_pct=float(slab_rate_pct),
        include_cess=bool(include_cess),
        dividend_tax_mode=str(dividend_tax_mode),
        include_exit_cg_tax=bool(include_exit_cg_tax),
        apply_ltcg_exemption=bool(apply_ltcg_exemption),
    )

    res = calculate_personal_return(
        trust_id=sel_tid,
        tranches=all_tranches,
        tax_config=tax_cfg,
        prices_df=prices_df,
        dists_df=dists_df,
    )

    st.markdown("<div style='height:0.65rem;'></div>", unsafe_allow_html=True)

    # -----------------------------------------------------------------------
    # Plain-English Decision Summary Strip
    # -----------------------------------------------------------------------
    total_tax_inr = res["distribution_tax_inr"] + res["exit_cg_tax_inr"]
    units_disp = (
        f"{int(res['total_units']):,}"
        if float(res["total_units"]).is_integer()
        else f"{res['total_units']:,.2f}"
    )
    profit_word = "net profit" if res["post_tax_total_return_inr"] >= 0 else "net loss"
    irr_phrase = (
        f" — an annualized <strong>{res['post_tax_xirr_pct']:.1f}% post-tax IRR</strong>."
        if res["post_tax_xirr_pct"] is not None
        else "."
    )
    st.markdown(
        f"""
        <div class="decision-strip">
            You invested <strong>{_fmt_inr_ind(res['total_invested_inr'], 0)}</strong> in
            <strong>{html.escape(sel_trust_name)}</strong> ({units_disp} units @ avg ₹{res['weighted_avg_buy_price']:,.2f}).
            Today it is worth <strong>{_fmt_inr_ind(res['current_value_inr'], 0)}</strong> plus
            <strong>{_fmt_inr_ind(res['gross_cash_flow_inr'], 0)}</strong> received in cash payouts.
            After <strong>{_fmt_inr_ind(total_tax_inr, 0)}</strong> in estimated taxes, your {profit_word} is
            <strong>{_fmt_inr_ind(res['post_tax_total_return_inr'], 0, signed=True)} ({res['post_tax_total_return_pct']:+.1f}%)</strong>{irr_phrase}
        </div>
        """,
        unsafe_allow_html=True,
    )

    # -----------------------------------------------------------------------
    # 4 Equal-Height KPI Cards (Flush Bottom Alignment)
    # -----------------------------------------------------------------------
    kp1, kp2, kp3, kp4 = st.columns(4)
    pre_clr = EMERALD if res["pre_tax_total_return_inr"] >= 0 else ROSE
    post_clr = EMERALD if res["post_tax_total_return_inr"] >= 0 else ROSE
    xirr_val = (
        f"{res['post_tax_xirr_pct']:.1f}% p.a."
        if res["post_tax_xirr_pct"] is not None
        else "N/A"
    )
    xirr_sub = (
        f"Post-Tax · Pre-Tax IRR: {res['pre_tax_xirr_pct']:.1f}% p.a."
        if res["pre_tax_xirr_pct"] is not None
        else "Requires ≥ 15 holding days"
    )
    xirr_clr = (
        EMERALD
        if (res["post_tax_xirr_pct"] is not None and res["post_tax_xirr_pct"] >= 0)
        else (ROSE if res["post_tax_xirr_pct"] is not None else NAVY)
    )

    with kp1:
        st.markdown(
            f"""<div class="kpi-card-eq">
                <div class="kpi-label">Total Return (Pre-Tax)</div>
                <div class="kpi-value" style="color:{pre_clr}; font-size:21px;">
                    {_fmt_inr_ind(res['pre_tax_total_return_inr'], 0, signed=True)} ({res['pre_tax_total_return_pct']:+.1f}%)
                </div>
                <div class="kpi-sub">Value {_fmt_inr_ind(res['current_value_inr'], 0)} vs. Invested {_fmt_inr_ind(res['total_invested_inr'], 0)}</div>
            </div>""",
            unsafe_allow_html=True,
        )
    with kp2:
        st.markdown(
            f"""<div class="kpi-card-eq">
                <div class="kpi-label">Cash Flow Earned</div>
                <div class="kpi-value" style="font-size:22px;">{_fmt_inr_ind(res['gross_cash_flow_inr'], 0)}</div>
                <div class="kpi-sub">{_fmt_inr_ind(res['net_cash_flow_inr'], 0)} Post-Tax · {_fmt_inr_ind(res['distribution_tax_inr'], 0)} Payout Tax</div>
            </div>""",
            unsafe_allow_html=True,
        )
    with kp3:
        st.markdown(
            f"""<div class="kpi-card-eq">
                <div class="kpi-label">Post-Tax Return</div>
                <div class="kpi-value" style="color:{post_clr}; font-size:21px;">
                    {_fmt_inr_ind(res['post_tax_total_return_inr'], 0, signed=True)} ({res['post_tax_total_return_pct']:+.1f}%)
                </div>
                <div class="kpi-sub">After {_fmt_inr_ind(res['distribution_tax_inr'], 0)} Payout Tax + {_fmt_inr_ind(res['exit_cg_tax_inr'], 0)} Exit Tax</div>
            </div>""",
            unsafe_allow_html=True,
        )
    with kp4:
        st.markdown(
            f"""<div class="kpi-card-eq">
                <div class="kpi-label">Annualized IRR (XIRR)</div>
                <div class="kpi-value" style="color:{xirr_clr}; font-size:22px;">{xirr_val}</div>
                <div class="kpi-sub">{xirr_sub}</div>
            </div>""",
            unsafe_allow_html=True,
        )

    st.markdown("<div style='height:0.65rem;'></div>", unsafe_allow_html=True)

    # -----------------------------------------------------------------------
    # 3 Clean, Reader-Friendly Inner Sub-Tabs
    # -----------------------------------------------------------------------
    sub_ov, sub_cf, sub_det = st.tabs(["Overview", "Cash Flows", "IRR & Tax Details"])

    # --- SUB-TAB 1: Overview ---
    with sub_ov:
        with st.container(key="rc_overview_row"):
            ov_l, ov_r = st.columns([1.15, 1.0], gap="medium")

            with ov_l:
                with st.container(border=True, key="rc_ov_left_card"):
                    st.markdown(
                        "<div class='card-title'>How Your Return Adds Up</div>"
                        "<div class='card-sub'>Step-by-step bridge from invested capital to net post-tax value.</div>",
                        unsafe_allow_html=True,
                    )
                    net_post_val = res["total_invested_inr"] + res["post_tax_total_return_inr"]
                    wf_x = ["Invested", "Price Gain", "Cash Payouts", "Payout Tax", "Exit Tax", "Net Value"]
                    wf_y = [
                        res["total_invested_inr"],
                        res["unrealized_price_gain_inr"],
                        res["gross_cash_flow_inr"],
                        -res["distribution_tax_inr"],
                        -res["exit_cg_tax_inr"],
                        net_post_val,
                    ]
                    wf_text = [
                        _fmt_inr_ind(res["total_invested_inr"], 0),
                        _fmt_inr_ind(res["unrealized_price_gain_inr"], 0, signed=True),
                        _fmt_inr_ind(res["gross_cash_flow_inr"], 0, signed=True),
                        _fmt_inr_ind(-res["distribution_tax_inr"], 0) if res["distribution_tax_inr"] > 0.5 else "₹0",
                        _fmt_inr_ind(-res["exit_cg_tax_inr"], 0) if res["exit_cg_tax_inr"] > 0.5 else "₹0",
                        _fmt_inr_ind(net_post_val, 0),
                    ]
                    peak_y = max(
                        res["total_invested_inr"],
                        res["total_invested_inr"] + res["unrealized_price_gain_inr"],
                        res["total_invested_inr"] + res["unrealized_price_gain_inr"] + res["gross_cash_flow_inr"],
                        net_post_val,
                    )

                    fig_wf = go.Figure(
                        go.Waterfall(
                            orientation="v",
                            measure=["absolute", "relative", "relative", "relative", "relative", "total"],
                            x=wf_x,
                            y=wf_y,
                            text=wf_text,
                            textposition="outside",
                            textfont=dict(size=10.5, color=NAVY),
                            connector=dict(line=dict(color="#CBD5E1", width=1.2, dash="dot")),
                            increasing=dict(marker=dict(color=EMERALD)),
                            decreasing=dict(marker=dict(color=ROSE)),
                            totals=dict(marker=dict(color=NAVY)),
                            hovertemplate="<b>%{x}</b><br>%{text}<extra></extra>",
                        )
                    )
                    fig_wf.update_layout(
                        height=430,
                        margin=dict(l=45, r=15, t=22, b=36),
                        paper_bgcolor="rgba(0,0,0,0)",
                        plot_bgcolor="rgba(0,0,0,0)",
                        yaxis=dict(
                            title="Amount (₹)",
                            range=[0, max(peak_y * 1.15, 100.0)],
                            gridcolor="#E2E8F0",
                        ),
                        xaxis=dict(showgrid=False),
                        showlegend=False,
                    )
                    st.plotly_chart(fig_wf, width="stretch", config={"displayModeBar": False})

            with ov_r:
                with st.container(border=True, key="rc_ov_right_card"):
                    st.markdown(
                        "<div class='card-title'>Simple Return &amp; Tax Summary</div>"
                        "<div class='card-sub'>Pre-tax profits, Indian pass-through tax impact, and net IRR.</div>",
                        unsafe_allow_html=True,
                    )
                    st.markdown(_render_simple_summary_html(res, tax_cfg), unsafe_allow_html=True)

    # --- SUB-TAB 2: Cash Flows ---
    with sub_cf:
        ledger_df: pd.DataFrame = res["distribution_ledger_df"]
        if ledger_df.empty:
            st.info(
                "No cash payouts have occurred since your purchase date. "
                "Select an earlier purchase date to see historical distributions received."
            )
        else:
            with st.container(border=True):
                st.markdown(
                    "<div class='card-title'>Cash Payouts Received by Date (₹)</div>"
                    "<div class='card-sub'>Actual rupee payouts received across units held strictly before each ex-date.</div>",
                    unsafe_allow_html=True,
                )
                x_dts = [d.strftime("%b %Y") for d in ledger_df["ex_date"].tolist()]
                fig_rcf = go.Figure()
                fig_rcf.add_trace(go.Bar(x=x_dts, y=ledger_df["interest_inr"], name="Interest", marker_color=TAX_INTEREST))
                fig_rcf.add_trace(go.Bar(x=x_dts, y=ledger_df["dividend_inr"], name="Dividend", marker_color=TAX_DIVIDEND))
                fig_rcf.add_trace(go.Bar(x=x_dts, y=ledger_df["cap_repay_inr"], name="Cap Repay", marker_color=TAX_CAP_REPAY))
                fig_rcf.add_trace(go.Bar(x=x_dts, y=ledger_df["other_inr"], name="Other", marker_color=TAX_OTHER))
                fig_rcf.add_trace(
                    go.Scatter(
                        x=x_dts,
                        y=ledger_df["gross_cash_flow_inr"],
                        mode="text",
                        text=[_fmt_inr_ind(v, 0) for v in ledger_df["gross_cash_flow_inr"]],
                        textposition="top center",
                        textfont=dict(size=10.5, color=NAVY),
                        showlegend=False,
                        hoverinfo="skip",
                    )
                )
                max_cf_y = float(ledger_df["gross_cash_flow_inr"].max()) * 1.18
                fig_rcf.update_layout(
                    barmode="stack",
                    height=320,
                    margin=dict(l=52, r=16, t=38, b=36),
                    paper_bgcolor="rgba(0,0,0,0)",
                    plot_bgcolor="rgba(0,0,0,0)",
                    xaxis=dict(title="Ex-Date", type="category"),
                    yaxis=dict(
                        title="Gross Cash Received (₹)",
                        range=[0, max(max_cf_y, 10.0)],
                        gridcolor="#E2E8F0",
                    ),
                    legend=dict(
                        traceorder="normal",
                        orientation="h",
                        yanchor="bottom",
                        y=1.03,
                        xanchor="left",
                        x=0,
                    ),
                )
                st.plotly_chart(fig_rcf, width="stretch", config={"displayModeBar": False})

                st.markdown("<div style='height:0.35rem;'></div>", unsafe_allow_html=True)

                led_desc = ledger_df.sort_values("ex_date", ascending=False).copy()
                led_disp = pd.DataFrame(
                    {
                        "Ex-Date": led_desc["ex_date"].map(lambda d: d.isoformat()),
                        "Units Held": led_desc["eligible_units"].map(
                            lambda v: int(v) if float(v).is_integer() else round(float(v), 2)
                        ),
                        "Payout/Unit": led_desc["dpu_inr"].map(lambda v: _fmt_inr(v, 2)),
                        "Interest": led_desc["interest_inr"].map(lambda v: _fmt_inr_ind(v, 2, zero_as_dash=True)),
                        "Dividend": led_desc["dividend_inr"].map(lambda v: _fmt_inr_ind(v, 2, zero_as_dash=True)),
                        "Cap Repay": led_desc["cap_repay_inr"].map(lambda v: _fmt_inr_ind(v, 2, zero_as_dash=True)),
                        "Gross Cash": led_desc["gross_cash_flow_inr"].map(lambda v: _fmt_inr_ind(v, 2)),
                        "Tax": led_desc["dist_tax_inr"].map(lambda v: _fmt_inr_ind(v, 2, zero_as_dash=True)),
                        "Net Cash": led_desc["net_cash_flow_inr"].map(lambda v: _fmt_inr_ind(v, 2)),
                    }
                )
                st.dataframe(
                    led_disp,
                    width="stretch",
                    hide_index=True,
                    column_config={
                        "Ex-Date": st.column_config.TextColumn("Ex-Date", width=96),
                        "Units Held": st.column_config.NumberColumn("Units Held", width=78),
                        "Payout/Unit": st.column_config.TextColumn("Payout/Unit", width=84),
                        "Interest": st.column_config.TextColumn("Interest", width=86),
                        "Dividend": st.column_config.TextColumn("Dividend", width=86),
                        "Cap Repay": st.column_config.TextColumn("Cap Repay", width=86),
                        "Gross Cash": st.column_config.TextColumn("Gross Cash", width=92),
                        "Tax": st.column_config.TextColumn("Tax", width=80),
                        "Net Cash": st.column_config.TextColumn("Net Cash", width=92),
                    },
                )

    # --- SUB-TAB 3: IRR & Tax Details ---
    with sub_det:
        pre_x = res["pre_tax_xirr_pct"]
        post_x = res["post_tax_xirr_pct"]
        tax_drag_pct = (pre_x - post_x) if (pre_x is not None and post_x is not None) else None

        # Card A — IRR Comparison & Excel Audit Download
        with st.container(border=True):
            st.markdown(
                "<div class='card-title'>IRR Summary &amp; Live Excel Audit Export</div>"
                "<div class='card-sub'>Compare Pre-Tax vs. Post-Tax XIRR and download a 2-sheet workbook with live Excel <code>=XIRR()</code> formulas.</div>",
                unsafe_allow_html=True,
            )
            ic1, ic2, ic3, ic4, ic5 = st.columns([1.0, 1.0, 1.0, 1.0, 1.55], vertical_alignment="center")
            with ic1:
                st.markdown(
                    f"""<div class="inline-kpi">
                        <div class="inline-kpi-label">Pre-Tax IRR</div>
                        <div class="inline-kpi-val">{f'{pre_x:.2f}%' if pre_x is not None else 'N/A'}</div>
                    </div>""",
                    unsafe_allow_html=True,
                )
            with ic2:
                st.markdown(
                    f"""<div class="inline-kpi">
                        <div class="inline-kpi-label">Post-Tax IRR</div>
                        <div class="inline-kpi-val" style="color:{EMERALD if (post_x is not None and post_x >= 0) else NAVY};">
                            {f'{post_x:.2f}%' if post_x is not None else 'N/A'}
                        </div>
                    </div>""",
                    unsafe_allow_html=True,
                )
            with ic3:
                st.markdown(
                    f"""<div class="inline-kpi">
                        <div class="inline-kpi-label">Tax Impact (Drag)</div>
                        <div class="inline-kpi-val" style="color:{ROSE if (tax_drag_pct and tax_drag_pct > 0) else NAVY};">
                            {f'-{tax_drag_pct:.2f}%' if tax_drag_pct is not None else '—'}
                        </div>
                    </div>""",
                    unsafe_allow_html=True,
                )
            with ic4:
                st.markdown(
                    f"""<div class="inline-kpi">
                        <div class="inline-kpi-label">Yield on Your Cost</div>
                        <div class="inline-kpi-val">{res['effective_yield_on_cost_pct']:.2f}%</div>
                    </div>""",
                    unsafe_allow_html=True,
                )
            with ic5:
                personal_xlsx_bytes = build_personal_return_excel(
                    calc_result=res,
                    trust_name=sel_trust_name,
                    tax_config=tax_cfg,
                )
                st.download_button(
                    label="Download Personal Return & XIRR Audit (.xlsx)",
                    data=personal_xlsx_bytes,
                    file_name=f"Personal_XIRR_Audit_{sel_tid.upper()}_{datetime.now().strftime('%Y%m%d')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    width="stretch",
                    key="rc_download_personal_excel",
                )

        st.markdown("<div style='height:0.65rem;'></div>", unsafe_allow_html=True)

        # Card B — Purchase-by-Purchase Tax Breakdown (Zero Horizontal Scroll)
        with st.container(border=True):
            st.markdown(
                "<div class='card-title'>Purchase-by-Purchase Tax Breakdown</div>"
                "<div class='card-sub'>Adjusted Cost/Unit reflects untaxed Capital Repayment reduction u/s 48; STCL automatically offsets LTCG u/s 70 on simultaneous exit.</div>",
                unsafe_allow_html=True,
            )
            tr_df = res["tranche_summary_df"].copy()
            tr_disp = pd.DataFrame(
                {
                    "Purchase": tr_df["tranche_num"].astype(int),
                    "Date": tr_df["purchase_date"].map(lambda d: d.isoformat()),
                    "Units": tr_df["units"].map(lambda v: int(v) if float(v).is_integer() else round(float(v), 2)),
                    "Buy Price": tr_df["purchase_price_inr"].map(lambda v: _fmt_inr(v, 2)),
                    "Invested": tr_df["invested_inr"].map(lambda v: _fmt_inr_ind(v, 0)),
                    "Adj. Cost/U": tr_df["adjusted_coa_per_unit_inr"].map(lambda v: _fmt_inr(v, 2)),
                    "Current Val": tr_df["current_value_inr"].map(lambda v: _fmt_inr_ind(v, 0)),
                    "Holding": tr_df["holding_days"].map(lambda d: f"{int(d)}d"),
                    "Tax Type": tr_df["gain_type"].map(
                        lambda g: "LTCG 12.5%" if g == "LTCG" else "STCG 20%"
                    ),
                    "Taxable Gain": tr_df["taxable_gain_inr"].map(lambda v: _fmt_inr_ind(v, 0, signed=True)),
                }
            )
            tr_styled = tr_disp.style.map(_color_cf_cell, subset=["Taxable Gain"])
            st.dataframe(
                tr_styled,
                width="stretch",
                hide_index=True,
                column_config={
                    "Purchase": st.column_config.NumberColumn("Purchase", format="%d", width=68),
                    "Date": st.column_config.TextColumn("Date", width=94),
                    "Units": st.column_config.NumberColumn("Units", width=62),
                    "Buy Price": st.column_config.TextColumn("Buy Price", width=82),
                    "Invested": st.column_config.TextColumn("Invested", width=90),
                    "Adj. Cost/U": st.column_config.TextColumn("Adj. Cost/U", width=86),
                    "Current Val": st.column_config.TextColumn("Current Val", width=92),
                    "Holding": st.column_config.TextColumn("Holding", width=66),
                    "Tax Type": st.column_config.TextColumn("Tax Type", width=88),
                    "Taxable Gain": st.column_config.TextColumn("Taxable Gain", width=96),
                },
            )

        st.markdown("<div style='height:0.65rem;'></div>", unsafe_allow_html=True)

        # Card C — Exact IRR Cash Flow Schedule
        with st.container(border=True):
            st.markdown(
                "<div class='card-title'>Exact IRR Cash Flow Schedule</div>"
                "<div class='card-sub'>Every purchase outflow (rose) and net cash inflow / terminal value (emerald) fed directly into the 365-day XIRR equation.</div>",
                unsafe_allow_html=True,
            )
            x_df: pd.DataFrame = res["xirr_schedule_df"].copy()
            x_disp = pd.DataFrame(
                {
                    "Date": x_df["date"].map(lambda d: d.isoformat()),
                    "Event": x_df["event_type"],
                    "Description": x_df["description"],
                    "Pre-Tax Cash Flow": x_df["pre_tax_cf_inr"].map(
                        lambda v: _fmt_inr_ind(v, 2, signed=True)
                    ),
                    "Post-Tax Cash Flow": x_df["post_tax_cf_inr"].map(
                        lambda v: _fmt_inr_ind(v, 2, signed=True)
                    ),
                }
            )
            x_styled = x_disp.style.map(
                _color_cf_cell,
                subset=["Pre-Tax Cash Flow", "Post-Tax Cash Flow"],
            )
            st.dataframe(
                x_styled,
                width="stretch",
                hide_index=True,
                column_config={
                    "Date": st.column_config.TextColumn("Date", width=98),
                    "Event": st.column_config.TextColumn("Event", width=134),
                    "Description": st.column_config.TextColumn("Description", width=330),
                    "Pre-Tax Cash Flow": st.column_config.TextColumn("Pre-Tax Cash Flow", width=142),
                    "Post-Tax Cash Flow": st.column_config.TextColumn("Post-Tax Cash Flow", width=142),
                },
            )
            st.markdown(
                "<div style='font-size:0.78rem; color:#475569; margin-top:0.55rem; line-height:1.45;'>"
                "<strong>Indian Tax Basis Note:</strong> Untaxed Capital Repayment distributions reduce each purchase's Cost of Acquisition under Section 48 (increasing taxable capital gain upon exit). "
                "Under Section 70 intra-head set-off rules, Short-Term Capital Loss (STCL) offsets Long-Term Capital Gain (LTCG) on simultaneous exit, whereas Long-Term Capital Loss (LTCL) cannot offset STCG.</div>",
                unsafe_allow_html=True,
            )


# ---------------------------------------------------------------------------
# Main Application Layout
# ---------------------------------------------------------------------------
def main() -> None:
    if not DB_PATH.exists():
        st.error(
            f"SQLite database not found at `{DB_PATH}`. "
            "Run `python -m src.fetch_data` locally to generate the database."
        )
        st.stop()

    db_mtime, profiles_mtime = _get_data_mtimes()
    trusts_df, prices_df, dists_df, metrics_df, tri_panel_df = load_dashboard_data(
        db_mtime, profiles_mtime
    )

    reit_count = int((metrics_df["category"] == "REIT").sum())
    invit_count = int((metrics_df["category"] == "InvIT").sum())
    latest_trade_date = str(metrics_df["price_date"].dropna().max())
    last_updated_utc = str(trusts_df["last_updated_utc"].dropna().max())
    nse_dist_total = int((dists_df["source"] == "nse_corp_actions").sum())

    # -----------------------------------------------------------------------
    # Dark-Navy Sidebar
    # -----------------------------------------------------------------------
    with st.sidebar:
        st.markdown(
            f"""
            <div class="sidebar-brand">
                <div class="sidebar-brand-title">Indian REIT &amp; InvIT Analytics</div>
                <div class="sidebar-brand-sub">
                    {reit_count} REITs · {invit_count} InvITs · Official NSE Distributions
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )
        st.markdown(
            f"""
            <div class="sidebar-pill"><span>Data As-Of</span><strong>{latest_trade_date}</strong></div>
            <div class="sidebar-pill"><span>Risk-Free Rate</span><strong>{RISK_FREE_RATE * 100:.2f}%</strong></div>
            <div class="sidebar-pill"><span>NSE Verified Payouts</span><strong>{nse_dist_total} / {len(dists_df)}</strong></div>
            """,
            unsafe_allow_html=True,
        )
        st.markdown("<hr/>", unsafe_allow_html=True)

        st.markdown(
            """
            <div class="sidebar-section-label">Composite Score Weighting</div>
            <div class="weight-row"><span>TTM / Ann. Yield</span><span>30%</span></div>
            <div class="weight-row"><span>NAV Discount / Value</span><span>25%</span></div>
            <div class="weight-row"><span>Low Net Debt / GAV</span><span>20%</span></div>
            <div class="weight-row"><span>1Y Sharpe Ratio</span><span>15%</span></div>
            <div class="weight-row"><span>Operational Visibility</span><span>10%</span></div>
            <div style="font-size:0.71rem; color:#94A3B8; margin-top:0.45rem; line-height:1.38;">
                Weights dynamically re-normalize when a metric is unavailable (e.g., recent IPOs).
                Operational Visibility is ranked within each category (Occupancy for REITs; Residual Life for InvITs).
            </div>
            """,
            unsafe_allow_html=True,
        )

        st.markdown("<hr/>", unsafe_allow_html=True)
        with st.expander("Auto-Refresh & Data Sync", expanded=False):
            st.markdown(
                f"""
                <div style="font-size:0.74rem; color:#CBD5E1; line-height:1.48; margin-bottom:0.55rem;">
                    <div><strong>Price Sync Schedule:</strong> Mon–Fri, 6:12 PM IST (GitHub Actions)</div>
                    <div style="margin-top:0.28rem;"><strong>Published NAV Updates:</strong> Half-Yearly / Quarterly (SEBI Filings via <code>trust_profiles.json</code>)</div>
                    <div style="margin-top:0.28rem;"><strong>Latest Trading Date:</strong> {latest_trade_date}</div>
                </div>
                """,
                unsafe_allow_html=True,
            )
            if st.button(
                "Refresh Latest Prices Now",
                key="sidebar_refresh_prices_btn",
                width="stretch",
            ):
                with st.spinner("Refreshing latest NSE/BSE prices..."):
                    try:
                        fetch_data(mode="daily")
                    except Exception as exc:
                        st.warning(f"Refresh skipped cleanly (existing data preserved): {exc}")
                    else:
                        st.cache_data.clear()
                        st.rerun()
            st.markdown(
                f"<div style='font-size:0.69rem; color:#94A3B8; margin-top:0.4rem;'>Last DB sync: {last_updated_utc}</div>",
                unsafe_allow_html=True,
            )

    # -----------------------------------------------------------------------
    # Deep-Navy Top Hero Banner
    # -----------------------------------------------------------------------
    st.markdown(
        f"""
        <div class="hero-banner">
            <div>
                <div class="hero-title">Indian Listed REIT &amp; InvIT Analytics</div>
                <div class="hero-subtitle">
                    NSE/BSE Institutional Screener · Distribution-Adjusted Total Returns &amp; Tax-Split Attribution
                </div>
            </div>
            <div class="hero-pills">
                <div class="hero-pill">Latest Trade: <strong>{latest_trade_date}</strong></div>
                <div class="hero-pill">Active Trusts: <strong>{len(metrics_df)}</strong> ({reit_count} REIT · {invit_count} InvIT)</div>
                <div class="hero-pill">Source: <strong>NSE + YF SQLite</strong></div>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    # -----------------------------------------------------------------------
    # Proportional Connected Top Filter Bar (Single #FFFFFF Card)
    # -----------------------------------------------------------------------
    with st.container(border=True):
        fc1, fc2, fc3, fc4 = st.columns([1.6, 1.3, 1.3, 1.4], vertical_alignment="bottom")
        with fc1:
            asset_choice = st.segmented_control(
                "Asset Class",
                options=["All", "REITs", "InvITs"],
                default="All",
                key="global_asset_class",
            )
            asset_class = asset_choice or "All"
        with fc2:
            sub_sector = st.selectbox(
                "Sub-Sector",
                options=[
                    "All Sub-Sectors",
                    "Commercial Office",
                    "Retail Malls",
                    "Power Transmission",
                    "Roads & Highways",
                ],
                index=0,
                key="global_sub_sector",
            )
        with fc3:
            sort_by = st.selectbox(
                "Sort By",
                options=[
                    "Composite Score",
                    "TTM/Ann Yield",
                    "1Y Total Return",
                    "3Y TR CAGR",
                    "NAV Discount",
                    "Net Debt / GAV",
                ],
                index=0,
                key="global_sort_by",
            )
        with fc4:
            search_text = st.text_input(
                "Quick Search",
                placeholder="Search trust or ticker...",
                key="global_search",
            )

    filtered_df = _apply_filters_and_rank(
        metrics_df=metrics_df,
        asset_class=asset_class,
        sub_sector=sub_sector,
        sort_by=sort_by,
        search_text=search_text,
    )

    # -----------------------------------------------------------------------
    # Zero-Scroll 6-Tab Navigation Bar
    # -----------------------------------------------------------------------
    tab1, tab2, tab3, tab4, tab5, tab6 = st.tabs(
        [
            "Yield & Returns",
            "Valuation & Risk",
            "Payouts & Tax",
            "Compare",
            "Return Calculator",
            "Data & Excel",
        ]
    )

    # =======================================================================
    # TAB 1 — Yield & Returns
    # =======================================================================
    with tab1:
        if filtered_df.empty:
            st.warning("No trusts match the active filter criteria. Adjust filters above.")
        else:
            f_reits = int((filtered_df["category"] == "REIT").sum())
            f_invits = int((filtered_df["category"] == "InvIT").sum())
            med_yield = filtered_df["annualized_yield_pct"].median()
            med_tr1y = filtered_df["tr_1y_cagr_pct"].median()
            med_nav_pd = filtered_df["nav_premium_discount_pct"].median()

            k1, k2, k3, k4 = st.columns(4)
            with k1:
                st.markdown(
                    f"""<div class="kpi-card">
                        <div class="kpi-label">Active Trusts</div>
                        <div class="kpi-value">{len(filtered_df)}</div>
                        <div class="kpi-sub">{f_reits} REITs · {f_invits} InvITs in view</div>
                    </div>""",
                    unsafe_allow_html=True,
                )
            with k2:
                st.markdown(
                    f"""<div class="kpi-card">
                        <div class="kpi-label">Median TTM / Ann. Yield</div>
                        <div class="kpi-value">{_fmt_pct(med_yield, decimals=2)}</div>
                        <div class="kpi-sub">Pre-tax cash distribution run-rate</div>
                    </div>""",
                    unsafe_allow_html=True,
                )
            with k3:
                tr_color = EMERALD if (not _is_nan(med_tr1y) and med_tr1y >= 0) else ROSE
                st.markdown(
                    f"""<div class="kpi-card">
                        <div class="kpi-label">Median 1Y Total Return</div>
                        <div class="kpi-value" style="color:{tr_color};">{_fmt_pct(med_tr1y, signed=True, decimals=1)}</div>
                        <div class="kpi-sub">Price + reinvested distributions</div>
                    </div>""",
                    unsafe_allow_html=True,
                )
            with k4:
                pd_color = EMERALD if (not _is_nan(med_nav_pd) and med_nav_pd < 0) else NAVY
                st.markdown(
                    f"""<div class="kpi-card">
                        <div class="kpi-label">Median NAV Prem / Disc</div>
                        <div class="kpi-value" style="color:{pd_color};">{_fmt_pct(med_nav_pd, signed=True, decimals=1)}</div>
                        <div class="kpi-sub">Spot close vs. H1 FY27 SEBI NAV</div>
                    </div>""",
                    unsafe_allow_html=True,
                )

            st.markdown("<div style='height:0.75rem;'></div>", unsafe_allow_html=True)

            # Slim Zero-Scroll Screener Table
            t1_disp = pd.DataFrame(
                {
                    "Rank": filtered_df["display_rank"].astype(int),
                    "Trust": filtered_df["short_name"],
                    "Cat": filtered_df["category"],
                    "Price (₹)": filtered_df["latest_price_inr"].map(lambda v: _fmt_inr(v, 2)),
                    "Yield": [
                        f"{float(r['annualized_yield_pct']):.2f}%*"
                        if bool(r["is_partial_ttm"])
                        else _fmt_pct(r["ttm_yield_pct"], decimals=2)
                        for _, r in filtered_df.iterrows()
                    ],
                    "1M": filtered_df["price_ret_1m_pct"].map(lambda v: _fmt_pct(v, signed=True, decimals=1)),
                    "3M": filtered_df["price_ret_3m_pct"].map(lambda v: _fmt_pct(v, signed=True, decimals=1)),
                    "6M": filtered_df["price_ret_6m_pct"].map(lambda v: _fmt_pct(v, signed=True, decimals=1)),
                    "1Y Price": filtered_df["price_return_1y_pct"].map(lambda v: _fmt_pct(v, signed=True, decimals=1)),
                    "1Y Total": filtered_df["tr_1y_cagr_pct"].map(lambda v: _fmt_pct(v, signed=True, decimals=1)),
                    "3Y CAGR": filtered_df["tr_3y_cagr_pct"].map(lambda v: _fmt_pct(v, signed=True, decimals=1)),
                }
            )
            ret_cols = ["1M", "3M", "6M", "1Y Price", "1Y Total", "3Y CAGR"]
            t1_styled = t1_disp.style.map(_color_signed_cell, subset=ret_cols)

            with st.container(border=True):
                st.markdown(
                    "<div class='card-title'>Institutional Yield &amp; Total Return Screener</div>"
                    "<div class='card-sub'>Click any row to open the Trust Profile modal with TRI attribution and recent NSE payouts.</div>",
                    unsafe_allow_html=True,
                )
                sel_event = st.dataframe(
                    t1_styled,
                    width="stretch",
                    hide_index=True,
                    selection_mode="single-row",
                    on_select="rerun",
                    key="tab1_screener_df",
                    column_config={
                        "Rank": st.column_config.NumberColumn("Rank", format="%d", width=54),
                        "Trust": st.column_config.TextColumn("Trust", width=155),
                        "Cat": st.column_config.TextColumn("Cat", width=62),
                        "Price (₹)": st.column_config.TextColumn("Price (₹)", width=88),
                        "Yield": st.column_config.TextColumn("Yield", width=80),
                        "1M": st.column_config.TextColumn("1M", width=68),
                        "3M": st.column_config.TextColumn("3M", width=68),
                        "6M": st.column_config.TextColumn("6M", width=68),
                        "1Y Price": st.column_config.TextColumn("1Y Price", width=78),
                        "1Y Total": st.column_config.TextColumn("1Y Total", width=78),
                        "3Y CAGR": st.column_config.TextColumn("3Y CAGR", width=78),
                    },
                )
                caption_parts = ["Click any row above to launch the interactive Trust Profile modal."]
                if filtered_df["is_partial_ttm"].any():
                    partial_list = ", ".join(
                        f"{r['short_name']} ({int(r['ttm_dist_count'])}Q realized {float(r['ttm_yield_pct']):.2f}% → {float(r['annualized_yield_pct']):.2f}% annualized)"
                        for _, r in filtered_df[filtered_df["is_partial_ttm"]].iterrows()
                    )
                    caption_parts.append(f"* Partial-year annualized yield (< 350 listing days): {partial_list}.")
                st.caption(" ".join(caption_parts))

            # Compact accessible fallback trigger directly below table
            st.markdown("<div style='height:0.35rem;'></div>", unsafe_allow_html=True)
            fb1, fb2, _ = st.columns([1.8, 0.9, 2.5], vertical_alignment="bottom")
            with fb1:
                fallback_trust_name = st.selectbox(
                    "Inspect Trust Profile",
                    options=filtered_df["short_name"].tolist(),
                    key="tab1_fallback_profile_select",
                )
            with fb2:
                open_fallback_btn = st.button(
                    "Open Profile",
                    width="stretch",
                    key="tab1_open_profile_btn",
                )

            # Strict modal state guard
            selected_rows = (
                sel_event.selection.rows
                if sel_event is not None and hasattr(sel_event, "selection")
                else []
            )
            modal_target_id: Optional[str] = None
            if open_fallback_btn:
                match = filtered_df[filtered_df["short_name"] == fallback_trust_name]
                if not match.empty:
                    modal_target_id = str(match.iloc[0]["trust_id"])
            elif selected_rows:
                r_idx = int(selected_rows[0])
                if 0 <= r_idx < len(filtered_df):
                    clicked_id = str(filtered_df.iloc[r_idx]["trust_id"])
                    sig = (clicked_id, r_idx)
                    if st.session_state.get("last_opened_row_sig") != sig:
                        st.session_state["last_opened_row_sig"] = sig
                        modal_target_id = clicked_id
            else:
                st.session_state["last_opened_row_sig"] = None

            if modal_target_id is not None:
                t_match = metrics_df[metrics_df["trust_id"] == modal_target_id]
                if not t_match.empty:
                    render_trust_profile_modal(t_match.iloc[0], tri_panel_df, dists_df)

    # =======================================================================
    # TAB 2 — Valuation & Risk
    # =======================================================================
    with tab2:
        if filtered_df.empty:
            st.warning("No trusts match the active filter criteria.")
        else:
            # Context-aware column selection: omit Cat when single-category, omit WALE for InvITs-only
            show_cat = asset_class == "All"
            show_wale = asset_class != "InvITs"

            t2_data: Dict[str, Any] = {
                "Rank": filtered_df["display_rank"].astype(int),
                "Trust": filtered_df["short_name"],
            }
            t2_col_cfg: Dict[str, Any] = {
                "Rank": st.column_config.NumberColumn("Rank", format="%d", width=52),
                "Trust": st.column_config.TextColumn("Trust", width=150),
            }
            if show_cat:
                t2_data["Cat"] = filtered_df["category"]
                t2_col_cfg["Cat"] = st.column_config.TextColumn("Cat", width=58)

            t2_data["NAV (₹)"] = filtered_df["published_nav_inr"].map(lambda v: _fmt_inr(v, 2))
            t2_data["Prem/Disc"] = filtered_df["nav_premium_discount_pct"].map(
                lambda v: _fmt_pct(v, signed=True, decimals=1)
            )
            t2_data["Debt/GAV"] = filtered_df["net_debt_to_gav_pct"].map(
                lambda v: _fmt_pct(v, decimals=1)
            )
            t2_data["Occ / Life"] = [
                f"{float(r['operational_metric_value']):.1f}%"
                if r["category"] == "REIT"
                else f"{float(r['operational_metric_value']):.1f}y"
                for _, r in filtered_df.iterrows()
            ]
            t2_col_cfg.update(
                {
                    "NAV (₹)": st.column_config.TextColumn("NAV (₹)", width=84),
                    "Prem/Disc": st.column_config.TextColumn("Prem/Disc", width=80),
                    "Debt/GAV": st.column_config.TextColumn("Debt/GAV", width=76),
                    "Occ / Life": st.column_config.TextColumn("Occ / Life", width=78),
                }
            )
            if show_wale:
                t2_data["WALE"] = filtered_df["wale_years"].map(
                    lambda v: "—" if _is_nan(v) else f"{float(v):.1f}y"
                )
                t2_col_cfg["WALE"] = st.column_config.TextColumn("WALE", width=62)

            t2_data["Vol"] = filtered_df["annualized_volatility_pct"].map(
                lambda v: _fmt_pct(v, decimals=1)
            )
            t2_data["Sharpe"] = filtered_df["sharpe_ratio"].map(lambda v: _fmt_num(v, 2))
            t2_data["Max DD"] = filtered_df["max_drawdown_1y_pct"].map(
                lambda v: _fmt_pct(v, signed=True, decimals=1)
            )
            t2_data["Score"] = filtered_df["composite_score"].map(lambda v: _fmt_num(v, 1))
            t2_col_cfg.update(
                {
                    "Vol": st.column_config.TextColumn("Vol", width=64),
                    "Sharpe": st.column_config.TextColumn("Sharpe", width=66),
                    "Max DD": st.column_config.TextColumn("Max DD", width=74),
                    "Score": st.column_config.TextColumn("Score", width=62),
                }
            )

            t2_disp = pd.DataFrame(t2_data)
            t2_styled = (
                t2_disp.style
                .map(_color_nav_discount_cell, subset=["Prem/Disc"])
                .map(_color_signed_cell, subset=["Max DD"])
            )

            with st.container(border=True):
                st.markdown(
                    "<div class='card-title'>Valuation, Leverage &amp; Risk Matrix</div>"
                    "<div class='card-sub'>SEBI H1 FY27 NAV premium/discount, Net Debt/GAV, operational visibility, and trailing 1Y TRI risk metrics.</div>",
                    unsafe_allow_html=True,
                )
                st.dataframe(
                    t2_styled,
                    width="stretch",
                    hide_index=True,
                    column_config=t2_col_cfg,
                )

            st.markdown("<div style='height:0.65rem;'></div>", unsafe_allow_html=True)

            q_col1, q_col2 = st.columns(2)

            # Chart 1: Valuation vs. Yield Quadrant
            with q_col1:
                with st.container(border=True):
                    st.markdown(
                        "<div class='card-title'>Valuation vs. Yield Quadrant</div>"
                        "<div class='card-sub'>NAV Premium/Discount (%) vs. TTM / Annualized Yield (%)</div>",
                        unsafe_allow_html=True,
                    )
                    val_pts = filtered_df.dropna(
                        subset=["nav_premium_discount_pct", "annualized_yield_pct"]
                    )
                    fig_val = go.Figure()
                    if not val_pts.empty:
                        x_lo = min(float(val_pts["nav_premium_discount_pct"].min()) - 6.0, -8.0)
                        x_hi = max(float(val_pts["nav_premium_discount_pct"].max()) + 6.0, 8.0)
                        y_lo = max(0.0, float(val_pts["annualized_yield_pct"].min()) - 1.2)
                        y_hi = float(val_pts["annualized_yield_pct"].max()) + 1.5

                        # Subtle light-emerald discount territory (x < 0)
                        fig_val.add_vrect(
                            x0=x_lo,
                            x1=0.0,
                            fillcolor="rgba(16, 185, 129, 0.05)",
                            layer="below",
                            line_width=0,
                        )
                        fig_val.add_vline(
                            x=0.0,
                            line_width=1.4,
                            line_dash="dash",
                            line_color="#64748B",
                        )

                        for cat_name, clr in (("REIT", REIT_BLUE), ("InvIT", INVIT_TEAL)):
                            sub = val_pts[val_pts["category"] == cat_name]
                            if not sub.empty:
                                tpos = _smart_scatter_text_positions(
                                    sub, "nav_premium_discount_pct", "annualized_yield_pct", 5.5, 1.3
                                )
                                fig_val.add_trace(
                                    go.Scatter(
                                        x=sub["nav_premium_discount_pct"],
                                        y=sub["annualized_yield_pct"],
                                        mode="markers+text",
                                        name=cat_name,
                                        text=sub["short_name"],
                                        textposition=tpos,
                                        cliponaxis=False,
                                        textfont=dict(size=10.5, color="#1E293B"),
                                        marker=dict(
                                            size=11,
                                            color=clr,
                                            line=dict(width=1.3, color="#FFFFFF"),
                                        ),
                                        hovertemplate=(
                                            "<b>%{text}</b><br>"
                                            "Prem/Disc to NAV: %{x:+.1f}%<br>"
                                            "Yield: %{y:.2f}%<extra></extra>"
                                        ),
                                    )
                                )

                        fig_val.add_annotation(
                            x=0.22,
                            xref="paper",
                            y=1.07,
                            yref="paper",
                            text="← Discount to NAV",
                            showarrow=False,
                            font=dict(size=11, color=EMERALD),
                        )
                        fig_val.add_annotation(
                            x=0.78,
                            xref="paper",
                            y=1.07,
                            yref="paper",
                            text="Premium to NAV →",
                            showarrow=False,
                            font=dict(size=11, color=ROSE),
                        )
                        fig_val.update_layout(
                            height=400,
                            margin=dict(l=55, r=30, t=45, b=50),
                            paper_bgcolor="rgba(0,0,0,0)",
                            plot_bgcolor="rgba(0,0,0,0)",
                            xaxis=dict(
                                title="Prem / Disc to Published NAV (%)",
                                range=[x_lo, x_hi],
                                gridcolor="#E2E8F0",
                                zeroline=False,
                            ),
                            yaxis=dict(
                                title="TTM / Annualized Yield (%)",
                                range=[y_lo, y_hi],
                                gridcolor="#E2E8F0",
                                zeroline=False,
                            ),
                            legend=dict(
                                traceorder="normal",
                                orientation="h",
                                yanchor="top",
                                y=-0.16,
                                xanchor="center",
                                x=0.5,
                            ),
                        )
                    st.plotly_chart(fig_val, width="stretch", config={"displayModeBar": False})

            # Chart 2: 1Y Risk-Return Frontier
            with q_col2:
                with st.container(border=True):
                    st.markdown(
                        "<div class='card-title'>1Y Risk–Return Frontier</div>"
                        "<div class='card-sub'>Annualized Volatility (%) vs. Reinvested 1Y Total Return (%)</div>",
                        unsafe_allow_html=True,
                    )
                    rr_pts = filtered_df.dropna(
                        subset=["annualized_volatility_pct", "tr_1y_cagr_pct"]
                    )
                    fig_rr = go.Figure()
                    if not rr_pts.empty:
                        x_lo = max(0.0, float(rr_pts["annualized_volatility_pct"].min()) - 2.2)
                        x_hi = float(rr_pts["annualized_volatility_pct"].max()) + 2.4
                        y_lo = min(float(rr_pts["tr_1y_cagr_pct"].min()) - 2.0, 0.0)
                        y_hi = float(rr_pts["tr_1y_cagr_pct"].max()) + 3.0

                        for cat_name, clr in (("REIT", REIT_BLUE), ("InvIT", INVIT_TEAL)):
                            sub = rr_pts[rr_pts["category"] == cat_name]
                            if not sub.empty:
                                tpos = _smart_scatter_text_positions(
                                    sub, "annualized_volatility_pct", "tr_1y_cagr_pct", 1.8, 3.0
                                )
                                fig_rr.add_trace(
                                    go.Scatter(
                                        x=sub["annualized_volatility_pct"],
                                        y=sub["tr_1y_cagr_pct"],
                                        mode="markers+text",
                                        name=cat_name,
                                        text=sub["short_name"],
                                        textposition=tpos,
                                        cliponaxis=False,
                                        textfont=dict(size=10.5, color="#1E293B"),
                                        marker=dict(
                                            size=11,
                                            color=clr,
                                            line=dict(width=1.3, color="#FFFFFF"),
                                        ),
                                        hovertemplate=(
                                            "<b>%{text}</b><br>"
                                            "1Y Volatility: %{x:.1f}%<br>"
                                            "1Y Total Return: %{y:+.1f}%<extra></extra>"
                                        ),
                                    )
                                )
                        fig_rr.add_hline(
                            y=RISK_FREE_RATE * 100.0,
                            line_width=1.5,
                            line_dash="dash",
                            line_color=AMBER,
                            annotation_text=f"India 10Y G-Sec Proxy ({RISK_FREE_RATE * 100:.2f}%)",
                            annotation_position="top right",
                            annotation_font=dict(size=10.5, color=AMBER),
                        )
                        fig_rr.update_layout(
                            height=400,
                            margin=dict(l=58, r=32, t=35, b=50),
                            paper_bgcolor="rgba(0,0,0,0)",
                            plot_bgcolor="rgba(0,0,0,0)",
                            xaxis=dict(
                                title="Annualized Volatility — 1Y Daily TRI (%)",
                                range=[x_lo, x_hi],
                                gridcolor="#E2E8F0",
                                zeroline=False,
                            ),
                            yaxis=dict(
                                title="1Y Total Return (%)",
                                range=[y_lo, y_hi],
                                gridcolor="#E2E8F0",
                                zeroline=True,
                                zerolinecolor="#CBD5E1",
                            ),
                            legend=dict(
                                traceorder="normal",
                                orientation="h",
                                yanchor="top",
                                y=-0.16,
                                xanchor="center",
                                x=0.5,
                            ),
                        )
                    st.plotly_chart(fig_rr, width="stretch", config={"displayModeBar": False})

    # =======================================================================
    # TAB 3 — Payout & Tax Tracker
    # =======================================================================
    with tab3:
        if filtered_df.empty:
            st.warning("No trusts match the active filter criteria.")
        else:
            # 1. Universe TTM Tax-Head Composition Card
            with st.container(border=True):
                st.markdown(
                    "<div class='card-title'>Universe TTM Tax-Head Composition (100% Stacked)</div>"
                    "<div class='card-sub'>Section 10(23FC) / 115UA breakdown across trailing 12-month payouts parsed from official NSE Corporate Actions.</div>",
                    unsafe_allow_html=True,
                )
                tax_df = filtered_df.sort_values("ttm_interest_pct", ascending=True)
                fig_tax = go.Figure()
                for col_name, lbl, clr in (
                    ("ttm_interest_pct", "Interest", TAX_INTEREST),
                    ("ttm_dividend_pct", "Dividend", TAX_DIVIDEND),
                    ("ttm_capital_repayment_pct", "Capital Repayment", TAX_CAP_REPAY),
                    ("ttm_other_pct", "Other / Treasury", TAX_OTHER),
                ):
                    vals = tax_df[col_name].fillna(0.0).tolist()
                    inline_txt = [f"{v:.0f}%" if v >= 12.0 else "" for v in vals]
                    fig_tax.add_trace(
                        go.Bar(
                            y=tax_df["short_name"],
                            x=vals,
                            name=lbl,
                            orientation="h",
                            marker_color=clr,
                            text=inline_txt,
                            textposition="inside",
                            insidetextanchor="middle",
                            textfont=dict(color="#FFFFFF", size=10.5, family="Inter, sans-serif"),
                            hovertemplate=f"<b>%{{y}}</b><br>{lbl}: %{{x:.1f}}%<extra></extra>",
                        )
                    )
                fig_tax.update_layout(
                    barmode="stack",
                    height=max(310, len(tax_df) * 32 + 78),
                    margin=dict(l=10, r=20, t=40, b=36),
                    paper_bgcolor="rgba(0,0,0,0)",
                    plot_bgcolor="rgba(0,0,0,0)",
                    xaxis=dict(title="Share of TTM DPU (%)", range=[0, 100], gridcolor="#E2E8F0"),
                    yaxis=dict(title="", automargin=True),
                    legend=dict(
                        traceorder="normal",
                        orientation="h",
                        yanchor="bottom",
                        y=1.03,
                        xanchor="left",
                        x=0,
                    ),
                )
                st.plotly_chart(fig_tax, width="stretch", config={"displayModeBar": False})

            st.markdown("<div style='height:0.65rem;'></div>", unsafe_allow_html=True)

            # 2. Single-Trust Quarterly Payout Deep Dive Card
            with st.container(border=True):
                st.markdown(
                    "<div class='card-title'>Single-Trust Quarterly Payout Deep Dive</div>"
                    "<div class='card-sub'>Historical quarterly DPU composition and audited payout register.</div>",
                    unsafe_allow_html=True,
                )

                # Clean 4-column control row [1.7, 1.0, 1.1, 1.1]
                dc1, dc2, dc3, dc4 = st.columns([1.7, 1.0, 1.1, 1.1], vertical_alignment="bottom")
                with dc1:
                    sel_trust_name = st.selectbox(
                        "Select Trust",
                        options=filtered_df["short_name"].tolist(),
                        key="tab3_trust_select",
                    )

                sel_row = filtered_df[filtered_df["short_name"] == sel_trust_name].iloc[0]
                sel_tid = str(sel_row["trust_id"])

                # Determine dominant tax head for inline KPI
                head_pairs = [
                    ("Interest", float(sel_row["ttm_interest_pct"]) if not _is_nan(sel_row["ttm_interest_pct"]) else 0.0),
                    ("Dividend", float(sel_row["ttm_dividend_pct"]) if not _is_nan(sel_row["ttm_dividend_pct"]) else 0.0),
                    ("Cap Repay", float(sel_row["ttm_capital_repayment_pct"]) if not _is_nan(sel_row["ttm_capital_repayment_pct"]) else 0.0),
                    ("Other", float(sel_row["ttm_other_pct"]) if not _is_nan(sel_row["ttm_other_pct"]) else 0.0),
                ]
                dom_head, dom_pct = max(head_pairs, key=lambda p: p[1])

                with dc2:
                    st.markdown(
                        f"""<div class="inline-kpi">
                            <div class="inline-kpi-label">TTM DPU (₹)</div>
                            <div class="inline-kpi-val">{_fmt_inr(sel_row['ttm_dpu_inr'])}</div>
                        </div>""",
                        unsafe_allow_html=True,
                    )
                with dc3:
                    st.markdown(
                        f"""<div class="inline-kpi">
                            <div class="inline-kpi-label">Dominant Tax Head</div>
                            <div class="inline-kpi-val">{dom_head} ({dom_pct:.0f}%)</div>
                        </div>""",
                        unsafe_allow_html=True,
                    )
                with dc4:
                    win_choice = st.segmented_control(
                        "History Window",
                        options=["12 Quarters", "Full History"],
                        default="12 Quarters",
                        key="tab3_window_toggle",
                    )
                    win_mode = win_choice or "12 Quarters"

                t_hist_all = (
                    dists_df[dists_df["trust_id"] == sel_tid]
                    .sort_values("ex_date", ascending=True)
                    .copy()
                )
                t_hist_plot = (
                    t_hist_all.tail(12).copy()
                    if win_mode == "12 Quarters"
                    else t_hist_all.copy()
                )

                if not t_hist_plot.empty:
                    has_split = t_hist_plot["interest_inr"].notna()
                    plot_int = np.where(has_split, t_hist_plot["interest_inr"].fillna(0.0), 0.0)
                    plot_div = np.where(has_split, t_hist_plot["dividend_inr"].fillna(0.0), 0.0)
                    plot_cap = np.where(has_split, t_hist_plot["capital_repayment_inr"].fillna(0.0), 0.0)
                    plot_oth = np.where(
                        has_split,
                        t_hist_plot["other_inr"].fillna(0.0),
                        t_hist_plot["amount_inr"].fillna(0.0),
                    )
                    x_labels = [d[:7] for d in t_hist_plot["ex_date"].tolist()]

                    fig_dpu = go.Figure()
                    fig_dpu.add_trace(go.Bar(x=x_labels, y=plot_int, name="Interest", marker_color=TAX_INTEREST))
                    fig_dpu.add_trace(go.Bar(x=x_labels, y=plot_div, name="Dividend", marker_color=TAX_DIVIDEND))
                    fig_dpu.add_trace(go.Bar(x=x_labels, y=plot_cap, name="Capital Repayment", marker_color=TAX_CAP_REPAY))
                    fig_dpu.add_trace(go.Bar(x=x_labels, y=plot_oth, name="Other / Unsplit", marker_color=TAX_OTHER))
                    fig_dpu.add_trace(
                        go.Scatter(
                            x=x_labels,
                            y=t_hist_plot["amount_inr"],
                            mode="text",
                            text=[f"₹{v:.2f}" for v in t_hist_plot["amount_inr"]],
                            textposition="top center",
                            textfont=dict(size=10.5, color=NAVY),
                            showlegend=False,
                            hoverinfo="skip",
                        )
                    )
                    max_y = float(t_hist_plot["amount_inr"].max()) * 1.18
                    fig_dpu.update_layout(
                        barmode="stack",
                        height=330,
                        margin=dict(l=46, r=16, t=38, b=38),
                        paper_bgcolor="rgba(0,0,0,0)",
                        plot_bgcolor="rgba(0,0,0,0)",
                        xaxis=dict(title="Ex-Date Month", type="category"),
                        yaxis=dict(
                            title="Distribution Per Unit (₹)",
                            range=[0, max_y],
                            gridcolor="#E2E8F0",
                        ),
                        legend=dict(
                            traceorder="normal",
                            orientation="h",
                            yanchor="bottom",
                            y=1.03,
                            xanchor="left",
                            x=0,
                        ),
                    )
                    st.plotly_chart(fig_dpu, width="stretch", config={"displayModeBar": False})

                    # Clean Zero-Scroll Distribution Register (2 decimals, '—' for zero, human source labels)
                    reg = t_hist_plot.sort_values("ex_date", ascending=False).copy()
                    reg_disp = pd.DataFrame(
                        {
                            "Ex-Date": reg["ex_date"],
                            "Record Date": reg["record_date"].fillna("—"),
                            "Total DPU": reg["amount_inr"].map(lambda v: _fmt_inr(v, 2)),
                            "Interest": reg["interest_inr"].map(lambda v: _fmt_inr(v, 2, zero_as_dash=True)),
                            "Dividend": reg["dividend_inr"].map(lambda v: _fmt_inr(v, 2, zero_as_dash=True)),
                            "Cap Repay": reg["capital_repayment_inr"].map(lambda v: _fmt_inr(v, 2, zero_as_dash=True)),
                            "Other": reg["other_inr"].map(lambda v: _fmt_inr(v, 2, zero_as_dash=True)),
                            "Source": reg["source"].map(_human_source),
                        }
                    )
                    st.dataframe(
                        reg_disp,
                        width="stretch",
                        hide_index=True,
                        column_config={
                            "Ex-Date": st.column_config.TextColumn("Ex-Date", width=105),
                            "Record Date": st.column_config.TextColumn("Record Date", width=105),
                            "Total DPU": st.column_config.TextColumn("Total DPU", width=95),
                            "Interest": st.column_config.TextColumn("Interest", width=90),
                            "Dividend": st.column_config.TextColumn("Dividend", width=90),
                            "Cap Repay": st.column_config.TextColumn("Cap Repay", width=95),
                            "Other": st.column_config.TextColumn("Other", width=85),
                            "Source": st.column_config.TextColumn("Source", width=115),
                        },
                    )

                    # Full unwrapped verbatim NSE Corporate Actions disclosures inside clean expander
                    nse_discs = reg[reg["raw_disclosure_text"].notna()].copy()
                    with st.expander("View Verbatim NSE Corporate Action Disclosures", expanded=False):
                        if nse_discs.empty:
                            st.info("No verbatim NSE disclosure strings recorded for the selected window.")
                        else:
                            disc_rows_html = "".join(
                                f"<tr>"
                                f"<td style='white-space:nowrap; font-weight:600;'>{html.escape(str(r['ex_date']))}</td>"
                                f"<td style='white-space:nowrap; font-weight:600;'>{_fmt_inr(r['amount_inr'], 3)}</td>"
                                f"<td>{html.escape(str(r['raw_disclosure_text']))}</td>"
                                f"</tr>"
                                for _, r in nse_discs.iterrows()
                            )
                            st.markdown(
                                "<table class='disc-table'>"
                                "<thead><tr><th>Ex-Date</th><th>Total DPU</th><th>Official NSE Disclosure Text</th></tr></thead>"
                                f"<tbody>{disc_rows_html}</tbody></table>",
                                unsafe_allow_html=True,
                            )

            st.markdown("<div style='height:0.65rem;'></div>", unsafe_allow_html=True)

            # 3. Concise Indian Pass-Through Tax Reference Card
            st.markdown(
                """
                <div class="tax-ref-card">
                    <strong>Indian Business Trust Pass-Through Tax Reference (Sec 10(23FC) &amp; Sec 115UA)</strong>
                    <ul>
                        <li><strong>Interest Income:</strong> Taxable in the hands of the unitholder at their applicable income-tax slab rate (subject to TDS under Sec 194LBA: 10% resident, 5% non-resident).</li>
                        <li><strong>Dividend Income:</strong> Exempt under Sec 10(23FD) if the underlying SPV has <em>not</em> opted for the Sec 115BAA concessional corporate tax regime; taxable at slab rate if the SPV opted for Sec 115BAA.</li>
                        <li><strong>Capital Repayment / SPV Debt Amortization:</strong> Reduces unitholder cost of acquisition (tax-deferred until sale); cumulative capital repayments exceeding original issue price are taxable under Sec 56(2)(xii).</li>
                    </ul>
                </div>
                """,
                unsafe_allow_html=True,
            )

    # =======================================================================
    # TAB 4 — Compare Trusts
    # =======================================================================
    with tab4:
        all_names = metrics_df["short_name"].tolist()
        name_to_id = dict(zip(metrics_df["short_name"], metrics_df["trust_id"]))

        def _default_idx(preferred: str, fallback_idx: int, options: List[str]) -> int:
            if preferred in options:
                return options.index(preferred)
            return min(fallback_idx, len(options) - 1)

        with st.container(border=True):
            st.markdown(
                "<div class='card-title'>Institutional Peer Comparison Setup</div>"
                "<div class='card-sub'>Compare up to 4 trusts on normalized reinvested Total Return Index (Base = 100) and full IC fundamentals.</div>",
                unsafe_allow_html=True,
            )
            sc1, sc2, sc3, sc4, sc5 = st.columns([1.35, 1.35, 1.35, 1.35, 1.55], vertical_alignment="bottom")
            with sc1:
                slot1 = st.selectbox(
                    "Trust 1",
                    options=all_names,
                    index=_default_idx("Embassy REIT", 0, all_names),
                    key="cmp_slot1",
                )
            with sc2:
                slot2 = st.selectbox(
                    "Trust 2",
                    options=all_names,
                    index=_default_idx("Mindspace REIT", 1, all_names),
                    key="cmp_slot2",
                )
            opt_names = ["None"] + all_names
            with sc3:
                slot3 = st.selectbox(
                    "Trust 3",
                    options=opt_names,
                    index=_default_idx("IndiGrid", 3, opt_names),
                    key="cmp_slot3",
                )
            with sc4:
                slot4 = st.selectbox(
                    "Trust 4 (Optional)",
                    options=opt_names,
                    index=0,
                    key="cmp_slot4",
                )
            with sc5:
                horizon_choice = st.segmented_control(
                    "Horizon",
                    options=["6M", "1Y", "3Y", "Max"],
                    default="1Y",
                    key="cmp_horizon",
                )
                horizon = horizon_choice or "1Y"

        selected_names: List[str] = []
        for s_name in (slot1, slot2, slot3, slot4):
            if s_name != "None" and s_name not in selected_names:
                selected_names.append(s_name)

        if len(selected_names) < 2:
            st.info("Select at least 2 distinct trusts to compare side-by-side.")
        else:
            st.markdown("<div style='height:0.65rem;'></div>", unsafe_allow_html=True)

            # Overlay TRI Chart
            with st.container(border=True):
                st.markdown(
                    f"<div class='card-title'>Normalized Total Return Index Overlay ({horizon} · Base = 100, Distributions Reinvested)</div>"
                    "<div class='card-sub'>Rebased to 100 on each trust's first trading date inside the selected horizon.</div>",
                    unsafe_allow_html=True,
                )
                fig_cmp = go.Figure()
                anchor_end = pd.Timestamp(latest_trade_date)
                horizon_offsets = {
                    "6M": anchor_end - pd.DateOffset(months=6),
                    "1Y": anchor_end - pd.DateOffset(years=1),
                    "3Y": anchor_end - pd.DateOffset(years=3),
                    "Max": pd.Timestamp("2000-01-01"),
                }
                cutoff_dt = horizon_offsets[horizon]

                for idx_s, s_name in enumerate(selected_names):
                    tid = name_to_id[s_name]
                    t_sub = tri_panel_df[tri_panel_df["trust_id"] == tid].copy()
                    if t_sub.empty:
                        continue
                    t_sub["dt"] = pd.to_datetime(t_sub["date"])
                    t_sub = t_sub[t_sub["dt"] >= cutoff_dt].sort_values("dt")
                    if t_sub.empty:
                        continue
                    base_tri = float(t_sub["tri"].iloc[0])
                    t_sub["rebased_tri"] = (t_sub["tri"] / base_tri) * 100.0
                    t_sub["cum_ret_pct"] = t_sub["rebased_tri"] - 100.0

                    fig_cmp.add_trace(
                        go.Scatter(
                            x=t_sub["dt"],
                            y=t_sub["rebased_tri"],
                            mode="lines",
                            name=s_name,
                            line=dict(color=COMPARE_PALETTE[idx_s % len(COMPARE_PALETTE)], width=2.4),
                            customdata=t_sub["cum_ret_pct"],
                            hovertemplate=(
                                f"<b>{s_name}</b><br>"
                                "Date: %{x|%d %b %Y}<br>"
                                "TRI Index: %{y:.2f} (Cum. Return: %{customdata:+.1f}%)<extra></extra>"
                            ),
                        )
                    )
                fig_cmp.add_hline(y=100.0, line_width=1, line_dash="dot", line_color="#94A3B8")
                fig_cmp.update_layout(
                    height=370,
                    margin=dict(l=48, r=20, t=34, b=34),
                    paper_bgcolor="rgba(0,0,0,0)",
                    plot_bgcolor="rgba(0,0,0,0)",
                    xaxis=dict(showgrid=False, linecolor="#CBD5E1"),
                    yaxis=dict(title="Total Return Index (Base = 100)", gridcolor="#E2E8F0"),
                    legend=dict(
                        traceorder="normal",
                        orientation="h",
                        yanchor="bottom",
                        y=1.02,
                        xanchor="left",
                        x=0,
                    ),
                    hovermode="x unified",
                )
                st.plotly_chart(fig_cmp, width="stretch", config={"displayModeBar": False})

            st.markdown("<div style='height:0.65rem;'></div>", unsafe_allow_html=True)

            # Custom-Styled Institutional HTML Comparison Matrix (Zero Row Index, Best-Peer Highlight)
            selected_rows_map = {
                s_name: metrics_df[metrics_df["short_name"] == s_name].iloc[0]
                for s_name in selected_names
            }
            with st.container(border=True):
                st.markdown(
                    "<div class='card-title'>Side-by-Side Investment Committee Comparison Matrix</div>"
                    "<div class='card-sub'>Strongest peer metric per comparable numeric row is subtly highlighted in emerald.</div>",
                    unsafe_allow_html=True,
                )
                st.markdown(
                    _render_ic_comparison_html(selected_names, selected_rows_map),
                    unsafe_allow_html=True,
                )

    # =======================================================================
    # TAB 5 — Return Calculator (Multi-Tranche Personal Return & XIRR)
    # =======================================================================
    with tab5:
        _render_return_calculator_tab(metrics_df, prices_df, dists_df)

    # =======================================================================
    # TAB 6 — Data & Excel
    # =======================================================================
    with tab6:
        excel_bytes, sheet_counts = build_cached_excel_bytes(db_mtime, profiles_mtime)
        today_tag = datetime.now().strftime("%Y%m%d")
        filename = f"Indian_REIT_InvIT_Analytics_{today_tag}.xlsx"

        # 1. Primary Export Card
        with st.container(border=True):
            ec1, ec2 = st.columns([2.6, 1.2], vertical_alignment="center")
            with ec1:
                st.markdown(
                    f"""
                    <div class="card-title">4-Sheet Institutional Excel Audit Workbook</div>
                    <div class="card-sub" style="margin-bottom:0.4rem;">
                        Calibri 11 executive formatting · Live <code>SUMIFS</code>, NAV Prem/Disc, and exact day-count CAGR formulas
                        with <code>0.00%</code> Python-vs-Excel variance reconciliation checks.
                    </div>
                    <div style="font-size:0.79rem; color:#475569; line-height:1.5;">
                        <strong>Sheet 1:</strong> Summary_Metrics ({sheet_counts['Summary_Metrics']} rows) &nbsp;|&nbsp;
                        <strong>Sheet 2:</strong> Calculation_Audit ({sheet_counts['Calculation_Audit']} live formula rows) &nbsp;|&nbsp;
                        <strong>Sheet 3:</strong> Historical_Daily_Prices ({sheet_counts['Historical_Daily_Prices']:,} rows) &nbsp;|&nbsp;
                        <strong>Sheet 4:</strong> Historical_Distributions ({sheet_counts['Historical_Distributions']} rows)
                    </div>
                    """,
                    unsafe_allow_html=True,
                )
            with ec2:
                st.download_button(
                    label="Download Auditable Excel (.xlsx)",
                    data=excel_bytes,
                    file_name=filename,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    width="stretch",
                )

        st.markdown("<div style='height:0.65rem;'></div>", unsafe_allow_html=True)

        # 2. Zero-Scroll Database & Ticker Health Audit Table
        dist_src_counts = dists_df.groupby(["trust_id", "source"]).size().unstack(fill_value=0)
        health_rows: List[Dict[str, Any]] = []
        notes_rows: List[Tuple[str, str]] = []
        for _, r in trusts_df.sort_values(["category", "short_name"], ascending=[False, True]).iterrows():
            tid = str(r["trust_id"])
            nse_c = int(dist_src_counts.loc[tid, "nse_corp_actions"]) if (tid in dist_src_counts.index and "nse_corp_actions" in dist_src_counts.columns) else 0
            json_c = int(dist_src_counts.loc[tid, "trust_profiles"]) if (tid in dist_src_counts.index and "trust_profiles" in dist_src_counts.columns) else 0
            yf_c = int(dist_src_counts.loc[tid, "yfinance"]) if (tid in dist_src_counts.index and "yfinance" in dist_src_counts.columns) else 0
            health_rows.append(
                {
                    "Trust": r["short_name"],
                    "Cat": r["category"],
                    "Resolved Ticker": r["active_ticker"],
                    "Status": "Primary NSE" if r["ticker_status"] == "ACTIVE" else "Verified Fallback",
                    "Price Rows": int(r["price_row_count"]),
                    "Date Span": f"{r['earliest_price_date']} → {r['latest_price_date']}",
                    "NSE Official": nse_c,
                    "SEBI Filing": json_c,
                    "Yahoo Finance": yf_c,
                }
            )
            notes_rows.append((str(r["short_name"]), str(r["data_source_note"])))

        with st.container(border=True):
            st.markdown(
                "<div class='card-title'>Database &amp; Ticker Health Audit</div>"
                "<div class='card-sub'>Resolution status, daily price history depth, and 3-tier distribution source breakdown across all 13 trusts.</div>",
                unsafe_allow_html=True,
            )
            st.dataframe(
                pd.DataFrame(health_rows),
                width="stretch",
                hide_index=True,
                column_config={
                    "Trust": st.column_config.TextColumn("Trust", width=155),
                    "Cat": st.column_config.TextColumn("Cat", width=58),
                    "Resolved Ticker": st.column_config.TextColumn("Resolved Ticker", width=148),
                    "Status": st.column_config.TextColumn("Status", width=122),
                    "Price Rows": st.column_config.NumberColumn("Price Rows", format="%d", width=88),
                    "Date Span": st.column_config.TextColumn("Date Span", width=185),
                    "NSE Official": st.column_config.NumberColumn("NSE Official", format="%d", width=92),
                    "SEBI Filing": st.column_config.NumberColumn("SEBI Filing", format="%d", width=88),
                    "Yahoo Finance": st.column_config.NumberColumn("Yahoo Finance", format="%d", width=102),
                },
            )
            with st.expander("View Per-Trust Fundamental Disclosure & Audit Notes", expanded=False):
                notes_html = "".join(
                    f"<tr><td style='white-space:nowrap; font-weight:600;'>{html.escape(t)}</td>"
                    f"<td>{html.escape(n)}</td></tr>"
                    for t, n in notes_rows
                )
                st.markdown(
                    "<table class='disc-table'>"
                    "<thead><tr><th>Trust</th><th>SEBI Filing &amp; Valuation Audit Note</th></tr></thead>"
                    f"<tbody>{notes_html}</tbody></table>",
                    unsafe_allow_html=True,
                )

        st.markdown("<div style='height:0.65rem;'></div>", unsafe_allow_html=True)

        # 3. Methodology & Formulas Transparency Card
        with st.container(border=True):
            st.markdown(
                """
                <div class="card-title">Methodology &amp; Composite Score Transparency</div>
                <div style="font-size:0.83rem; color:#1E293B; line-height:1.58; margin-top:0.38rem;">
                    <p style="margin-bottom:0.48rem;">
                        <strong>1. Distribution-Adjusted Total Return Index (TRI):</strong> Initialized at 100.0 on each trust's first trading day, reinvesting every reconciled cash distribution on its ex-date at the raw closing price:
                        <code>TRI_t = TRI_(t-1) × (Close_t + DPU_t) / Close_(t-1)</code>.
                    </p>
                    <p style="margin-bottom:0.48rem;">
                        <strong>2. Exact Day-Count Total Return CAGR:</strong> Computed over exact calendar days between the nearest prior trading date and the latest trading date:
                        <code>CAGR = (TRI_end / TRI_start)^(365.25 / days) − 1</code>. Trusts with listing history shorter than the lookback horizon return <code>—</code> (never extrapolated).
                    </p>
                    <p style="margin-bottom:0.48rem;">
                        <strong>3. Partial-Year Yield Annualization (*):</strong> For trusts listed fewer than 350 days (e.g., Bagmane Prime Office REIT, listed May 2026), actual trailing DPU is preserved in <code>TTM DPU</code> while <code>Annualized Yield</code> scales completed quarterly payouts (<code>TTM DPU × 4 / Qtrs / Price</code>, capped at 25%) for fair peer scoring.
                    </p>
                    <p style="margin-bottom:0;">
                        <strong>4. Institutional Composite Score (0–100):</strong> Percentile-ranked across active trusts with dynamic NaN weight re-normalization — <strong>Yield 30%</strong> (higher better), <strong>NAV Discount 25%</strong> (lower Prem/Disc better), <strong>Low Net Debt/GAV 20%</strong> (lower better), <strong>1Y Sharpe Ratio 15%</strong> (Rf = 6.50%, higher better), and <strong>Operational Visibility 10%</strong> (normalized within REIT / InvIT category).
                    </p>
                </div>
                """,
                unsafe_allow_html=True,
            )


if __name__ == "__main__":
    main()
