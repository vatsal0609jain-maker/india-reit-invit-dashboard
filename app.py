"""Institutional-Grade Listed Indian REIT & InvIT Analytics Dashboard.

Reads strictly from the prebuilt SQLite database (`data/reit_invit.db`) via
`@st.cache_data` and `src/compute_metrics.py`, ensuring instantaneous startup
on Streamlit Community Cloud with zero live network calls on page load.
"""

from __future__ import annotations

from datetime import datetime
from typing import Any, Dict, List, Optional, Tuple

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
from src.export_excel import generate_audit_excel

# ---------------------------------------------------------------------------
# Page Configuration
# ---------------------------------------------------------------------------
st.set_page_config(
    page_title="Indian REIT & InvIT Analytics",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ---------------------------------------------------------------------------
# Visual Design System — Custom Executive Wealth-Management CSS
# ---------------------------------------------------------------------------
CUSTOM_CSS = """
<style>
/* App Canvas */
[data-testid="stAppViewContainer"] {
    background-color: #E9EFF6;
    color: #0F172A;
    font-family: -apple-system, BlinkMacSystemFont, "Inter", "Segoe UI", Roboto, sans-serif;
}
[data-testid="stHeader"] {
    background: rgba(233, 239, 246, 0.85);
    backdrop-filter: blur(6px);
}
.block-container {
    padding-top: 1.1rem;
    padding-bottom: 2.2rem;
    max-width: 1480px;
}

/* Dark-Navy Sidebar (#0F172A) */
[data-testid="stSidebar"] {
    background-color: #0F172A;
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
    padding: 0.25rem 0 0.6rem 0;
}
.sidebar-brand-title {
    font-size: 1.05rem;
    font-weight: 700;
    color: #F8FAFC !important;
    letter-spacing: -0.01em;
    line-height: 1.25;
}
.sidebar-brand-sub {
    font-size: 0.76rem;
    color: #94A3B8 !important;
    margin-top: 0.25rem;
}
.sidebar-pill {
    display: inline-block;
    background: #1E293B;
    border: 1px solid #334155;
    border-radius: 6px;
    padding: 0.35rem 0.6rem;
    font-size: 0.75rem;
    color: #CBD5E1 !important;
    margin: 0.2rem 0;
    width: 100%;
}
.sidebar-pill strong {
    color: #F8FAFC !important;
}
.sidebar-section-label {
    font-size: 0.70rem;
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
    padding: 0.22rem 0;
    border-bottom: 1px solid #1E293B;
    color: #CBD5E1 !important;
}
.weight-row span:last-child {
    color: #38BDF8 !important;
    font-weight: 600;
}
[data-testid="stSidebar"] [data-testid="stExpander"] {
    background-color: #1E293B;
    border: 1px solid #334155;
    border-radius: 8px;
}
[data-testid="stSidebar"] code {
    background-color: #020617 !important;
    color: #38BDF8 !important;
    font-size: 0.74rem;
}

/* Deep-Navy Hero Banner */
.hero-banner {
    background: linear-gradient(135deg, #0F172A 0%, #1E293B 100%);
    border-radius: 10px;
    padding: 1.25rem 1.6rem;
    margin-bottom: 0.9rem;
    border: 1px solid #1E293B;
    box-shadow: 0 4px 14px rgba(15, 23, 42, 0.14);
    display: flex;
    justify-content: space-between;
    align-items: center;
    flex-wrap: wrap;
    gap: 0.8rem;
}
.hero-title {
    font-size: 1.48rem;
    font-weight: 700;
    color: #FFFFFF;
    letter-spacing: -0.02em;
    margin: 0;
}
.hero-subtitle {
    font-size: 0.85rem;
    color: #CBD5E1;
    margin: 0.25rem 0 0 0;
}
.hero-pills {
    display: flex;
    gap: 0.5rem;
    flex-wrap: wrap;
}
.hero-pill {
    background: rgba(255, 255, 255, 0.08);
    border: 1px solid rgba(148, 163, 184, 0.30);
    color: #F8FAFC;
    border-radius: 999px;
    padding: 0.30rem 0.75rem;
    font-size: 0.75rem;
    font-weight: 500;
    white-space: nowrap;
}
.hero-pill strong {
    color: #38BDF8;
    font-weight: 600;
}

/* Elevated White Cards */
.kpi-card {
    background: #FFFFFF;
    border: 1px solid #CBD5E1;
    border-radius: 10px;
    padding: 0.95rem 1.15rem;
    box-shadow: 0 2px 6px rgba(15, 23, 42, 0.05);
    height: 100%;
}
.kpi-label {
    font-size: 0.72rem;
    text-transform: uppercase;
    letter-spacing: 0.06em;
    color: #64748B;
    font-weight: 600;
    margin-bottom: 0.30rem;
}
.kpi-value {
    font-size: 1.48rem;
    font-weight: 700;
    color: #0F172A;
    line-height: 1.15;
}
.kpi-sub {
    font-size: 0.76rem;
    color: #475569;
    margin-top: 0.28rem;
}

.section-card {
    background: #FFFFFF;
    border: 1px solid #CBD5E1;
    border-radius: 10px;
    padding: 1.05rem 1.25rem;
    box-shadow: 0 2px 6px rgba(15, 23, 42, 0.05);
    margin-bottom: 0.9rem;
}
.section-card-title {
    font-size: 0.95rem;
    font-weight: 700;
    color: #0F172A;
    margin-bottom: 0.15rem;
}
.section-card-sub {
    font-size: 0.78rem;
    color: #64748B;
    margin-bottom: 0.75rem;
}

/* Styled Bordered Containers (Filter Bar & Chart Wrappers) */
[data-testid="stVerticalBlockBorderWrapper"] {
    background-color: #FFFFFF;
    border: 1px solid #CBD5E1 !important;
    border-radius: 10px !important;
    box-shadow: 0 2px 6px rgba(15, 23, 42, 0.05);
}

/* Tabs Styling */
.stTabs [data-baseweb="tab-list"] {
    gap: 0.35rem;
    background: transparent;
    border-bottom: 1px solid #CBD5E1;
    padding-bottom: 0;
}
.stTabs [data-baseweb="tab"] {
    background-color: #F1F5F9;
    border: 1px solid #CBD5E1;
    border-bottom: none;
    border-radius: 8px 8px 0 0;
    padding: 0.55rem 1.05rem;
    font-size: 0.84rem;
    font-weight: 600;
    color: #334155;
}
.stTabs [aria-selected="true"] {
    background-color: #0F172A !important;
    color: #FFFFFF !important;
    border-color: #0F172A !important;
}

/* Modal Badges & Cards */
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
    border: 1px solid #CBD5E1;
    border-radius: 8px;
    padding: 0.7rem 0.85rem;
}
.modal-kpi-label {
    font-size: 0.68rem;
    text-transform: uppercase;
    letter-spacing: 0.05em;
    color: #64748B;
    font-weight: 600;
}
.modal-kpi-val {
    font-size: 1.15rem;
    font-weight: 700;
    color: #0F172A;
    margin-top: 0.15rem;
}
.modal-kpi-sub {
    font-size: 0.72rem;
    color: #475569;
    margin-top: 0.1rem;
}

/* Tax Reference Callout */
.tax-ref-card {
    background: #F8FAFC;
    border: 1px solid #CBD5E1;
    border-left: 4px solid #0F172A;
    border-radius: 8px;
    padding: 0.9rem 1.15rem;
    font-size: 0.83rem;
    color: #1E293B;
}
.tax-ref-card ul {
    margin: 0.4rem 0 0 0;
    padding-left: 1.15rem;
}
.tax-ref-card li {
    margin-bottom: 0.3rem;
}

/* Primary Download Button */
.stDownloadButton > button {
    background-color: #0F172A !important;
    color: #FFFFFF !important;
    border: 1px solid #0F172A !important;
    border-radius: 8px !important;
    font-weight: 600 !important;
    padding: 0.55rem 1.2rem !important;
}
.stDownloadButton > button:hover {
    background-color: #1E293B !important;
    border-color: #334155 !important;
}
</style>
"""
st.markdown(CUSTOM_CSS, unsafe_allow_html=True)

# ---------------------------------------------------------------------------
# Institutional Color Constants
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


# ---------------------------------------------------------------------------
# Cached SQLite Data Loader (Zero Live Network Calls)
# ---------------------------------------------------------------------------
@st.cache_data(ttl=600)
def load_dashboard_data() -> Tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    """Load SQLite tables and computed metrics exclusively from `data/reit_invit.db`."""
    trusts_df, prices_df, dists_df = load_database_tables(DB_PATH)
    metrics_df, tri_panel_df = compute_all_metrics(
        db_path=DB_PATH, risk_free_rate=RISK_FREE_RATE
    )
    return trusts_df, prices_df, dists_df, metrics_df, tri_panel_df


@st.cache_data(ttl=600)
def build_cached_excel_bytes() -> Tuple[bytes, Dict[str, int]]:
    """Generate and cache the 4-sheet auditable Excel workbook in memory."""
    trusts_df, prices_df, dists_df, metrics_df, tri_panel_df = load_dashboard_data()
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


def _fmt_inr(val: Any, decimals: int = 2) -> str:
    if _is_nan(val):
        return "—"
    return f"₹{float(val):,.{decimals}f}"


def _fmt_pct(val: Any, signed: bool = False, decimals: int = 1, suffix: str = "") -> str:
    if _is_nan(val):
        return "—"
    fmt = f"+.{decimals}f" if signed else f".{decimals}f"
    return f"{float(val):{fmt}}%{suffix}"


def _fmt_num(val: Any, decimals: int = 2) -> str:
    if _is_nan(val):
        return "—"
    return f"{float(val):.{decimals}f}"


def _color_signed_cell(val: Any) -> str:
    """Apply subtle emerald/rose text styling to signed percentage strings."""
    if not isinstance(val, str) or val == "—":
        return "color: #64748B;"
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
    """Highlight NAV discounts in emerald (value) and deep premiums in rose."""
    if not isinstance(val, str) or val == "—":
        return "color: #64748B;"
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

    if asset_class == "REITs Only":
        df = df[df["category"] == "REIT"]
    elif asset_class == "InvITs Only":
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

    # Strictly numeric integer rank (1, 2, 3... — zero '#' symbols)
    df["display_rank"] = np.arange(1, len(df) + 1, dtype=int)
    return df


# ---------------------------------------------------------------------------
# Interactive Trust Profile Modal (`@st.dialog`)
# ---------------------------------------------------------------------------
@st.dialog("Trust Profile", width="large")
def render_trust_profile_modal(
    trust_row: pd.Series,
    tri_panel_df: pd.DataFrame,
    dists_df: pd.DataFrame,
) -> None:
    """Render institutional Trust Profile modal with TRI attribution & NSE payouts."""
    tid = str(trust_row["trust_id"])
    cat = str(trust_row["category"])
    cat_badge = "badge-reit" if cat == "REIT" else "badge-invit"

    # 1. Header Strip
    st.markdown(
        f"""
        <div style="margin-bottom:0.65rem;">
            <div style="font-size:1.25rem; font-weight:700; color:#0F172A; margin-bottom:0.35rem;">
                {trust_row['name']}
            </div>
            <div style="margin-bottom:0.55rem;">
                <span class="{cat_badge}">{cat}</span>
                <span class="badge-neutral">{trust_row['sub_sector']}</span>
                <span class="badge-neutral">Rating: {trust_row['credit_rating']}</span>
                <span class="badge-neutral">Ticker: {trust_row['active_ticker']}</span>
                <span class="badge-neutral">Listed: {trust_row['listing_date']}</span>
            </div>
            <div style="font-size:0.78rem; color:#475569; margin-bottom:0.45rem;">
                <strong>Sponsor:</strong> {trust_row['sponsor']}
            </div>
            <div style="font-size:0.84rem; color:#1E293B; line-height:1.45; background:#F8FAFC;
                        border:1px solid #E2E8F0; border-radius:8px; padding:0.65rem 0.85rem;">
                {trust_row['portfolio_summary']}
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
        f"Realized 2Q DPU: {_fmt_inr(trust_row['ttm_dpu_inr'])} ({_fmt_pct(trust_row['ttm_yield_pct'], decimals=2)})"
        if bool(trust_row["is_partial_ttm"])
        else f"TTM DPU: {_fmt_inr(trust_row['ttm_dpu_inr'])} ({int(trust_row['ttm_dist_count'])} payouts)"
    )

    if cat == "REIT":
        op_val = f"{float(trust_row['operational_metric_value']):.1f}%"
        op_sub = f"Occupancy · WALE: {_fmt_num(trust_row['wale_years'], 1)} yrs"
    else:
        op_val = f"{float(trust_row['operational_metric_value']):.1f} yrs"
        op_sub = "Avg. Residual Concession / TSA"

    with c1:
        st.markdown(
            f"""<div class="modal-kpi">
                <div class="modal-kpi-label">Price vs. Published NAV</div>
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
                <div class="modal-kpi-label">Balance Sheet Leverage</div>
                <div class="modal-kpi-val">{_fmt_pct(trust_row['net_debt_to_gav_pct'], decimals=1)}</div>
                <div class="modal-kpi-sub">Net Debt / GAV · {trust_row['credit_rating']}</div>
            </div>""",
            unsafe_allow_html=True,
        )
    with c4:
        st.markdown(
            f"""<div class="modal-kpi">
                <div class="modal-kpi-label">Operational Visibility</div>
                <div class="modal-kpi-val">{op_val}</div>
                <div class="modal-kpi-sub">{op_sub}</div>
            </div>""",
            unsafe_allow_html=True,
        )

    st.markdown("<div style='height:0.65rem;'></div>", unsafe_allow_html=True)

    # 3. Plotly Performance Attribution Chart (TRI vs Raw Price, Base = 100)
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

        fig = go.Figure()
        fig.add_trace(
            go.Scatter(
                x=window["dt"],
                y=window["price_idx"],
                mode="lines",
                name="Raw Price Index (Base=100)",
                line=dict(color=SLATE, width=2, dash="dot"),
                hovertemplate="Date: %{x|%d %b %Y}<br>Price Index: %{y:.2f}<extra></extra>",
            )
        )
        fig.add_trace(
            go.Scatter(
                x=window["dt"],
                y=window["tri_idx"],
                mode="lines",
                name="Total Return Index (Reinvested Distributions)",
                line=dict(color=NAVY, width=2.6),
                fill="tonexty",
                fillcolor="rgba(13, 148, 136, 0.14)",
                hovertemplate="Date: %{x|%d %b %Y}<br>TRI Index: %{y:.2f}<extra></extra>",
            )
        )
        horizon_lbl = "Trailing 1Y" if window["dt"].iloc[0] <= cutoff_1y + pd.Timedelta(days=15) else "Since Listing"
        fig.update_layout(
            title=dict(
                text=f"{horizon_lbl} Performance Attribution — Distribution Alpha: +{dist_alpha_pts:.1f} Index Pts",
                font=dict(size=13, color=NAVY),
                x=0,
            ),
            height=290,
            margin=dict(l=10, r=10, t=42, b=10),
            paper_bgcolor="#FFFFFF",
            plot_bgcolor="#FFFFFF",
            legend=dict(orientation="h", yanchor="bottom", y=1.01, xanchor="right", x=1, font=dict(size=11)),
            xaxis=dict(showgrid=False, linecolor="#CBD5E1"),
            yaxis=dict(title="Indexed (Base = 100)", gridcolor="#E2E8F0", zeroline=False),
            hovermode="x unified",
        )
        st.plotly_chart(fig, width="stretch", config={"displayModeBar": False})

    # 4. Recent Official NSE Distributions Table (Last 6)
    st.markdown("**Recent Cash Distributions (Last 6 Payouts)**")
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
                "Total DPU (₹)": t_dists["amount_inr"].map(lambda v: _fmt_inr(v, 3)),
                "Interest": t_dists["interest_inr"].map(lambda v: _fmt_inr(v, 3)),
                "Dividend": t_dists["dividend_inr"].map(lambda v: _fmt_inr(v, 3)),
                "Cap Repay": t_dists["capital_repayment_inr"].map(lambda v: _fmt_inr(v, 3)),
                "Other": t_dists["other_inr"].map(lambda v: _fmt_inr(v, 3)),
                "Source": t_dists["source"],
            }
        )
        st.dataframe(disp, width="stretch", hide_index=True)

    st.caption(f"Data Note: {trust_row['data_source_note']}")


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

    trusts_df, prices_df, dists_df, metrics_df, tri_panel_df = load_dashboard_data()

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
            <div class="sidebar-pill"><strong>Data As-Of:</strong> {latest_trade_date}</div>
            <div class="sidebar-pill"><strong>Risk-Free Rate (G-Sec):</strong> {RISK_FREE_RATE * 100:.2f}%</div>
            <div class="sidebar-pill"><strong>NSE Verified Payouts:</strong> {nse_dist_total} / {len(dists_df)}</div>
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
            <div style="font-size:0.71rem; color:#94A3B8; margin-top:0.45rem; line-height:1.35;">
                Weights dynamically re-normalize when a metric is unavailable (e.g. newly listed IPOs).
                Operational Visibility is percentile-ranked within each category (Occupancy for REITs; Residual Life for InvITs).
            </div>
            """,
            unsafe_allow_html=True,
        )

        st.markdown("<hr/>", unsafe_allow_html=True)
        with st.expander("Local DB Refresh (CLI)", expanded=False):
            st.markdown(
                "<div style='font-size:0.76rem; color:#CBD5E1; margin-bottom:0.4rem;'>"
                "Cloud deployment serves the prebuilt SQLite database with zero live NSE/YF calls. "
                "To refresh prices and official NSE corporate actions locally, run:</div>",
                unsafe_allow_html=True,
            )
            st.code("python -m src.fetch_data", language="bash")
            st.markdown(
                f"<div style='font-size:0.70rem; color:#94A3B8;'>Last DB sync: {last_updated_utc}</div>",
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
    # Connected Top Filter Bar (Single White Horizontal Card — No Multiselect Pills)
    # -----------------------------------------------------------------------
    with st.container(border=True):
        fc1, fc2, fc3, fc4 = st.columns([2.2, 1.5, 1.5, 1.5], vertical_alignment="bottom")
        with fc1:
            asset_choice = st.segmented_control(
                "Asset Class",
                options=["All Trusts", "REITs Only", "InvITs Only"],
                default="All Trusts",
                key="global_asset_class",
            )
            asset_class = asset_choice or "All Trusts"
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
                placeholder="Name or ticker (e.g. Embassy, NHIT)...",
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
    # Five-Tab Institutional Workspace
    # -----------------------------------------------------------------------
    tab1, tab2, tab3, tab4, tab5 = st.tabs(
        [
            "Yield & Return Screener",
            "Valuation, Leverage & Risk",
            "Distribution Payout Tracker",
            "Side-by-Side Comparison",
            "Data & Auditable Excel Export",
        ]
    )

    # =======================================================================
    # TAB 1 — Yield & Return Screener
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
                        <div class="kpi-sub">Pre-tax distribution run-rate</div>
                    </div>""",
                    unsafe_allow_html=True,
                )
            with k3:
                tr_color = EMERALD if (not _is_nan(med_tr1y) and med_tr1y >= 0) else ROSE
                st.markdown(
                    f"""<div class="kpi-card">
                        <div class="kpi-label">Median 1Y Total Return</div>
                        <div class="kpi-value" style="color:{tr_color};">{_fmt_pct(med_tr1y, signed=True, decimals=1)}</div>
                        <div class="kpi-sub">Price + reinvested cash distributions</div>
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

            # Build slim zero-horizontal-scroll table
            t1_disp = pd.DataFrame(
                {
                    "Rank": filtered_df["display_rank"].astype(int),
                    "Trust": filtered_df["short_name"],
                    "Category": filtered_df["category"],
                    "Price (₹)": filtered_df["latest_price_inr"].map(lambda v: _fmt_inr(v, 2)),
                    "TTM Yield": [
                        f"{float(r['annualized_yield_pct']):.2f}%*"
                        if bool(r["is_partial_ttm"])
                        else _fmt_pct(r["ttm_yield_pct"], decimals=2)
                        for _, r in filtered_df.iterrows()
                    ],
                    "1M Price": filtered_df["price_ret_1m_pct"].map(lambda v: _fmt_pct(v, signed=True, decimals=1)),
                    "3M Price": filtered_df["price_ret_3m_pct"].map(lambda v: _fmt_pct(v, signed=True, decimals=1)),
                    "6M Price": filtered_df["price_ret_6m_pct"].map(lambda v: _fmt_pct(v, signed=True, decimals=1)),
                    "1Y Price": filtered_df["price_return_1y_pct"].map(lambda v: _fmt_pct(v, signed=True, decimals=1)),
                    "1Y Total Ret": filtered_df["tr_1y_cagr_pct"].map(lambda v: _fmt_pct(v, signed=True, decimals=1)),
                    "3Y TR CAGR": filtered_df["tr_3y_cagr_pct"].map(lambda v: _fmt_pct(v, signed=True, decimals=1)),
                }
            )

            ret_cols = ["1M Price", "3M Price", "6M Price", "1Y Price", "1Y Total Ret", "3Y TR CAGR"]
            t1_styled = t1_disp.style.map(_color_signed_cell, subset=ret_cols)

            with st.container(border=True):
                st.markdown(
                    "<div class='section-card-title'>Institutional Yield &amp; Total Return Screener</div>"
                    "<div class='section-card-sub'>Click any row to open the interactive Trust Profile modal with TRI attribution and official NSE payouts.</div>",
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
                        "Rank": st.column_config.NumberColumn("Rank", format="%d", width="small"),
                    },
                )
                if filtered_df["is_partial_ttm"].any():
                    partial_list = ", ".join(
                        f"{r['short_name']} (realized {float(r['ttm_yield_pct']):.2f}% over {int(r['ttm_dist_count'])}Q → {float(r['annualized_yield_pct']):.2f}% annualized)"
                        for _, r in filtered_df[filtered_df["is_partial_ttm"]].iterrows()
                    )
                    st.caption(f"* Annualized partial-year distribution yield for listings < 350 days: {partial_list}.")

            # Accessible fallback Trust Profile trigger directly beneath table
            fb1, fb2 = st.columns([2.2, 1.0], vertical_alignment="bottom")
            with fb1:
                fallback_trust_name = st.selectbox(
                    "Inspect Trust Profile",
                    options=filtered_df["short_name"].tolist(),
                    key="tab1_fallback_profile_select",
                )
            with fb2:
                open_fallback_btn = st.button(
                    "Open Trust Profile",
                    width="stretch",
                    key="tab1_open_profile_btn",
                )

            # Modal state guard: prevent re-opening on unrelated widget interactions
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
    # TAB 2 — Valuation, Leverage & Risk Metrics
    # =======================================================================
    with tab2:
        if filtered_df.empty:
            st.warning("No trusts match the active filter criteria.")
        else:
            t2_disp = pd.DataFrame(
                {
                    "Rank": filtered_df["display_rank"].astype(int),
                    "Trust": filtered_df["short_name"],
                    "Category": filtered_df["category"],
                    "NAV (₹)": filtered_df["published_nav_inr"].map(lambda v: _fmt_inr(v, 2)),
                    "Prem/Disc": filtered_df["nav_premium_discount_pct"].map(
                        lambda v: _fmt_pct(v, signed=True, decimals=1)
                    ),
                    "Net Debt/GAV": filtered_df["net_debt_to_gav_pct"].map(
                        lambda v: _fmt_pct(v, decimals=1)
                    ),
                    "Occ / Life": [
                        f"{float(r['operational_metric_value']):.1f}%"
                        if r["category"] == "REIT"
                        else f"{float(r['operational_metric_value']):.1f}y"
                        for _, r in filtered_df.iterrows()
                    ],
                    "WALE (Yrs)": filtered_df["wale_years"].map(lambda v: _fmt_num(v, 1)),
                    "Vol (1Y)": filtered_df["annualized_volatility_pct"].map(
                        lambda v: _fmt_pct(v, decimals=1)
                    ),
                    "Sharpe (1Y)": filtered_df["sharpe_ratio"].map(lambda v: _fmt_num(v, 2)),
                    "Max DD (1Y)": filtered_df["max_drawdown_1y_pct"].map(
                        lambda v: _fmt_pct(v, signed=True, decimals=1)
                    ),
                    "Score": filtered_df["composite_score"].map(lambda v: _fmt_num(v, 1)),
                }
            )
            t2_styled = (
                t2_disp.style
                .map(_color_nav_discount_cell, subset=["Prem/Disc"])
                .map(_color_signed_cell, subset=["Max DD (1Y)"])
            )

            with st.container(border=True):
                st.markdown(
                    "<div class='section-card-title'>Valuation, Balance Sheet Leverage &amp; Risk Matrix</div>"
                    "<div class='section-card-sub'>SEBI H1 FY27 Net Asset Value comparisons, Net Debt / GAV ratios, operational visibility, and trailing 1Y TRI risk metrics.</div>",
                    unsafe_allow_html=True,
                )
                st.dataframe(
                    t2_styled,
                    width="stretch",
                    hide_index=True,
                    column_config={
                        "Rank": st.column_config.NumberColumn("Rank", format="%d", width="small"),
                    },
                )

            st.markdown("<div style='height:0.65rem;'></div>", unsafe_allow_html=True)

            q_col1, q_col2 = st.columns(2)

            # Chart 1: Valuation vs Yield Quadrant
            with q_col1:
                with st.container(border=True):
                    st.markdown(
                        "<div class='section-card-title'>Valuation vs. Yield Quadrant</div>"
                        "<div class='section-card-sub'>NAV Premium/Discount (%) vs. TTM/Annualized Distribution Yield (%)</div>",
                        unsafe_allow_html=True,
                    )
                    fig_val = go.Figure()
                    for cat_name, clr in (("REIT", REIT_BLUE), ("InvIT", INVIT_TEAL)):
                        sub = filtered_df[filtered_df["category"] == cat_name].dropna(
                            subset=["nav_premium_discount_pct", "annualized_yield_pct"]
                        )
                        if not sub.empty:
                            fig_val.add_trace(
                                go.Scatter(
                                    x=sub["nav_premium_discount_pct"],
                                    y=sub["annualized_yield_pct"],
                                    mode="markers+text",
                                    name=cat_name,
                                    text=sub["short_name"],
                                    textposition="top center",
                                    textfont=dict(size=10, color="#1E293B"),
                                    marker=dict(size=11, color=clr, line=dict(width=1.2, color="#FFFFFF")),
                                    hovertemplate=(
                                        "<b>%{text}</b><br>"
                                        "Prem/Disc to NAV: %{x:+.1f}%<br>"
                                        "Yield: %{y:.2f}%<extra></extra>"
                                    ),
                                )
                            )
                    fig_val.add_vline(
                        x=0.0,
                        line_width=1.5,
                        line_dash="dash",
                        line_color="#64748B",
                    )
                    fig_val.add_annotation(
                        x=-12,
                        y=1.02,
                        yref="paper",
                        text="← Discount to NAV",
                        showarrow=False,
                        font=dict(size=11, color=EMERALD),
                    )
                    fig_val.add_annotation(
                        x=12,
                        y=1.02,
                        yref="paper",
                        text="Premium to NAV →",
                        showarrow=False,
                        font=dict(size=11, color=ROSE),
                    )
                    fig_val.update_layout(
                        height=385,
                        margin=dict(l=12, r=18, t=34, b=16),
                        paper_bgcolor="#FFFFFF",
                        plot_bgcolor="#FFFFFF",
                        xaxis=dict(title="Prem / Disc to Published NAV (%)", gridcolor="#E2E8F0", zeroline=False),
                        yaxis=dict(title="TTM / Annualized Yield (%)", gridcolor="#E2E8F0", zeroline=False),
                        legend=dict(orientation="h", yanchor="bottom", y=-0.22, xanchor="center", x=0.5),
                    )
                    st.plotly_chart(fig_val, width="stretch", config={"displayModeBar": False})

            # Chart 2: 1Y Risk-Return Frontier
            with q_col2:
                with st.container(border=True):
                    st.markdown(
                        "<div class='section-card-title'>1Y Risk–Return Frontier</div>"
                        "<div class='section-card-sub'>Trailing 1Y Annualized Volatility (%) vs. Reinvested 1Y Total Return (%)</div>",
                        unsafe_allow_html=True,
                    )
                    fig_rr = go.Figure()
                    for cat_name, clr in (("REIT", REIT_BLUE), ("InvIT", INVIT_TEAL)):
                        sub = filtered_df[filtered_df["category"] == cat_name].dropna(
                            subset=["annualized_volatility_pct", "tr_1y_cagr_pct"]
                        )
                        if not sub.empty:
                            fig_rr.add_trace(
                                go.Scatter(
                                    x=sub["annualized_volatility_pct"],
                                    y=sub["tr_1y_cagr_pct"],
                                    mode="markers+text",
                                    name=cat_name,
                                    text=sub["short_name"],
                                    textposition="top center",
                                    textfont=dict(size=10, color="#1E293B"),
                                    marker=dict(size=11, color=clr, line=dict(width=1.2, color="#FFFFFF")),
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
                        annotation_font=dict(size=10, color=AMBER),
                    )
                    fig_rr.update_layout(
                        height=385,
                        margin=dict(l=12, r=18, t=34, b=16),
                        paper_bgcolor="#FFFFFF",
                        plot_bgcolor="#FFFFFF",
                        xaxis=dict(title="Annualized Volatility — 1Y Daily TRI (%)", gridcolor="#E2E8F0", zeroline=False),
                        yaxis=dict(title="1Y Total Return CAGR (%)", gridcolor="#E2E8F0", zeroline=True, zerolinecolor="#CBD5E1"),
                        legend=dict(orientation="h", yanchor="bottom", y=-0.22, xanchor="center", x=0.5),
                    )
                    st.plotly_chart(fig_rr, width="stretch", config={"displayModeBar": False})

    # =======================================================================
    # TAB 3 — Distribution Payout Tracker
    # =======================================================================
    with tab3:
        if filtered_df.empty:
            st.warning("No trusts match the active filter criteria.")
        else:
            # 1. Universe TTM Tax-Split Overview Card
            with st.container(border=True):
                st.markdown(
                    "<div class='section-card-title'>Universe TTM Distribution Tax-Head Composition (100% Stacked)</div>"
                    "<div class='section-card-sub'>Section 10(23FC) / 115UA breakdown across trailing 12-month payouts parsed from official NSE Corporate Actions.</div>",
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
                    fig_tax.add_trace(
                        go.Bar(
                            y=tax_df["short_name"],
                            x=tax_df[col_name].fillna(0.0),
                            name=lbl,
                            orientation="h",
                            marker_color=clr,
                            hovertemplate=f"<b>%{{y}}</b><br>{lbl}: %{{x:.1f}}%<extra></extra>",
                        )
                    )
                fig_tax.update_layout(
                    barmode="stack",
                    height=max(300, len(tax_df) * 32 + 70),
                    margin=dict(l=10, r=18, t=12, b=16),
                    paper_bgcolor="#FFFFFF",
                    plot_bgcolor="#FFFFFF",
                    xaxis=dict(title="Share of TTM DPU (%)", range=[0, 100], gridcolor="#E2E8F0"),
                    yaxis=dict(title="", automargin=True),
                    legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
                )
                st.plotly_chart(fig_tax, width="stretch", config={"displayModeBar": False})

            st.markdown("<div style='height:0.65rem;'></div>", unsafe_allow_html=True)

            # 2. Single-Trust Payout Deep Dive
            with st.container(border=True):
                st.markdown(
                    "<div class='section-card-title'>Single-Trust Quarterly Payout Deep Dive</div>"
                    "<div class='section-card-sub'>Inspect full historical quarterly DPU trend, tax-component composition, and verbatim NSE disclosures.</div>",
                    unsafe_allow_html=True,
                )
                sel_trust_name = st.selectbox(
                    "Select Trust",
                    options=filtered_df["short_name"].tolist(),
                    key="tab3_trust_select",
                )
                sel_tid = str(
                    filtered_df.loc[filtered_df["short_name"] == sel_trust_name, "trust_id"].iloc[0]
                )
                t_hist = (
                    dists_df[dists_df["trust_id"] == sel_tid]
                    .sort_values("ex_date", ascending=True)
                    .copy()
                )

                if not t_hist.empty:
                    # For unsplit historical rows (e.g. older YF payouts), plot under Unsplit/Other so bars always sum to exact total DPU
                    has_split = t_hist["interest_inr"].notna()
                    plot_int = np.where(has_split, t_hist["interest_inr"].fillna(0.0), 0.0)
                    plot_div = np.where(has_split, t_hist["dividend_inr"].fillna(0.0), 0.0)
                    plot_cap = np.where(has_split, t_hist["capital_repayment_inr"].fillna(0.0), 0.0)
                    plot_oth = np.where(
                        has_split,
                        t_hist["other_inr"].fillna(0.0),
                        t_hist["amount_inr"].fillna(0.0),
                    )
                    x_labels = [
                        f"{d[:7]}" for d in t_hist["ex_date"].tolist()
                    ]

                    fig_dpu = go.Figure()
                    fig_dpu.add_trace(go.Bar(x=x_labels, y=plot_int, name="Interest", marker_color=TAX_INTEREST))
                    fig_dpu.add_trace(go.Bar(x=x_labels, y=plot_div, name="Dividend", marker_color=TAX_DIVIDEND))
                    fig_dpu.add_trace(go.Bar(x=x_labels, y=plot_cap, name="Capital Repayment", marker_color=TAX_CAP_REPAY))
                    fig_dpu.add_trace(go.Bar(x=x_labels, y=plot_oth, name="Other / Unsplit", marker_color=TAX_OTHER))

                    # Total DPU annotations above bars
                    fig_dpu.add_trace(
                        go.Scatter(
                            x=x_labels,
                            y=t_hist["amount_inr"],
                            mode="text",
                            text=[f"₹{v:.2f}" for v in t_hist["amount_inr"]],
                            textposition="top center",
                            textfont=dict(size=10, color=NAVY),
                            showlegend=False,
                            hoverinfo="skip",
                        )
                    )
                    max_y = float(t_hist["amount_inr"].max()) * 1.18
                    fig_dpu.update_layout(
                        barmode="stack",
                        height=330,
                        margin=dict(l=12, r=12, t=20, b=16),
                        paper_bgcolor="#FFFFFF",
                        plot_bgcolor="#FFFFFF",
                        xaxis=dict(title="Ex-Date Month", type="category"),
                        yaxis=dict(title="Distribution Per Unit (₹)", range=[0, max_y], gridcolor="#E2E8F0"),
                        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
                    )
                    st.plotly_chart(fig_dpu, width="stretch", config={"displayModeBar": False})

                    # Audited Distribution Register Table (Most Recent First)
                    reg = t_hist.sort_values("ex_date", ascending=False).copy()
                    reg_disp = pd.DataFrame(
                        {
                            "Ex-Date": reg["ex_date"],
                            "Record Date": reg["record_date"].fillna("—"),
                            "Total DPU (₹)": reg["amount_inr"].map(lambda v: _fmt_inr(v, 4)),
                            "Interest (₹)": reg["interest_inr"].map(lambda v: _fmt_inr(v, 4)),
                            "Dividend (₹)": reg["dividend_inr"].map(lambda v: _fmt_inr(v, 4)),
                            "Cap Repay (₹)": reg["capital_repayment_inr"].map(lambda v: _fmt_inr(v, 4)),
                            "Other (₹)": reg["other_inr"].map(lambda v: _fmt_inr(v, 4)),
                            "Source": reg["source"],
                            "NSE Disclosure Text": reg["raw_disclosure_text"].fillna("—"),
                        }
                    )
                    st.dataframe(reg_disp, width="stretch", hide_index=True)

            # 3. Concise Indian Pass-Through Tax Reference Card
            st.markdown(
                """
                <div class="tax-ref-card">
                    <strong>Indian Business Trust Pass-Through Tax Reference (Sec 10(23FC) &amp; Sec 115UA)</strong>
                    <ul>
                        <li><strong>Interest Income:</strong> Taxable in the hands of the unitholder at their applicable income-tax slab rate (subject to TDS under Sec 194LBA: 10% for resident unitholders, 5% for non-residents).</li>
                        <li><strong>Dividend Income:</strong> Exempt in the hands of unitholders under Sec 10(23FD) if the underlying SPV has <em>not</em> opted for the concessional Sec 115BAA corporate tax regime; taxable at slab rate if the SPV opted for Sec 115BAA.</li>
                        <li><strong>Capital Repayment / SPV Debt Amortization:</strong> Reduces the unitholder's cost of acquisition (tax-deferred until unit sale); cumulative capital repayments exceeding original issue price are taxable as "Income from Other Sources" under Sec 56(2)(xii).</li>
                    </ul>
                </div>
                """,
                unsafe_allow_html=True,
            )

    # =======================================================================
    # TAB 4 — Side-by-Side Comparison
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
                "<div class='section-card-title'>Institutional Peer Comparison Setup</div>"
                "<div class='section-card-sub'>Compare up to 4 trusts on normalized reinvested Total Return Index (Base = 100) and full IC fundamentals.</div>",
                unsafe_allow_html=True,
            )
            sc1, sc2, sc3, sc4, sc5 = st.columns([1.4, 1.4, 1.4, 1.4, 1.4], vertical_alignment="bottom")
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
                    "Trust 3 (Optional)",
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
            # Overlay TRI Chart
            with st.container(border=True):
                st.markdown(
                    f"<div class='section-card-title'>Normalized Total Return Index Overlay ({horizon} · Base = 100, Distributions Reinvested)</div>"
                    "<div class='section-card-sub'>Rebased to 100 on each trust's first trading day within the selected horizon.</div>",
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
                    margin=dict(l=12, r=16, t=16, b=12),
                    paper_bgcolor="#FFFFFF",
                    plot_bgcolor="#FFFFFF",
                    xaxis=dict(showgrid=False, linecolor="#CBD5E1"),
                    yaxis=dict(title="Total Return Index (Base = 100)", gridcolor="#E2E8F0"),
                    legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
                    hovermode="x unified",
                )
                st.plotly_chart(fig_cmp, width="stretch", config={"displayModeBar": False})

            st.markdown("<div style='height:0.65rem;'></div>", unsafe_allow_html=True)

            # Structured Side-by-Side IC Comparison Matrix
            selected_rows_map = {
                s_name: metrics_df[metrics_df["short_name"] == s_name].iloc[0]
                for s_name in selected_names
            }

            matrix_specs: List[Tuple[str, str, Any]] = [
                ("Pricing & Yield", "Universe Rank", lambda r: f"{int(r['rank'])}"),
                ("Pricing & Yield", "Category / Sub-Sector", lambda r: f"{r['category']} · {r['sub_sector']}"),
                ("Pricing & Yield", "Latest Price (₹)", lambda r: _fmt_inr(r["latest_price_inr"])),
                ("Pricing & Yield", "TTM DPU (₹)", lambda r: _fmt_inr(r["ttm_dpu_inr"])),
                (
                    "Pricing & Yield",
                    "TTM / Annualized Yield",
                    lambda r: f"{float(r['annualized_yield_pct']):.2f}%*"
                    if bool(r["is_partial_ttm"])
                    else _fmt_pct(r["ttm_yield_pct"], decimals=2),
                ),
                ("Return Attribution", "1Y Price Return", lambda r: _fmt_pct(r["price_return_1y_pct"], signed=True, decimals=1)),
                ("Return Attribution", "1Y Cash Distribution Return", lambda r: _fmt_pct(r["cash_dist_return_1y_pct"], signed=True, decimals=1)),
                ("Return Attribution", "1Y Total Return (TRI)", lambda r: _fmt_pct(r["tr_1y_cagr_pct"], signed=True, decimals=1)),
                ("Return Attribution", "3Y Price CAGR", lambda r: _fmt_pct(r["price_cagr_3y_pct"], signed=True, decimals=1)),
                ("Return Attribution", "3Y Total Return CAGR (TRI)", lambda r: _fmt_pct(r["tr_3y_cagr_pct"], signed=True, decimals=1)),
                ("Valuation & Leverage", "Published NAV (₹)", lambda r: _fmt_inr(r["published_nav_inr"])),
                ("Valuation & Leverage", "Prem / Disc to NAV", lambda r: _fmt_pct(r["nav_premium_discount_pct"], signed=True, decimals=1)),
                ("Valuation & Leverage", "Net Debt / GAV", lambda r: _fmt_pct(r["net_debt_to_gav_pct"], decimals=1)),
                ("Valuation & Leverage", "Credit Rating", lambda r: str(r["credit_rating"])),
                (
                    "Operational KPIs",
                    "Occupancy (%) / Residual Life",
                    lambda r: f"{float(r['operational_metric_value']):.1f}% Occupancy"
                    if r["category"] == "REIT"
                    else f"{float(r['operational_metric_value']):.1f} Yrs Life",
                ),
                ("Operational KPIs", "WALE (Years, REITs)", lambda r: _fmt_num(r["wale_years"], 1)),
                ("Risk & Sharpe", "Annualized Volatility (1Y)", lambda r: _fmt_pct(r["annualized_volatility_pct"], decimals=1)),
                ("Risk & Sharpe", "Sharpe Ratio (1Y)", lambda r: _fmt_num(r["sharpe_ratio"], 2)),
                ("Risk & Sharpe", "Max Drawdown (1Y)", lambda r: _fmt_pct(r["max_drawdown_1y_pct"], signed=True, decimals=1)),
                ("Risk & Sharpe", "Composite Score (0–100)", lambda r: _fmt_num(r["composite_score"], 1)),
                ("TTM Tax Split %", "Interest Share", lambda r: _fmt_pct(r["ttm_interest_pct"], decimals=1)),
                ("TTM Tax Split %", "Dividend Share", lambda r: _fmt_pct(r["ttm_dividend_pct"], decimals=1)),
                ("TTM Tax Split %", "Capital Repayment Share", lambda r: _fmt_pct(r["ttm_capital_repayment_pct"], decimals=1)),
                ("TTM Tax Split %", "Other / Treasury Share", lambda r: _fmt_pct(r["ttm_other_pct"], decimals=1)),
            ]

            matrix_rows: List[Dict[str, str]] = []
            for section, metric_lbl, fn in matrix_specs:
                row_dict = {"Section": section, "Metric": metric_lbl}
                for s_name in selected_names:
                    row_dict[s_name] = fn(selected_rows_map[s_name])
                matrix_rows.append(row_dict)

            with st.container(border=True):
                st.markdown(
                    "<div class='section-card-title'>Structured Side-by-Side IC Comparison Matrix</div>",
                    unsafe_allow_html=True,
                )
                st.dataframe(pd.DataFrame(matrix_rows), width="stretch", hide_index=True, height=620)

    # =======================================================================
    # TAB 5 — Data & Auditable Excel Export
    # =======================================================================
    with tab5:
        excel_bytes, sheet_counts = build_cached_excel_bytes()
        today_tag = datetime.now().strftime("%Y%m%d")
        filename = f"Indian_REIT_InvIT_Analytics_{today_tag}.xlsx"

        # 1. Primary Export Card
        with st.container(border=True):
            ec1, ec2 = st.columns([2.6, 1.2], vertical_alignment="center")
            with ec1:
                st.markdown(
                    f"""
                    <div class="section-card-title">4-Sheet Institutional Excel Audit Workbook</div>
                    <div class="section-card-sub" style="margin-bottom:0.35rem;">
                        Calibri 11 executive formatting · Live <code>SUMIFS</code>, NAV Prem/Disc, and exact day-count CAGR formulas
                        with <code>0.00%</code> Python-vs-Excel variance reconciliation checks.
                    </div>
                    <div style="font-size:0.78rem; color:#475569;">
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

        # 2. Database & Ticker Health Audit Table
        dist_src_counts = (
            dists_df.groupby(["trust_id", "source"]).size().unstack(fill_value=0)
        )
        health_rows: List[Dict[str, Any]] = []
        for _, r in trusts_df.sort_values(["category", "short_name"], ascending=[False, True]).iterrows():
            tid = str(r["trust_id"])
            nse_c = int(dist_src_counts.loc[tid, "nse_corp_actions"]) if (tid in dist_src_counts.index and "nse_corp_actions" in dist_src_counts.columns) else 0
            json_c = int(dist_src_counts.loc[tid, "trust_profiles"]) if (tid in dist_src_counts.index and "trust_profiles" in dist_src_counts.columns) else 0
            yf_c = int(dist_src_counts.loc[tid, "yfinance"]) if (tid in dist_src_counts.index and "yfinance" in dist_src_counts.columns) else 0
            health_rows.append(
                {
                    "Trust": r["short_name"],
                    "Category": r["category"],
                    "Resolved Ticker": r["active_ticker"],
                    "Status": r["ticker_status"],
                    "Price Rows": int(r["price_row_count"]),
                    "Date Span": f"{r['earliest_price_date']} → {r['latest_price_date']}",
                    "NSE Dists": nse_c,
                    "JSON Dists": json_c,
                    "YF Dists": yf_c,
                    "Data Source Note": r["data_source_note"],
                }
            )

        with st.container(border=True):
            st.markdown(
                "<div class='section-card-title'>Database &amp; Ticker Health Audit</div>"
                "<div class='section-card-sub'>Resolution status, daily price history depth, 3-tier distribution source counts, and fundamental disclosure notes.</div>",
                unsafe_allow_html=True,
            )
            st.dataframe(pd.DataFrame(health_rows), width="stretch", hide_index=True)

        st.markdown("<div style='height:0.65rem;'></div>", unsafe_allow_html=True)

        # 3. Methodology & Formulas Transparency Card
        with st.container(border=True):
            st.markdown(
                """
                <div class="section-card-title">Methodology &amp; Formulas Transparency</div>
                <div style="font-size:0.83rem; color:#1E293B; line-height:1.55; margin-top:0.35rem;">
                    <p style="margin-bottom:0.45rem;">
                        <strong>1. Distribution-Adjusted Total Return Index (TRI):</strong> Initialized at 100.0 on each trust's first trading day, reinvesting every reconciled cash distribution on its ex-date at the raw closing price:
                        <code>TRI_t = TRI_(t-1) × (Close_t + DPU_t) / Close_(t-1)</code>.
                    </p>
                    <p style="margin-bottom:0.45rem;">
                        <strong>2. Exact Day-Count Total Return CAGR:</strong> Computed over exact calendar days between the nearest prior trading date and the latest trading date:
                        <code>CAGR = (TRI_end / TRI_start)^(365.25 / days) − 1</code>. Trusts with listing history shorter than the lookback horizon return <code>—</code> (never extrapolated).
                    </p>
                    <p style="margin-bottom:0.45rem;">
                        <strong>3. Partial-Year Yield Annualization (*):</strong> For trusts listed fewer than 350 days (e.g. Bagmane Prime Office REIT, listed May 2026), actual trailing DPU is preserved in <code>TTM DPU</code> while <code>Annualized Yield</code> scales completed quarterly payouts (<code>TTM DPU × 4 / Qtrs / Price</code>, capped at 25%) for fair peer comparison in the Composite Score.
                    </p>
                    <p style="margin-bottom:0;">
                        <strong>4. Institutional Composite Score (0–100):</strong> Percentile-ranked across active trusts with dynamic NaN weight re-normalization — <strong>Yield 30%</strong> (higher better), <strong>NAV Discount 25%</strong> (lower Prem/Disc better), <strong>Balance Sheet Safety 20%</strong> (lower Net Debt/GAV better), <strong>1Y Sharpe Ratio 15%</strong> (Rf = 6.50%, higher better), and <strong>Operational Visibility 10%</strong> (normalized within REIT / InvIT category).
                    </p>
                </div>
                """,
                unsafe_allow_html=True,
            )


if __name__ == "__main__":
    main()
